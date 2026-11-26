// Data windows: three slots (body, frozen rows, frozen columns), or a slot for each pane of a split window, loaded as the grid
// scrolls, patched by edits, re-read in place on a repaint.
// Window rows are display indexes (`d`): with a display filter they are positions in its list, not the sheet's rows.
import { computed, nextTick, ref, shallowRef, triggerRef, type ShallowRef } from 'vue'
import { cellAddress, parseCell, parseRange } from 'xlcalc/a1'
import type { CellPosition, CellRect, CellStyle, CellValue, ConditionalAppearance } from 'xlcalc/contract'
import { DEFAULT_ROW_HEIGHT } from 'xlcalc/text'
import { isAbort } from '../abort'
import type { CellUpdate, SheetWindow, WindowRequest } from '../contract/source'
import { isBlank } from '../stats'
import { DEFAULT_MAX_CELLS, rowsFor } from '../window-size'
import { lookStyle } from './conditional'
import { rowPx, type Geometry } from './geometry'
import type { Panes } from './panes'
import type { SheetState } from './state'
import type { Viewport } from './viewport'
import { exhaustive } from './exhaustive'

/** Fetch margins: a window is requested with spare rows and columns, so ordinary scrolling needs no request. */
const FETCH_ROWS = 120
const FETCH_COLS = 12
const MAX_COLS = 200
/** The delay before requesting a window that is not ready yet again, and how many times (beyond a host's recalculation limit). */
const PENDING_RETRY_MS = 1000
const PENDING_POLLS_MAX = 200
/** A repaint that follows the previous one within this interval waits as long for more before requesting. */
const REPAINT_DELAY_MS = 80

/** The slots: the body, frozen rows and frozen columns; a split window's panes take them, and its top left pane the corner. */
export type SlotKind = 'body' | 'top' | 'left' | 'corner'

/** A window's range by display rows. */
interface Area {
  row: number
  rows: number
  col: number
  cols: number
}

/** The pending request: its view and range (a repaint may overlap it), whether it re-reads a drawn window in place, and the changes that arrived meanwhile. */
interface Asked extends Area {
  view: string
  /** An on-screen window re-read for a repaint: it stays drawn meanwhile, so there is no loading indicator. */
  quiet: boolean
  /** Cell updates that arrived while the request was pending: the response may have been read before them, so they are applied over it. */
  missed: CellUpdate[]
}

/** One window: what is loaded, the pending request and the one already answered (so neither repeats). */
export interface Slot {
  /** The sheet and filter the window was requested under: another filter means other rows. */
  view: string
  win: SheetWindow | null
  rows: number
  cols: number
  /** The window's merged ranges and the sheet's tables, read once when it arrives. */
  merges: CellRect[]
  tables: SheetTable[]
  pendingKey: string
  servedKey: string
  ctrl: AbortController | null
  asked: Asked | null
  /** A repaint overlapped the window: it is re-read, drawn as is until the response arrives. */
  stale: boolean
}

export interface Need {
  r1: number
  r2: number
  c1: number
  c2: number
}

/** A table of the sheet with its range parsed. */
export type SheetTable = NonNullable<SheetWindow['tables']>[number] & { rect: CellRect }

const newSlot = (): Slot => ({ view: '', win: null, rows: 0, cols: 0, merges: [], tables: [], pendingKey: '', servedKey: '', ctrl: null, asked: null, stale: false })

/** Everything a cell has in its window, for drawing it. */
export interface CellData {
  text: string
  value: CellValue | undefined
  style: CellStyle | undefined
  tablesStyled?: boolean
  formula: string | undefined
  color: string | undefined
  link: NonNullable<SheetWindow['links']>[string] | undefined
  note: NonNullable<SheetWindow['notes']>[string] | undefined
  richText?: NonNullable<SheetWindow['richText']>[string]
  /** The cell's conditional formatting. */
  look: ConditionalAppearance | undefined
  /** A list mode drill-down: marked in its window's `drill` and not empty. */
  drill: boolean
  loaded: boolean
}

/** A cell's formatting from its conditional formats. */
const lookOf = (w: SheetWindow, addr: string): ConditionalAppearance | undefined => w.appearance?.[addr]
/** A window cell's displayed style: its own (or its row's or column's), with a conditional format's style on top. */
function shownStyle(w: SheetWindow, addr: string, look: ConditionalAppearance | undefined): CellStyle | undefined {
  const resolved = w.resolvedStyleIds?.[addr]
  if (resolved !== undefined && w.resolvedStyles?.[resolved]) return w.resolvedStyles[resolved]
  const id = w.styleIds[addr]
  return lookStyle(id === undefined ? undefined : w.styles[id], look?.style)
}

export function useWindows(s: SheetState, v: Viewport, geo: Geometry, panes?: Panes) {
  const slots: Record<SlotKind, ShallowRef<Slot>> = { body: shallowRef(newSlot()), top: shallowRef(newSlot()), left: shallowRef(newSlot()), corner: shallowRef(newSlot()) }
  const order = exhaustive<SlotKind>()(['body', 'top', 'left', 'corner'])
  /** Generation of the workbook and sheet: a response sent before a switch must not overwrite fresh data. */
  let epoch = 0

  /** The sheet and filter the windows must belong to now: built once per change, read several times by each drawn cell. */
  const view = computed(() => `${s.sheetName.value}\u0000${s.visible.value?.key ?? ''}`)
  const viewKey = () => view.value
  /**
   * Cells change in place inside their windows: `revision` counts every change; the grid reads a cell under its display
   * row's own revision, taken as the row is drawn, so a change redraws the rows it is in and nothing off screen.
   */
  const revision = shallowRef(0)
  const rowRevisions = new Map<number, ShallowRef<number>>()
  /** The window holding a cell by display row: the body first, then the frozen ones (they overlap at the corner). */
  function slotAt(d: number, col: number): Slot | null {
    void revision.value
    return holder(d, col)
  }
  /** The same, for drawing a cell. */
  function drawnSlot(d: number, col: number): Slot | null {
    let rev = rowRevisions.get(d)
    if (!rev) rowRevisions.set(d, (rev = shallowRef(0)))
    void rev.value
    return holder(d, col)
  }
  function holder(d: number, col: number): Slot | null {
    const view = viewKey()
    for (const kind of order) {
      const slot = slots[kind].value
      const w = slot.win
      if (!w || slot.view !== view) continue
      if (d >= w.row && d < w.row + slot.rows && col >= w.col && col < w.col + slot.cols) return slot
    }
    return null
  }
  function textAt(d: number, col: number): string {
    const slot = slotAt(d, col)
    return slot ? (slot.win!.text[d - slot.win!.row]?.[col - slot.win!.col] ?? '') : ''
  }
  /** A cell's style as drawn; a window's records are keyed by the cell's own address (`addr`, by its sheet row). */
  function styleAt(d: number, col: number, addr: string): CellStyle | undefined {
    const w = drawnSlot(d, col)?.win
    return w ? shownStyle(w, addr, w.appearance?.[addr]) : undefined
  }
  function cellData(d: number, col: number, addr: string): CellData {
    const w = drawnSlot(d, col)?.win
    if (!w) return { text: '', value: undefined, style: undefined, formula: undefined, color: undefined, link: undefined, note: undefined, look: undefined, drill: false, loaded: false }
    const look = lookOf(w, addr)
    const text = w.text[d - w.row]?.[col - w.col] ?? ''
    return {
      text,
      value: w.values[d - w.row]?.[col - w.col],
      style: shownStyle(w, addr, look),
      tablesStyled: w.tablesStyled,
      formula: w.formulas[addr],
      color: w.colors[addr],
      link: w.links?.[addr],
      note: w.notes?.[addr],
      richText: w.richText?.[addr],
      look,
      drill: !!w.drill?.[addr] && text !== '',
      loaded: true,
    }
  }
  /** Whether a cell is known to be empty: loaded, with no text and no value. */
  function emptyAt(d: number, col: number): boolean {
    const slot = drawnSlot(d, col)
    if (!slot) return false
    const w = slot.win!
    return isBlank(w.text[d - w.row]?.[col - w.col], w.values[d - w.row]?.[col - w.col])
  }
  /** A cell by sheet row: its window and the cell's position in it; null when the filter hides the row or no window holds it. */
  function cellOfRow(r: number, col: number): { win: SheetWindow; i: number; j: number } | null {
    const d = s.indexOf(r)
    const win = d === undefined ? undefined : slotAt(d, col)?.win
    return win ? { win, i: d! - win.row, j: col - win.col } : null
  }
  const textOfRow = (r: number, col: number): string => {
    const c = cellOfRow(r, col)
    return c ? (c.win.text[c.i]?.[c.j] ?? '') : ''
  }
  const valueOfRow = (r: number, col: number): CellValue | undefined => {
    const c = cellOfRow(r, col)
    return c?.win.values[c.i]?.[c.j]
  }
  const formulaOfRow = (r: number, col: number): string | undefined => cellOfRow(r, col)?.win.formulas[cellAddress(r, col)]
  /** Whether a cell is known to be empty, by sheet row: loaded, with no text and no value. */
  const emptyAtRow = (r: number, col: number): boolean => {
    const c = cellOfRow(r, col)
    return !!c && isBlank(c.win.text[c.i]?.[c.j], c.win.values[c.i]?.[c.j])
  }
  /** The text a cell opens with, from its window's `editText` (a cell missing from it opens empty); undefined when the window has none. */
  const editTextOfRow = (r: number, col: number): string | undefined => {
    const texts = cellOfRow(r, col)?.win.editText
    return texts ? (texts[cellAddress(r, col)] ?? '') : undefined
  }
  /** Whether a cell (by sheet row) is a list mode drill-down: loaded, marked in its window's `drill` and not empty. */
  const drillOfRow = (r: number, col: number): boolean => {
    const c = cellOfRow(r, col)
    return !!c?.win.drill?.[cellAddress(r, col)] && (c.win.text[c.i]?.[c.j] ?? '') !== ''
  }
  /** A cell's hyperlink and note by sheet row, from its loaded window; undefined when it has none or no window holds it. */
  const linkOfRow = (r: number, col: number): CellData['link'] => cellOfRow(r, col)?.win.links?.[cellAddress(r, col)]
  const noteOfRow = (r: number, col: number): CellData['note'] => cellOfRow(r, col)?.win.notes?.[cellAddress(r, col)]
  /** The notes of the loaded windows that are drawn all the time (`shown`, or every one with `all`), each once, by sheet row. */
  function shownNotes(all: boolean): { row: number; col: number; note: NonNullable<CellData['note']> }[] {
    void revision.value
    const view = viewKey()
    const seen = new Set<string>()
    const out: { row: number; col: number; note: NonNullable<CellData['note']> }[] = []
    for (const kind of order) {
      const slot = slots[kind].value
      if (!slot.win?.notes || slot.view !== view) continue
      for (const [addr, note] of Object.entries(slot.win.notes)) {
        if ((!all && !note.shown) || seen.has(addr)) continue
        seen.add(addr)
        const at = parseCell(addr)
        if (at) out.push({ row: at.row, col: at.col, note })
      }
    }
    return out
  }
  /** A cell's displayed style and its number format code (none: General), from its loaded window; null when no window holds it. */
  const lookOfRow = (r: number, col: number): { style?: CellStyle; numberFormat?: string } | null => {
    const w = cellOfRow(r, col)?.win
    if (!w) return null
    const addr = cellAddress(r, col)
    const id = w.styleIds[addr]
    const style = id === undefined ? undefined : w.styles[id]
    const numberFormat = w.numberFormats?.[addr]
    return { ...(style ? { style } : {}), ...(numberFormat !== undefined ? { numberFormat } : {}) }
  }

  const current = (kind: SlotKind) => (slots[kind].value.view === viewKey() ? slots[kind].value : null)
  /** Merged ranges of the loaded windows (by sheet rows), each once. */
  const merges = computed(() => {
    const seen = new Set<string>()
    const out: CellRect[] = []
    for (const kind of order) {
      for (const m of current(kind)?.merges ?? []) {
        const key = `${m.top}:${m.left}`
        if (!seen.has(key)) {
          seen.add(key)
          out.push(m)
        }
      }
    }
    return out
  })
  /** Tables intersecting any loaded pane, each once. */
  const tables = computed(() => {
    const found = new Map<string, SheetTable>()
    for (const kind of order) {
      for (const table of current(kind)?.tables ?? []) found.set(table.name, table)
    }
    return [...found.values()]
  })
  const notice = computed(() => {
    for (const kind of order) {
      const n = current(kind)?.win?.notice
      if (n) return n
    }
    return ''
  })

  /** The range a slot must hold: the body under the scroll, frozen rows across the body, frozen columns down it; a split window's pane what it draws. */
  function needOf(kind: SlotKind): Need | null {
    const paned = panes?.needs.value
    if (paned) return paned[kind] ?? null
    if (kind === 'corner') return null
    if (kind === 'body') return { r1: v.firstRow.value, r2: v.lastRow.value, c1: v.firstCol.value, c2: v.lastCol.value }
    if (kind === 'top') return v.frozenRows.value ? { r1: 1, r2: v.frozenRows.value, c1: 1, c2: v.lastCol.value } : null
    return v.frozenCols.value ? { r1: v.firstRow.value, r2: v.lastRow.value, c1: 1, c2: v.frozenCols.value } : null
  }
  /** Where the source stops returning rows and columns (it truncated a window there); until then the grid requests beyond the data, as far as row and column styles extend. */
  let edge = { rows: Infinity, cols: Infinity }
  /** The edge in effect: data that edits extend beyond it is requested again. */
  const edgeRows = () => Math.max(edge.rows, s.dataShown.value)
  const edgeCols = () => Math.max(edge.cols, s.dataCols.value)
  /** Whether a slot covers a need; a window truncated at the source's edge or by the cell limit counts, or loading would loop. */
  function covered(slot: Slot, need: Need): boolean {
    const w = slot.win
    if (!w || slot.stale || slot.view !== viewKey()) return false
    const lastRow = w.row + slot.rows - 1
    const lastCol = w.col + slot.cols - 1
    const rowsOk = need.r1 >= w.row && (need.r2 <= lastRow || lastRow >= edgeRows())
    const colsOk = need.c1 >= w.col && (need.c2 <= lastCol || lastCol >= edgeCols())
    return rowsOk && colsOk
  }

  async function load(kind: SlotKind, need: Need): Promise<void> {
    const slot = slots[kind].value
    const maxCells = s.source().maxCells ?? DEFAULT_MAX_CELLS
    // Margins only up to the grid's end; beyond the source's known edge there is nothing to request.
    const lastCol = Math.max(1, Math.min(s.colCount.value, edgeCols()))
    const lastRow = Math.max(1, Math.min(s.rowCount.value, edgeRows()))
    // frozen rows and columns are read from the first; a split window's panes scroll as the body does
    const paned = !!panes?.needs.value
    const frozenTop = kind === 'top' && !paned
    const frozenLeft = kind === 'left' && !paned
    const col = frozenLeft ? 1 : Math.max(1, Math.min(need.c1, lastCol) - FETCH_COLS)
    const cols = frozenLeft ? Math.min(need.c2, lastCol) : Math.min(MAX_COLS, Math.min(need.c2 + FETCH_COLS, lastCol) - col + 1)
    // The margin above shrinks when the cell limit leaves little room beyond what is drawn (a sheet zoomed out), so the window still covers it.
    const spare = Math.max(0, Math.floor(maxCells / Math.max(1, cols)) - (need.r2 - need.r1 + 1))
    const row = frozenTop ? 1 : Math.max(1, Math.min(need.r1, lastRow) - Math.min(FETCH_ROWS, Math.floor(spare / 2)))
    const rows = frozenTop ? Math.min(need.r2, lastRow) : Math.max(1, rowsFor(maxCells, Math.min(need.r2 + FETCH_ROWS, lastRow) - row + 1, cols))
    const filter = s.visible.value
    const req: WindowRequest = { sheet: s.sheetName.value, row, rows, col, cols, ...(filter ? { filter: filter.spec } : {}) }
    const view = viewKey()
    const key = `${view}:${row}:${rows}:${col}:${cols}`
    // One request per slot at a time: dragging the scrollbar would otherwise send dozens, of which only the last matters.
    if (slot.pendingKey || key === slot.servedKey) return
    const ctrl = new AbortController()
    const quiet = slot.stale && !!slot.win && slot.view === view
    slot.pendingKey = key
    slot.ctrl = ctrl
    slot.asked = { view, row, rows, col, cols, quiet, missed: [] }
    const mine = epoch
    // An edit may have replaced the slot object meanwhile, and a repaint may have aborted the request for another: the response belongs to the slot while its controller does.
    const owns = () => slots[kind].value.ctrl === ctrl
    const release = () => {
      if (!owns()) return
      const held = slots[kind].value
      held.pendingKey = ''
      held.ctrl = null
      held.asked = null
    }
    if (!quiet) s.loading.value = true
    try {
      const got = await s.source().window(req, ctrl.signal)
      if (mine !== epoch || !owns()) return
      if ('pending' in got) {
        if (!awaitPending(got.pending.elapsedMs)) return
        setTimeout(() => {
          if (mine !== epoch) return
          release()
          ensure()
        }, PENDING_RETRY_MS)
        return
      }
      stopWait()
      if (fresh) {
        // The first window after a reload: the sizes start over in the same tick as the window replaces the old one, the scroll
        // held from the sizes on screen
        const done = fresh
        fresh = null
        const held = anchorNow()
        const kept = panes?.hold() ?? null
        resetSizes()
        done()
        takeSizes(got, held, kept)
      } else takeSizes(got)
      const width = Math.max(got.widths.length, got.text[0]?.length ?? 0)
      // A window shorter than requested, at or beyond the data's edge: the source stops there, and the grid will not request beyond it.
      if (width < cols && req.col + width - 1 >= s.dataCols.value) edge = { ...edge, cols: req.col + width - 1 }
      if (got.text.length < rows && req.row + got.text.length - 1 >= s.dataShown.value) edge = { ...edge, rows: req.row + got.text.length - 1 }
      const merged = got.merges.flatMap((m) => { const r = parseRange(m); return r ? [r] : [] })
      const tables = (got.tables ?? []).flatMap((x) => { const rect = parseRange(x.range); return rect ? [{ ...x, rect }] : [] })
      const next: Slot = { view, win: got, rows: got.text.length, cols: width, merges: merged, tables, pendingKey: '', servedKey: key, ctrl: null, asked: null, stale: false }
      for (const ch of slots[kind].value.asked?.missed ?? []) {
        const at = parseCell(ch.cell)
        if (at) patch(next, ch, at)
      }
      slots[kind].value = next
      // Only the body is read by every drawn row, which then takes its revision again: a row the other windows leave undrawn keeps the one it holds.
      if (kind === 'body') rowRevisions.clear()
      s.failure.value = null
    } catch (e) {
      if (mine !== epoch || isAbort(e) || !owns()) return
      release()
      stopWait()
      s.failure.value = s.failureOf(e)
    } finally {
      if (mine === epoch && !wait.value) {
        s.loading.value = order.some((k) => slots[k].value.pendingKey !== '' && !slots[k].value.asked?.quiet)
        // The scroll may have moved on while the request was pending.
        if (!s.failure.value) ensure()
      }
    }
  }

  // ── a workbook being recalculated: the source returns `pending`, and the sheet waits with a stopwatch and requests again ──
  const wait = ref<{ since: number; elapsedMs: number } | null>(null)
  const waitSeconds = ref(0)
  let waitTimer: ReturnType<typeof setInterval> | null = null
  let polls = 0
  /** Starts or continues waiting; false (and a failure) once the retries run out. */
  function awaitPending(elapsedMs: number): boolean {
    if (!wait.value) {
      wait.value = { since: Date.now(), elapsedMs }
      polls = 0
      const tick = () => {
        const w = wait.value
        waitSeconds.value = w ? Math.floor((w.elapsedMs + Date.now() - w.since) / 1000) : 0
      }
      tick()
      waitTimer = setInterval(tick, 250)
    }
    if (++polls > PENDING_POLLS_MAX) {
      stopWait()
      s.failure.value = { error: new Error('recompute timeout'), text: s.messages.value.waitTimeout }
      return false
    }
    return true
  }
  function stopWait(): void {
    if (waitTimer) clearInterval(waitTimer)
    waitTimer = null
    wait.value = null
    waitSeconds.value = 0
  }

  /** The row at the top of the viewport and its offset, from which the scroll is kept steady when heights change. */
  function anchorNow(): { anchor: number; before: number } {
    const anchor = geo.rowAt(s.scrollTop.value + v.frozenH.value)
    return { anchor, before: geo.rowOffsets.value[anchor - 1] ?? 0 }
  }
  /**
   * Widths, heights and the default height from a window, changed in place; rows above the viewport keep it steady when their
   * heights change, measured from `held` when the sizes were reset before (a reload).
   */
  function takeSizes(w: SheetWindow, held?: { anchor: number; before: number }, kept?: (() => void) | null): void {
    const widths = s.bookWidths.value
    let widthsChanged = false
    w.widths.forEach((width, i) => {
      if (widths.get(w.col + i) !== width) {
        widths.set(w.col + i, width)
        widthsChanged = true
      }
    })
    if (widthsChanged) triggerRef(s.bookWidths)
    const heights = s.heights.value
    const own = new Set<number>()
    const rows: [number, number | undefined][] = []
    for (const [key, pt] of Object.entries(w.rowHeights)) {
      const r = Number(key)
      own.add(r)
      if (heights.get(r) !== rowPx(pt)) rows.push([r, rowPx(pt)])
    }
    for (let d = w.row; d < w.row + w.text.length; d++) {
      const r = s.rowOf(d)
      if (!own.has(r) && heights.has(r)) rows.push([r, undefined])
    }
    const def = rowPx(w.defaultRowHeight ?? DEFAULT_ROW_HEIGHT)
    if (!held && !rows.length && def === s.defaultRowPx.value) return
    const { anchor, before } = held ?? anchorNow()
    // a split window's other row of panes stays steady too
    const keep = held ? kept : panes?.hold()
    geo.setHeights(rows)
    s.defaultRowPx.value = def
    keep?.()
    const after = geo.rowOffsets.value[anchor - 1] ?? 0
    const el = s.scroller.value
    if (el && after !== before && s.scrollTop.value > 0) {
      // The scroll the grid draws by moves now; the viewport follows once the rows are drawn at their new heights, with one write and no read.
      const top = Math.max(0, s.scrollTop.value + after - before)
      s.scrollTop.value = top
      void nextTick(() => {
        if (s.scrollTop.value === top) el.scrollTop = top * s.zoom.value
      })
    }
  }

  /** Loads what the drawn area needs and the slots do not hold. */
  function ensure(): void {
    if (s.failure.value || s.filterWait.value || !s.sheet.value || s.rowCount.value === 0) return
    let ready = true
    for (const kind of order) {
      const need = needOf(kind)
      if (need && !covered(slots[kind].value, need)) {
        ready = false
        void load(kind, need)
      }
    }
    // A window nothing draws any more (a split or frozen panes gone) would shadow the drawn ones and is never read again on a
    // repaint: it goes once they are loaded, so nothing blank is drawn meanwhile.
    if (ready) for (const kind of order) if (!needOf(kind) && (slots[kind].value.win || slots[kind].value.pendingKey)) drop(kind)
  }
  function drop(kind: SlotKind): void {
    slots[kind].value.ctrl?.abort()
    slots[kind].value = newSlot()
  }

  /** Drops every window: pending responses are aborted and ignored. */
  function reset(): void {
    epoch++
    rowRevisions.clear()
    repaints = []
    if (repaintTimer) clearTimeout(repaintTimer)
    repaintTimer = null
    edge = { rows: Infinity, cols: Infinity }
    stopWait()
    fresh = null
    for (const kind of order) {
      slots[kind].value.ctrl?.abort()
      slots[kind].value = newSlot()
    }
    s.loading.value = false
  }
  /** What a reload does once its first window arrives (sizes start over); null when none is pending. */
  let fresh: (() => void) | null = null
  /**
   * A reload of the same sheet: every window is read again but drawn as is until its response arrives, and the sizes start
   * over (then `onFresh` runs) only with the first response, so the grid never shows default sizes and empty cells in between.
   */
  function refresh(onFresh: () => void): void {
    epoch++
    rowRevisions.clear()
    repaints = []
    if (repaintTimer) clearTimeout(repaintTimer)
    repaintTimer = null
    edge = { rows: Infinity, cols: Infinity }
    stopWait()
    fresh = onFresh
    for (const kind of order) {
      const slot = slots[kind].value
      slot.ctrl?.abort()
      slots[kind].value = { ...slot, pendingKey: '', servedKey: '', ctrl: null, asked: null, stale: true }
    }
    s.loading.value = false
  }
  /** Forgets the sheet's sizes too (another sheet, or a reload). */
  function resetSizes(): void {
    s.bookWidths.value = new Map()
    s.heights.value = new Map()
    s.defaultRowPx.value = rowPx(DEFAULT_ROW_HEIGHT)
  }

  /** Writes a cell's new state into a slot's window, in place; returns its display row when that changed anything, otherwise null (the window does not hold the cell, or it was unchanged). */
  function patch(slot: Slot, ch: CellUpdate, at: CellPosition): number | null {
    const w = slot.win
    const d = s.indexOf(at.row)
    if (!w || d === undefined) return null
    if (d < w.row || d >= w.row + slot.rows || at.col < w.col || at.col >= w.col + slot.cols) return null
    const addr = cellAddress(at.row, at.col)
    const line = w.text[d - w.row]
    const values = w.values[d - w.row]
    const i = at.col - w.col
    let changed = false
    const set = <T>(rec: Record<string, T>, value: T | undefined) => {
      if (value === undefined ? !(addr in rec) : rec[addr] === value) return
      if (value === undefined) delete rec[addr]
      else rec[addr] = value
      changed = true
    }
    if (line && line[i] !== ch.text) {
      line[i] = ch.text
      changed = true
    }
    if (values && values[i] !== ch.value) {
      values[i] = ch.value
      changed = true
    }
    set(w.colors, ch.color || undefined)
    if (ch.formula !== undefined) set(w.formulas, ch.formula ?? undefined)
    if (ch.editText !== undefined && w.editText) set(w.editText, ch.editText)
    if (w.numberFormats && ch.numberFormat !== undefined) set(w.numberFormats, ch.numberFormat ?? undefined)
    if (ch.richText !== undefined) set((w.richText ??= {}), ch.richText ?? undefined)
    return changed ? d : null
  }

  /** Writes new cell states into the loaded windows and over the responses of pending requests; the rest are dropped, since an unloaded window arrives fresh anyway. */
  function applyChanges(changes: CellUpdate[]): void {
    if (changes.length) s.hooks.changed()
    let changed = false
    const rows = new Set<number>()
    const view = viewKey()
    for (const ch of changes) {
      if (ch.sheet !== s.sheetName.value) continue
      const at = parseCell(ch.cell)
      if (!at) continue
      if (ch.text !== '') s.grow(at.row, at.col)
      for (const kind of order) {
        const slot = slots[kind].value
        if (slot.asked?.view === view) slot.asked.missed.push(ch)
        const d = slot.view === view ? patch(slot, ch, at) : null
        if (d === null) continue
        changed = true
        rows.add(d)
      }
    }
    if (changed) revision.value++
    for (const d of rows) {
      const rev = rowRevisions.get(d)
      if (rev) rev.value++
    }
  }

  /** Whether an area of display rows contains a cell of these ranges (by sheet rows): under a filter, by the rows at its positions. */
  function meets(area: Area, rects: CellRect[]): boolean {
    const last = area.row + area.rows - 1
    for (const r of rects) {
      if (r.right < area.col || r.left > area.col + area.cols - 1) continue
      if (!s.visible.value) {
        if (r.bottom >= area.row && r.top <= last) return true
        continue
      }
      // The shorter way: the range's rows by their display positions, or the area's positions by their rows.
      if (r.bottom - r.top < area.rows) {
        for (let row = r.top; row <= r.bottom; row++) {
          const d = s.indexOf(row)
          if (d !== undefined && d >= area.row && d <= last) return true
        }
      } else {
        for (let d = area.row; d <= last; d++) {
          const row = s.rowOf(d)
          if (row >= r.top && row <= r.bottom) return true
        }
      }
    }
    return false
  }

  /** Ranges of repaints that arrived in the same task, read together. */
  let repaints: { sheet: string; range: string }[] = []
  /** When the last repaint was read, and the timer of a deferred repaint. */
  let repaintAt = -Infinity
  let repaintTimer: ReturnType<typeof setTimeout> | null = null
  /**
   * Re-reads in place the windows that overlap these ranges of the displayed sheet (cells that may look different after a
   * change): each stays drawn until its response arrives, under the same display rows; a pending request that overlaps them
   * is aborted and sent again, since it may have been read before the change. Ranges of other sheets are read when their
   * sheet is displayed. Repaints from one task are read together; one that closely follows another requests once they stop.
   */
  function repaint(ranges: { sheet: string; range: string }[]): void {
    if (!repaints.length) queueMicrotask(takeRepaints)
    repaints.push(...ranges)
  }
  function takeRepaints(): void {
    const ranges = repaints
    repaints = []
    const sheet = s.sheetName.value
    const rects = ranges.flatMap((x) => {
      const r = x.sheet === sheet ? parseRange(x.range) : null
      return r ? [r] : []
    })
    if (!rects.length) return
    const view = viewKey()
    let again = false
    for (const kind of order) {
      const slot = slots[kind].value
      const out = slot.asked?.view === view ? slot.asked : null
      const area = out ?? (slot.win && slot.view === view ? { row: slot.win.row, rows: slot.rows, col: slot.win.col, cols: slot.cols } : null)
      if (!area || !meets(area, rects)) continue
      if (out) {
        slot.ctrl?.abort()
        slot.ctrl = null
        slot.pendingKey = ''
        slot.asked = null
      }
      slot.stale = true
      slot.servedKey = ''
      again = true
    }
    if (!again) return
    const now = Date.now()
    const soon = now - repaintAt < REPAINT_DELAY_MS
    repaintAt = now
    if (repaintTimer) clearTimeout(repaintTimer)
    repaintTimer = null
    if (!soon) return ensure()
    repaintTimer = setTimeout(() => {
      repaintTimer = null
      ensure()
    }, REPAINT_DELAY_MS)
  }

  return {
    slots,
    viewKey,
    revision,
    slotAt,
    textAt,
    styleAt,
    cellData,
    emptyAt,
    textOfRow,
    drillOfRow,
    valueOfRow,
    formulaOfRow,
    emptyAtRow,
    editTextOfRow,
    lookOfRow,
    linkOfRow,
    noteOfRow,
    shownNotes,
    merges,
    tables,
    notice,
    wait,
    waitSeconds,
    ensure,
    reset,
    resetSizes,
    refresh,
    applyChanges,
    repaint,
  }
}

export type Windows = ReturnType<typeof useWindows>
