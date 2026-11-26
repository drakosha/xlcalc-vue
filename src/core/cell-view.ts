// One drawn cell: its classes, CSS and tooltip, the content box, borders shared with neighbors, merges and text overflow.
import { computed, type ComputedRef, type Ref } from 'vue'
import { cellAddress, rectContains } from 'xlcalc/a1'
import type { BorderLine, CellStyle, Icon } from 'xlcalc/contract'
import { cellRect } from '../rect'
import { alignCss, borderCss, borderWidth, decorationCss, fillText, fontCss, horizontalOf, overflows, setSide, verticalOf, wrapsOf, type CssLine, type Horizontal } from './cell-style'
import { patternLayers } from './fill-pattern'
import { barLayers, type Layer } from './conditional'
import { rotatedBox, rotationOf, textFont, type RotatedBox } from './rotation'
import { richRuns, type RichRun } from './rich-text'
import type { Editing, EditorState } from './editing'
import type { Formula, Highlight } from './formula'
import type { Geometry } from './geometry'
import type { Navigation } from './navigation'
import type { Selection } from './selection'
import type { SheetState } from './state'
import type { Viewport } from './viewport'
import type { CellData, Windows } from './windows'

/** A cell's vertical padding; with its borders it fits inside the row's height. */
const CELL_PAD_V = 1
/** How far text may overflow into empty neighbors, in pixels. */
const OVERFLOW_MAX = 2000

/** A merged range as drawn: its size in the workbook (box height) and in drawn rows and columns (hidden ones are not in the DOM). */
export interface MergeSpan {
  rs: number
  cs: number
  rsDom: number
  csDom: number
}

export type ContentKind = 'text' | 'fill' | 'overflow' | 'href' | 'place' | 'host' | 'dead' | 'icon'

export interface CellView {
  attrs: {
    class: string[]
    style: Record<string, string>
    title: string
    rowspan?: number
    colspan?: number
    'data-cell': string
    /** The grid's cell for a screen reader: its column counted after the row numbers, and whether the selection holds it. */
    role: 'gridcell'
    'aria-colindex': number
    'aria-selected': 'true' | 'false'
    'aria-readonly'?: 'true'
  }
  /** The active cell, which the grid names as its active descendant. */
  active: boolean
  box: { class: string[]; style: Record<string, string> }
  kind: ContentKind
  text: string
  runs?: RichRun[]
  /** Underline and strikethrough, set on the element that holds the text. */
  deco: Record<string, string>
  /** Overflow into empty neighbors: the pixels taken on the left and right, the text's position, its background (hides crossed gridlines, as in Excel). */
  ov?: { left: number; right: number; justify: string; bg: string }
  link?: CellData['link']
  /** A conditional format's icon, drawn at the left of the cell before its text. */
  icon?: Icon
  /** Excel's text orientation: the box of the line rotated by its angle, or letters stacked vertically. */
  rot?: RotatedBox | { vertical: true }
  /** The draft typed in the formula bar replaces `text`, drawn separately so typing does not redraw the grid; `fill`: the width Excel's Fill alignment repeats it across. */
  draft?: { fill?: number }
}

/** The frequently changing state that a drawn row's cells need, computed per row: a change redraws only the rows it affects. */
export interface RowState {
  /** The row's height in pixels. */
  height: number
  /** The selection over the row: its columns, whether the row is its top, how many rows below this one it ends (counted only as far as the row's merges reach), several cells or one; null when it does not cross the row. */
  sel: { left: number; right: number; top: boolean; below: number; multi: boolean } | null
  /** The columns of a selection's other areas over the row (Go To Special's), tinted as the selection is; null for a single range. */
  areas: readonly { left: number; right: number }[] | null
  /** The active cell's column in the row; 0 for none. */
  active: number
  /** The formula's ranges over the row. */
  hl: readonly Highlight[]
  /** Columns of the search matches in the row, and of the current one (0: not in the row). */
  hits: ReadonlySet<number> | undefined
  hitNow: number
  /** The columns of the range just jumped to, over the row. */
  flash: { left: number; right: number } | null
  /** The editor open on a cell of the row: its column, and whether it is the formula bar's. */
  editor: { col: number; bar: boolean } | null
}

/** Whether two states of a row draw the same. */
export function sameRowState(a: RowState, b: RowState): boolean {
  const same = <T extends object>(x: T | null, y: T | null) => x === y || (!!x && !!y && (Object.keys(x) as (keyof T)[]).every((k) => x[k] === y[k]))
  return (
    a.height === b.height &&
    a.active === b.active &&
    a.hits === b.hits &&
    a.hitNow === b.hitNow &&
    a.hl.length === b.hl.length &&
    a.hl.every((h, i) => h === b.hl[i]) &&
    same(a.sel, b.sel) &&
    (a.areas === b.areas || (!!a.areas && !!b.areas && a.areas.length === b.areas.length && a.areas.every((x, i) => same(x, b.areas![i]!)))) &&
    same(a.flash, b.flash) &&
    same(a.editor, b.editor)
  )
}

/** Whether two maps of drawn merges hold the same spans. */
function sameMerges(a: Map<string, MergeSpan | null>, b: Map<string, MergeSpan | null>): boolean {
  if (a.size !== b.size) return false
  for (const [key, x] of b) {
    const y = a.get(key)
    if (x === null ? y !== null : !y || y.rs !== x.rs || y.cs !== x.cs || y.rsDom !== x.rsDom || y.csDom !== x.csDom) return false
  }
  return true
}

/** Links a browser may open on its own; anything else (`javascript:` and the like) goes to the host or is only displayed. */
export const safeHref = (href: string | undefined): boolean => !!href && /^(https?:|mailto:|tel:|ftp:)/i.test(href.trim())

/** A w×h rectangle of color as a background layer, its right and bottom edges `x` and `y` pixels in from the box's. */
const patch = (color: string, x: number, y: number, w: number, h: number) => `linear-gradient(${color}, ${color}) right ${x}px bottom ${y}px / ${w}px ${h}px no-repeat`

/** The widest of some lines, the first of equals. */
function widestOf(lines: (BorderLine | undefined)[]): BorderLine | undefined {
  let widest: BorderLine | undefined
  for (const line of lines) if (line && (!widest || borderWidth(line) > borderWidth(widest))) widest = line
  return widest
}

/**
 * A joint of double lines as background layers over `bg`: a 3×3 grid of strokes, the arms (up, down, left, right) each two
 * strokes, the outer stroke turning the corner and the inner ones meeting at a dot, as box drawing's ╔ ╦ ╬ do; `stroke` is
 * the width of each stroke (`Viewport.doubleStroke`), the gap is the rest.
 */
export function doubleJoint(up: boolean, down: boolean, left: boolean, right: boolean, w: number, h: number, stroke: number, color: string, bg: string): string {
  const t = !up && (left || right)
  const b = !down && (left || right)
  const l = !left && (up || down)
  const r = !right && (up || down)
  const on = [
    [t || l || (up && left), t, t || r || (up && right)],
    [l, false, r],
    [b || l || (down && left), b, b || r || (down && right)],
  ]
  // The three bands of a side from its far edge: [offset, size] of the outer stroke, the gap and the inner stroke.
  const bands = (px: number): [number, number][] => [[px - stroke, stroke], [stroke, px - 2 * stroke], [0, stroke]]
  const cols = bands(w)
  const rows = bands(h)
  const layers: string[] = []
  on.forEach((row, i) => row.forEach((set, j) => set && layers.push(patch(color, cols[j]![0], rows[i]![0], cols[j]![1], rows[i]![1]))))
  return [...layers, patch(bg, 0, 0, w, h)].join(', ')
}

interface CellViewDeps {
  editor: Ref<EditorState | null>
  /** Search matches by `row:col`, and the current one. */
  find: { hitSet: ComputedRef<Set<string>>; current: ComputedRef<string> }
  /** Whether the host listens to `openLink`. */
  hostLinks: () => boolean
  /** List mode's `openRows`: the first column's cells open their rows. */
  openRows: () => boolean
  /** What a cell shows under Excel's Show Formulas. */
  formulaText: (data: CellData) => string
  /** A protected sheet hides the cell's formula (out of the tooltip and Show Formulas). */
  hidden: (row: number, col: number) => boolean
}

export function useCellView(
  s: SheetState,
  geo: Geometry,
  v: Viewport,
  w: Windows,
  sel: Selection,
  f: Formula,
  nav: Navigation,
  ed: Editing,
  deps: CellViewDeps,
) {
  /** Merges of the drawn area by sheet rows: the top-left cell's span, null for covered cells. A merge not drawn in full (or crossing the freeze edge) is drawn as plain cells; under a filter only one-row merges stay. */
  const merges = computed((prev?: Map<string, MergeSpan | null>) => {
    const map = new Map<string, MergeSpan | null>()
    const rowsOk = (d1: number, d2: number) => d2 <= v.frozenRows.value || (d1 >= v.firstRow.value && d2 <= v.lastRow.value)
    const colsOk = (c1: number, c2: number) => c2 <= v.frozenCols.value || (c1 >= v.firstCol.value && c2 <= v.lastCol.value)
    for (const m of w.merges.value) {
      if (s.visible.value && m.top !== m.bottom) continue
      const d1 = s.indexOf(m.top)
      if (d1 === undefined) continue
      const d2 = d1 + m.bottom - m.top
      if (!rowsOk(d1, d2) || !colsOk(m.left, m.right)) continue
      let rsDom = 0
      let csDom = 0
      for (let d = d1; d <= d2; d++) if (geo.heightOf(d) > 0) rsDom++
      for (let c = m.left; c <= m.right; c++) if (geo.widthOf(c) > 0) csDom++
      if (!rsDom || !csDom) continue
      // The top-left cell may be hidden: the merge then starts at its first visible cell.
      const d0 = geo.heightOf(d1) > 0 ? d1 : geo.nextRow(d1, 1)
      const c0 = geo.widthOf(m.left) > 0 ? m.left : geo.nextCol(m.left, 1)
      for (let r = m.top; r <= m.bottom; r++) for (let c = m.left; c <= m.right; c++) map.set(`${r}:${c}`, null)
      map.set(`${s.rowOf(d0)}:${c0}`, { rs: d2 - d0 + 1, cs: m.right - c0 + 1, rsDom, csDom })
    }
    // The same map while the drawn merges are the same: every cell reads it, and sizes and scrolling recompute it.
    return prev && sameMerges(prev, map) ? prev : map
  })
  /** A cell's merge as drawn; no key is built for an area without merges (the grid asks for every drawn cell). */
  const spanOf = (r: number, c: number) => (merges.value.size ? merges.value.get(`${r}:${c}`) : undefined)
  const coveredByMerge = (r: number, c: number) => spanOf(r, c) === null

  /** The most rows a merge drawn from a row spans, by sheet row: a selection's bottom edge matters to a row only that far. */
  const mergeRows = computed(() => {
    const map = new Map<number, number>()
    for (const [key, span] of merges.value) {
      if (span && span.rs > 1) {
        const r = Number(key.slice(0, key.indexOf(':')))
        map.set(r, Math.max(map.get(r) ?? 1, span.rs))
      }
    }
    return map
  })
  /** The search matches by sheet row: their columns. */
  const hitRows = computed(() => {
    const map = new Map<number, Set<number>>()
    for (const key of deps.find.hitSet.value) {
      const at = key.indexOf(':')
      const r = Number(key.slice(0, at))
      let cols = map.get(r)
      if (!cols) map.set(r, (cols = new Set()))
      cols.add(Number(key.slice(at + 1)))
    }
    return map
  })
  /** The frequently changing state that a row's cells read, computed for display row `d` and sheet row `r`. */
  function rowState(d: number, r: number): RowState {
    const rect = sel.selRect.value
    const inRect = !!rect && r >= rect.top && r <= rect.bottom
    const a = s.selected.value
    const fl = nav.flash.value
    const now = deps.find.current.value
    const e = deps.editor.value
    return {
      height: geo.heightOf(d),
      sel: inRect ? { left: rect.left, right: rect.right, top: r === rect.top, below: Math.min(rect.bottom - r, mergeRows.value.get(r) ?? 1), multi: sel.multi.value } : null,
      areas: s.areas.value && s.areas.value.filter((x) => r >= x.top && r <= x.bottom).map((x) => ({ left: x.left, right: x.right })),
      active: a && a.row === r ? a.col : 0,
      hl: f.highlights.value.filter((h) => r >= h.ref.top && r <= h.bottom),
      hits: hitRows.value.get(r),
      hitNow: now && Number(now.slice(0, now.indexOf(':'))) === r ? Number(now.slice(now.indexOf(':') + 1)) : 0,
      flash: fl && fl.sheet === s.sheetName.value && r >= fl.rect.top && r <= fl.rect.bottom ? { left: fl.rect.left, right: fl.rect.right } : null,
      editor: e && e.row === r ? { col: e.col, bar: e.place === 'bar' } : null,
    }
  }

  /** Where a drawn column sits among its neighbors in the same pane, for overflow. */
  const colPlace = computed(() => {
    const map = new Map<number, { list: number[]; i: number }>()
    for (const list of [v.frozenColList.value, v.shownCols.value]) list.forEach((c, i) => map.set(c, { list, i }))
    return map
  })

  /** Whether the draft is empty: what a cell edited from the formula bar draws depends on that, not on its text. */
  const draftBlank = computed(() => !deps.editor.value?.text)

  /** A cell's style by its display row. */
  const styleOf = (d: number, c: number): CellStyle | undefined => w.styleAt(d, c, cellAddress(s.rowOf(d), c))
  const freezeRows = () => s.sheet.value?.freeze?.rows ?? 0
  const freezeCols = () => s.sheet.value?.freeze?.cols ?? 0

  /** A side's line (the cell's own, otherwise the neighbor's facing side: one line in Excel); without one a fill hides the gridline. */
  function edge(line: BorderLine | undefined, fill: string | undefined): { css?: CssLine; width: number } {
    if (line) return lineCss(line)
    const width = v.lineOf(1)
    return { css: fill ? { width: `${width}px`, style: 'solid', color: fill } : undefined, width }
  }
  /** A border line and its width, widened zoomed out to draw at least one screen pixel (`Viewport.lineOf`). */
  function lineCss(line: BorderLine): { css: CssLine; width: number } {
    const width = v.lineOf(borderWidth(line))
    return { css: { ...borderCss(line)!, width: `${width}px` }, width }
  }

  /** Whether the side between two neighboring cells (sheet rows) lies inside one merge, which does not draw it. */
  function inner(r1: number, c1: number, r2: number, c2: number): boolean {
    if (spanOf(r1, c1) === undefined || spanOf(r2, c2) === undefined) return false
    return w.merges.value.some((m) => r1 >= m.top && r2 <= m.bottom && c1 >= m.left && c2 <= m.right)
  }
  /** The line on the side between two neighbors, from the first cell's side `a` or else the second's `b`; none inside a merge. */
  function between(d1: number, c1: number, d2: number, c2: number, a: 'bottom' | 'right', b: 'top' | 'left', first = styleOf(d1, c1)): BorderLine | undefined {
    const line = first?.border?.[a] ?? styleOf(d2, c2)?.border?.[b]
    return line && !inner(s.rowOf(d1), c1, s.rowOf(d2), c2) ? line : undefined
  }

  /**
   * The corner at a cell's bottom-right, where its right and bottom sides meet the line from the right (`across`) and the line
   * from below (`down`). Each side is drawn inside the cell that owns it, so a box's corner falls in a cell outside the box,
   * whose gridlines would cut the box open there; the joint fills it with the widest line, as Excel draws borders over
   * gridlines, and double lines with their two strokes joined (`doubleJoint`). Background layers for `.xs-joint` (style.css);
   * none when no line reaches the corner or the cell's own two lines join there. `bg` shows between double strokes.
   */
  function cornerJoint(d: number, c: number, colRight: number, rowBelow: number, toRight: CellStyle | undefined, below: CellStyle | undefined, rightLine: BorderLine | undefined, bottomLine: BorderLine | undefined, rightW: number, bottomW: number, bg: string): string[] {
    const across = colRight === c ? undefined : between(d, colRight, rowBelow, colRight, 'bottom', 'top', toRight)
    const down = rowBelow === d ? undefined : between(rowBelow, c, rowBelow, colRight, 'right', 'left', below)
    const acrossW = across ? v.lineOf(borderWidth(across)) : 0
    const downW = down ? v.lineOf(borderWidth(down)) : 0
    // A line from the right or from below that the cell's own sides do not cover, or its own line wider than the gridline it
    // meets, which CSS cuts on the diagonal; two lines of its own join by CSS.
    const comesIn = (!!down && (!rightLine || downW > rightW)) || (!!across && (!bottomLine || acrossW > bottomW))
    const cut = (!!bottomLine && !rightLine && bottomW > rightW) || (!!rightLine && !bottomLine && rightW > bottomW)
    if (!comesIn && !cut) return []
    const arms = [rightLine, bottomLine, across, down]
    // Sized as the lines are drawn, so that zoomed out the joint ends where they do.
    const w = v.drawnOf(Math.max(rightW, downW))
    const h = v.drawnOf(Math.max(bottomW, acrossW))
    const color = borderCss(widestOf(arms))!.color
    // A double line as browsers draw it: two strokes, or solid when too thin (or where they differ, see `doubleStroke`).
    const stroke = arms.every((line) => !line || line.style === 'double') ? v.doubleStroke(Math.max(rightW, bottomW, acrossW, downW)) : 0
    return [stroke ? doubleJoint(!!rightLine, !!down, !!bottomLine, !!across, w, h, stroke * v.hairlineOf(), color, bg) : patch(color, 0, 0, w, h)]
  }

  /**
   * A merge's own joints along its right and bottom sides, where a line from a neighbor ends at a row or column boundary
   * inside the merge: the cells there are covered and draw no corner of their own. The line goes over the merge's side
   * where that side is a gridline or narrower, as at a plain cell's corner.
   */
  function mergeJoints(d: number, c: number, d2: number, c2: number, colRight: number, rowBelow: number, rightLine: BorderLine | undefined, bottomLine: BorderLine | undefined, rightW: number, bottomW: number): string[] {
    const layers: string[] = []
    if (colRight !== c2) {
      let up = 0
      for (let dd = d2; dd > d; dd = geo.nextRow(dd, -1)) {
        up += geo.heightOf(dd)
        const above = geo.nextRow(dd, -1)
        const line = between(above, colRight, dd, colRight, 'bottom', 'top')
        const lineW = line ? v.lineOf(borderWidth(line)) : 0
        if (line && (!rightLine || lineW > rightW)) layers.push(patch(borderCss(widestOf([line, rightLine]))!.color, 0, up, v.drawnOf(rightW), v.drawnOf(lineW)))
        if (above === dd) break
      }
    }
    if (rowBelow !== d2) {
      let left = 0
      for (let cc = c2; cc > c; cc = geo.nextCol(cc, -1)) {
        left += geo.widthOf(cc)
        const before = geo.nextCol(cc, -1)
        const line = between(rowBelow, before, rowBelow, cc, 'right', 'left')
        const lineW = line ? v.lineOf(borderWidth(line)) : 0
        if (line && (!bottomLine || lineW > bottomW)) layers.push(patch(borderCss(widestOf([line, bottomLine]))!.color, left, 0, v.drawnOf(lineW), v.drawnOf(bottomW)))
        if (before === cc) break
      }
    }
    return layers
  }

  /** Whether a neighbor may take this cell's overflowing text: loaded, empty, not merged, not being edited. */
  function free(d: number, c: number, row: RowState): boolean {
    const r = s.rowOf(d)
    if (!w.emptyAt(d, c) || spanOf(r, c) !== undefined || ed.pendingAt(r, c) !== undefined) return false
    if (s.formulaView.value && w.formulaOfRow(r, c) !== undefined) return false
    return row.editor?.col !== c
  }
  /** Text overflow as Excel draws it: left-aligned text runs right over empty cells, right-aligned text left, centered text both ways. */
  function overflowOf(d: number, c: number, h: Horizontal, bg: string, row: RowState): CellView['ov'] {
    const place = colPlace.value.get(c)
    if (!place) return undefined
    const run = (dir: 1 | -1, need?: (col: number) => boolean) => {
      let px = 0
      for (let i = place.i + dir; i >= 0 && i < place.list.length && px < OVERFLOW_MAX; i += dir) {
        const col = place.list[i]!
        if (!free(d, col, row) || (need && !need(col))) break
        px += geo.widthOf(col)
      }
      return px
    }
    if (h === 'centerContinuous') {
      const right = run(1, (col) => styleOf(d, col)?.alignment?.horizontal === 'centerContinuous')
      return right ? { left: 0, right, justify: 'center', bg } : undefined
    }
    if (h === 'left') {
      const right = run(1)
      return right ? { left: 0, right, justify: 'flex-start', bg } : undefined
    }
    if (h === 'right') {
      const left = run(-1)
      return left ? { left, right: 0, justify: 'flex-end', bg } : undefined
    }
    if (h === 'center') {
      const side = Math.min(run(1), run(-1))
      return side ? { left: side, right: side, justify: 'center', bg } : undefined
    }
    return undefined
  }

  /** Background layers, top first: the note indicator, selection and highlight tints, the data bar at the bottom. */
  function layers(css: Record<string, string>, list: Layer[]): void {
    if (!list.length) return
    css.backgroundImage = list.map((l) => l.img).join(', ')
    css.backgroundSize = list.map((l) => l.size).join(', ')
    css.backgroundPosition = list.map((l) => l.pos).join(', ')
    css.backgroundRepeat = list.map((l) => l.repeat ?? 'no-repeat').join(', ')
  }

  /** Everything needed to draw cell (r, c); `d` is its display row, `frozen` whether its row is frozen, `row` its row's state (`rowState`). */
  function cellView(d: number, r: number, c: number, frozen: boolean, row: RowState): CellView {
    const addr = cellAddress(r, c)
    const at = cellRect(r, c)
    const cell = w.cellData(d, c, addr)
    // A protected sheet's hidden formula: the tooltip has the value only, and Show Formulas draws the cell empty, as Excel for Mac does.
    const secret = cell.formula !== undefined && deps.hidden(r, c)
    const data = secret ? { ...cell, formula: undefined } : cell
    const span = spanOf(r, c)
    // The merge's last row: by display index (geometry, neighbors) and by sheet row (selection, tables); under a filter merges are one row.
    const d2 = span ? d + span.rs - 1 : d
    const r2 = span ? r + span.rs - 1 : r
    const c2 = span ? c + span.cs - 1 : c
    const st = data.style
    const m = s.messages.value
    const pendingText = ed.pendingAt(r, c)
    const look = data.look
    // A rule that hides the value leaves only the bar or the icon; the tooltip still has the value.
    const barDraft = pendingText === undefined && !!row.editor && row.editor.bar && row.editor.col === c
    // Show Formulas: the formula or the unformatted constant, without the number format's color; a formula aligns and overflows as text
    const formulas = s.formulaView.value
    const shownText = pendingText !== undefined ? (pendingText ?? '') : barDraft ? '' : formulas ? (secret ? '' : deps.formulaText(data)) : look?.hideValue ? '' : data.text
    const value = formulas && data.formula !== undefined ? shownText : data.value
    const hasText = barDraft ? !draftBlank.value : shownText !== ''

    const css: Record<string, string> = fontCss(st, formulas ? undefined : data.color)
    if (frozen) css.top = v.stickyTop(d)
    if (c <= v.frozenCols.value) css.left = v.stickyLeft(c)

    // Borders: right and bottom are the cell's own gridlines; top and left only at the sheet's edge (otherwise the neighbor draws them).
    const rightStyle = span ? styleOf(d, c2) : st
    const bottomStyle = span ? styleOf(d2, c) : st
    const colRight = geo.nextCol(c2, 1)
    const rowBelow = geo.nextRow(d2, 1)
    const nextC = colRight !== c2 ? styleOf(d, colRight) : undefined
    const nextR = rowBelow !== d2 ? styleOf(rowBelow, c) : undefined
    const rightLine = rightStyle?.border?.right ?? nextC?.border?.left
    const bottomLine = bottomStyle?.border?.bottom ?? nextR?.border?.top
    const right = edge(rightLine, c2 === freezeCols() ? undefined : (rightStyle?.fill?.color ?? nextC?.fill?.color))
    const bottom = edge(bottomLine, d2 === freezeRows() ? undefined : (bottomStyle?.fill?.color ?? nextR?.fill?.color))
    if (right.css) setSide(css, 'Right', right.css)
    if (bottom.css) setSide(css, 'Bottom', bottom.css)
    let topWidth = 0
    if (st?.border?.top && !geo.hasRow(d, -1)) {
      const top = lineCss(st.border.top)
      setSide(css, 'Top', top.css)
      topWidth = top.width
    }
    if (st?.border?.left && !geo.hasCol(c, -1)) setSide(css, 'Left', lineCss(st.border.left).css)

    // Insets: formula ranges, the selection's border and table borders; tints and bars as background layers.
    const shadows: string[] = []
    const bg: Layer[] = []
    const full = '100% 100%'
    if (data.note) bg.push({ img: 'linear-gradient(to bottom left, var(--xs-note) 50%, transparent 50%)', size: '7px 7px', pos: 'right top' })
    const rs = row.sel
    const inSel = !!rs && c >= rs.left && c <= rs.right
    const active = row.active === c
    if (rs && inSel && rs.multi) {
      if (!active) bg.push({ img: 'linear-gradient(var(--xs-sel-tint), var(--xs-sel-tint))', size: full, pos: '0 0' })
      if (rs.top) shadows.push('inset 0 1px 0 0 var(--xs-accent)')
      if (r2 - r >= rs.below) shadows.push('inset 0 -1px 0 0 var(--xs-accent)')
      if (c === rs.left) shadows.push('inset 1px 0 0 0 var(--xs-accent)')
      if (c2 >= rs.right) shadows.push('inset -1px 0 0 0 var(--xs-accent)')
    }
    // a cell of another area is tinted once, however many areas cover it
    const inArea = !inSel && !!row.areas?.some((x) => c >= x.left && c <= x.right)
    if (inArea && !active) bg.push({ img: 'linear-gradient(var(--xs-sel-tint), var(--xs-sel-tint))', size: full, pos: '0 0' })
    const hit = !!row.hits?.has(c)
    if (hit) bg.push({ img: 'linear-gradient(var(--xs-hit), var(--xs-hit))', size: full, pos: '0 0' })
    const hl = row.hl.length ? f.highlightAt(r, c, row.hl) : null
    if (hl) {
      shadows.push(...hl.edges)
      for (const t of hl.tints) bg.push({ img: t, size: full, pos: '0 0' })
    }
    let tableHead = false
    for (const t of w.tables.value) {
      if (!rectContains(t.rect, at)) continue
      if (r === t.headerRow) tableHead = true
      if (data.tablesStyled) break
      if (r === t.rect.top) shadows.push('inset 0 1px 0 0 var(--xs-table-line)')
      if (r2 >= t.rect.bottom) shadows.push('inset 0 -1px 0 0 var(--xs-table-line)')
      if (c === t.rect.left) shadows.push('inset 1px 0 0 0 var(--xs-table-line)')
      if (c2 >= t.rect.right) shadows.push('inset -1px 0 0 0 var(--xs-table-line)')
    }
    // Joints: the corner is at the merge's bottom-right, with its neighbors there (the ones above for a plain cell).
    const cornerRight = span && colRight !== c2 ? styleOf(d2, colRight) : nextC
    const cornerBelow = span && rowBelow !== d2 ? styleOf(rowBelow, c2) : nextR
    const cellBg = st?.fill?.color ?? (tableHead && !data.tablesStyled ? 'var(--xs-table-head-bg)' : 'var(--xs-bg)')
    const joints = cornerJoint(d2, c2, colRight, rowBelow, cornerRight, cornerBelow, rightLine, bottomLine, right.width, bottom.width, cellBg)
    if (span) joints.push(...mergeJoints(d, c, d2, c2, colRight, rowBelow, rightLine, bottomLine, right.width, bottom.width))
    if (joints.length) Object.assign(css, { '--xs-joint-bg': joints.join(', '), '--xs-joint-r': `${right.width}px`, '--xs-joint-b': `${bottom.width}px` })
    if (look?.bar) bg.push(...barLayers(look.bar))
    bg.push(...patternLayers(st?.fill))
    if (shadows.length) css.boxShadow = shadows.join(', ')
    layers(css, bg)

    const lock = ed.lockAt(r, c)
    // List mode: a drill-down cell, or a first-column cell below the header that opens its row.
    const rowLink = !data.drill && c === 1 && deps.openRows() && r > freezeRows()
    const cls = [
      'xs-cell',
      active ? 'xs-active' : '',
      inSel ? 'xs-sel' : '',
      inArea ? 'xs-area' : '',
      row.flash && c >= row.flash.left && c <= row.flash.right ? 'xs-flash' : '',
      hit ? 'xs-hit' : '',
      hit && row.hitNow === c ? 'xs-hit-now' : '',
      pendingText !== undefined ? 'xs-pending' : '',
      lock !== null ? 'xs-locked' : '',
      tableHead ? 'xs-thead' : '',
      tableHead && data.tablesStyled ? 'xs-thead-styled' : '',
      frozen && c <= v.frozenCols.value ? 'xs-fz-corner' : frozen ? 'xs-fz-row' : c <= v.frozenCols.value ? 'xs-fz-col' : '',
      // The workbook's freeze edge is always shown: with the lock on it separates the sticky panes, with it off it shows what the lock freezes.
      d2 === freezeRows() ? 'xs-fz-edge-b' : '',
      c2 === freezeCols() ? 'xs-fz-edge-r' : '',
      data.drill ? 'xs-drill' : '',
      rowLink ? 'xs-rowlink' : '',
      joints.length ? 'xs-joint' : '',
    ]

    const titleParts = [data.formula !== undefined ? `=${data.formula}\n${data.text}` : data.text]
    if (lock !== null) titleParts.push(m.locked(lock))
    if (pendingText !== undefined) titleParts.push(m.pending)

    // The content box: exactly the row's height (a <tr> height is a minimum), with text clipped as in Excel.
    const h = horizontalOf(st, value)
    const wraps = wrapsOf(st)
    const vAlign = verticalOf(st)
    const boxH = Math.max(0, (span ? geo.spanHeight(d, span.rs) : row.height) - CELL_PAD_V * 2 - bottom.width - topWidth)
    const box: CellView['box'] = {
      class: ['xs-in', wraps ? 'xs-wrap' : '', vAlign === 'top' ? 'xs-top' : vAlign === 'center' ? 'xs-mid' : 'xs-bot'],
      style: { ...alignCss(h, st?.alignment?.indent ?? 0), height: `${boxH}px` },
    }

    const view: CellView = {
      attrs: {
        class: cls,
        style: css,
        title: rowLink ? m.openRow : titleParts.filter(Boolean).join('\n\n'),
        'data-cell': `${r}:${c}`,
        role: 'gridcell',
        'aria-colindex': c + 1,
        'aria-selected': active || inSel || inArea ? 'true' : 'false',
        ...(lock !== null ? { 'aria-readonly': 'true' as const } : {}),
      },
      active,
      box,
      kind: 'text',
      text: shownText,
      deco: decorationCss(st, false),
    }
    const runs = (link = false) => richRuns(view.text, data.value, pendingText === undefined && !barDraft && !data.formula ? data.richText : undefined, s.defaultFont.value, st, formulas ? undefined : data.color, data.look?.style?.font, link)
    view.runs = runs()
    if (view.runs) view.deco = {}
    if (barDraft) view.draft = {}
    if (span) {
      view.attrs.rowspan = span.rsDom
      view.attrs.colspan = span.csDom
    }
    if (look?.icon) {
      view.icon = look.icon
      box.class.push('xs-iconic')
      // The icon alone follows the cell's alignment (General at the left), as Excel's Show Icon Only does.
      if (!hasText) {
        view.kind = 'icon'
        const own = st?.alignment?.horizontal
        box.style.justifyContent = own === 'center' || own === 'centerContinuous' ? 'center' : own === 'right' ? 'flex-end' : 'flex-start'
        return view
      }
    }
    const link = data.link
    if (link && pendingText === undefined) {
      view.link = link
      view.deco = decorationCss(st, true)
      view.runs = runs(true)
      if (view.runs) view.deco = {}
      view.kind = link.location ? 'place' : safeHref(link.href) ? 'href' : (link.href || link.target) && deps.hostLinks() ? 'host' : 'dead'
      return view
    }
    // Rotated text is aligned in its cell as a box of its own and does not overflow into its neighbors.
    const rot = view.draft || !hasText ? null : rotationOf(st)
    if (rot !== null) {
      view.rot = rot === 'vertical' ? { vertical: true } : rotatedBox(shownText, textFont(st, s.defaultFont.value), rot)
      return view
    }
    if (h === 'fill') {
      view.kind = 'fill'
      if (view.draft) view.draft.fill = geo.spanWidth(c, span?.cs ?? 1)
      else view.text = fillText(shownText, geo.spanWidth(c, span?.cs ?? 1))
      view.runs = runs()
    } else if (!span && !wraps && hasText && (overflows(value) || h === 'centerContinuous')) {
      const ov = overflowOf(d, c, h, st?.fill?.color ?? 'var(--xs-bg)', row)
      if (ov) {
        view.kind = 'overflow'
        view.ov = ov
        cls.push('xs-spill')
      }
    }
    return view
  }

  return { spanOf, coveredByMerge, rowState, cellView }
}

export type CellViews = ReturnType<typeof useCellView>
