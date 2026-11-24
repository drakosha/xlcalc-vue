// The component's wiring: state, geometry, windows, selection, editing, copy and fill, jumps, the source's events and the viewport's size.
import { computed, nextTick, onBeforeUnmount, onMounted, ref, triggerRef, watch } from 'vue'
import { linesKey, parseCell, rangeAddress, sameName } from 'xlcalc/a1'
import type { CellStyle } from 'xlcalc/contract'
import { errorText } from '../failure'
import type { SheetInfo, SheetWindow } from '../contract/source'
import { useCellView } from './cell-view'
import { useConditional } from './cf-commands'
import { useClip } from './clip'
import { useCommands, type SheetTarget } from './commands'
import type { ListSort, PivotDialogRequest, SheetLinkEvent, SheetViewApi, SheetViewProps, SheetViewState, SheetWatch, SheetZoomEvent } from '../contract/view'
import { useEditing, type EditorState } from './editing'
import { useExplain } from './explain'
import { useExtras } from './extras'
import { useFill } from './fill'
import { useFormula } from './formula'
import { useFormulaView } from './formula-view'
import { useGoTo } from './goto'
import { useSpecial } from './special'
import { useStatistics } from './statistics'
import { usePanes } from './panes'
import { useSplit } from './split'
import { useLinks } from './links'
import { usePoint } from './point'
import { colPx, MAX_COL_PX, MAX_ROW_PX, MIN_COL_PX, MIN_ROW_PX, ptFromPx, useGeometry, widthFromPx } from './geometry'
import { isShortcut, onMac, shortcutLetter } from './keys'
import { useMenu } from './menu'
import { useMerge } from './merge'
import { useCreateNames } from './create-names'
import { useNameDialogs } from './name-dialogs'
import { useNames } from './names'
import { useNavigation } from './navigation'
import { useNotes } from './notes'
import { useOutline } from './outline'
import { useProtection } from './protection'
import { useSelection } from './selection'
import { useSheetLook } from './sheet-look'
import { cellRect } from '../rect'
import { useAutoSum } from './autosum'
import { useCalculation } from './calculation'
import { usePivots } from './pivots'
import { usePivotCreate } from './pivot-create'
import { useSlicers } from './slicers'
import { usePivotDialogs } from './pivot-dialogs'
import { usePivotFilter } from './pivot-filter'
import { usePivotMenu } from './pivot-menu'
import { useAutoFilter } from './autofilter'
import { usePainter } from './painter'
import { useSpellCheck } from './spell-check'
import { useTables } from './tables'
import { useTrace } from './trace'
import { useValidation, useValidationAlert, VALIDATION_DELAY_MS } from './validation'
import { useValidationDialog } from './validation-dialog'
import { createState } from './state'
import { useFilter } from './filter'
import { useFind } from './find'
import { useList } from './list'
import { useTotals } from './totals'
import { useViewport } from './viewport'
import { useWatch } from './watch'
import { useWindows } from './windows'
import { useZoom } from './zoom'

export interface SheetEmit {
  (e: 'state', state: SheetViewState | null): void
  (e: 'openLink', link: SheetLinkEvent): void
  (e: 'sort', sort: ListSort): void
  (e: 'cellDrill', cell: { sheet: string; cell: string }): void
  (e: 'rowOpen', row: { sheet: string; row: number }): void
  (e: 'zoom', change: SheetZoomEvent): void
  (e: 'watches', list: SheetWatch[]): void
  (e: 'pivotDialog', request: PivotDialogRequest): void
}

/** How long a message stays. */
const MESSAGE_MS = 6000

/**
 * The sheet to display once the sheets have been read again: the requested one; otherwise the same one (`keep`); otherwise,
 * as Excel moves on from a deleted or hidden sheet, the next visible sheet from its position, or the previous one at the
 * end. Names match case-insensitively, as Excel's do.
 */
function sheetAfter(list: SheetInfo[], name: string, at: number, target: SheetTarget | null): { index: number; keep: boolean } {
  const shown = (i: number) => i >= 0 && !list[i]!.hidden
  if (target) {
    const i = list.findIndex((x) => sameName(x.name, target.name))
    if (shown(i)) return { index: i, keep: target.keep }
  }
  const i = list.findIndex((x) => sameName(x.name, name))
  if (shown(i)) return { index: i, keep: true }
  const from = i >= 0 ? i + 1 : Math.max(0, at)
  for (let j = from; j < list.length; j++) if (shown(j)) return { index: j, keep: false }
  for (let j = Math.min(from, list.length) - 1; j >= 0; j--) if (shown(j)) return { index: j, keep: false }
  return { index: Math.min(Math.max(0, at), list.length - 1), keep: false }
}

export function useSheet(props: SheetViewProps, emit: SheetEmit, hostLinks: () => boolean) {
  const s = createState(props)
  const geo = useGeometry(s)
  const v = useViewport(s, geo)
  // A split window's panes: each draws and scrolls apart, the active one is the viewport above.
  const panes = usePanes(s, geo, v, { measure: () => sel.measure(), scrolled: onScroll, ensure: () => w.ensure() })
  const w = useWindows(s, v, geo, panes)
  // Excel's sheet protection: the displayed sheet's locked and hidden cells, its alert, Protect Sheet and Unprotect Sheet.
  const protection = useProtection(s, w, { ask: (a) => alerts.ask(a), protect: (sheet, p) => cmd.protect(sheet, p) })
  const sel = useSelection(s, geo, v, { on: () => protection.limitsSelection.value, selectable: protection.selectable })
  const zoom = useZoom(s, v, sel, { given: () => props.zoom, changed: (sheet, pct) => emit('zoom', { sheet, zoom: pct }) })
  const editor = ref<EditorState | null>(null)
  const f = useFormula(s, w, sel, computed(() => editor.value?.text ?? null), protection.hiddenAt)

  // ── messages: one line at the bottom, the last one wins ──
  const message = ref<string | null>(null)
  let messageTimer: ReturnType<typeof setTimeout> | null = null
  function notify(text: string): void {
    if (messageTimer) clearTimeout(messageTimer)
    message.value = text
    messageTimer = setTimeout(() => (message.value = null), MESSAGE_MS)
  }
  const dismiss = () => (message.value = null)
  const look = useSheetLook(s, notify)

  // The workbook's defined names, read once per source and again after a change; the Name Box, Formula AutoComplete and the names' dialogs use them.
  const names = useNames(s, { reload, reloads: () => reloads, apply: (changes) => w.applyChanges(changes), scan: f.scanOptions })
  const nav = useNavigation(s, sel, f, { pickSheet, notify, names })
  const watches = useWatch(s, sel, nav, { given: () => props.watches, changed: (list) => emit('watches', list), notify })
  const cellInput = ref<HTMLTextAreaElement | null>(null)
  const barInput = ref<HTMLTextAreaElement | null>(null)
  /** Excel's formula bar expanded to several lines; it stays so until toggled, whatever the cell. */
  const barOpen = ref(false)
  const toggleBar = () => (barOpen.value = !barOpen.value)
  /** Excel's Ctrl+Shift+U (on a Mac too, with any layout): expands or collapses the formula bar; true when handled. */
  function barKey(e: KeyboardEvent): boolean {
    if (!e.ctrlKey || !e.shiftKey || e.altKey || e.metaKey || shortcutLetter(e) !== 'u') return false
    e.preventDefault()
    toggleBar()
    return true
  }
  const alerts = useValidationAlert()
  const ed = useEditing(s, w, sel, f, editor, { notify, reload, pickSheet, cellInput, barInput, barKey, point: (e) => point.key(e), alert: alerts.ask, names: () => names.formulaNames.value, nameOrder: names.compare, calls: names.called, protection, pivots: { refuseEdit: (row, col) => pivots.refuseEdit(row, col) } })
  const point = usePoint(s, sel, v, editor, { input: ed.inputOf, show: ed.focusEditor, closeList: ed.ac.close, scan: f.scanOptions, commit: ed.commit, paneAt: panes.cellAtPoint })
  // Excel's data validation on the active cell: its dropdown list and input message; an item goes to the source's pick, which writes it as Excel does, otherwise in as typed, past the rule.
  const validation = useValidation({
    source: () => s.source(),
    sheet: () => s.sheetName.value,
    active: () => s.selected.value,
    text: () => (s.selected.value ? w.textOfRow(s.selected.value.row, s.selected.value.col) : ''),
    pick: (text, at, item) => {
      const a = parseCell(at.cell)
      if (!s.editable.value || !a || at.sheet !== s.sheetName.value) return
      if (ed.blocked(cellRect(a.row, a.col))) return
      const source = s.source()
      const entry = [{ sheet: at.sheet, cell: at.cell, text }]
      // a rejected pick (the list changed meanwhile) requests the rule again, so the list shows what the source holds now
      if (source.pick) void ed.run(() => source.pick!(at.sheet, at.cell, item, text), entry, null, null).then((out) => out.ok || validation.refresh())
      else void ed.send(entry, null, { accept: true })
    },
  })
  const extras = useExtras(s, sel, w, ed, { notify, changed: () => validation.refresh(), blocks: protection.blocks })
  const totals = useTotals(s, w, sel)
  const filter = useFilter(s, w, notify)
  const find = useFind(s, sel, notify)
  const explain = useExplain(s, f)
  const formulaView = useFormulaView(s, f)
  const viewDeps = { editor, hostLinks, find, openRows: () => !!props.openRows, formulaText: formulaView.textOf, hidden: protection.hiddenAt }
  const views = useCellView(s, geo, v, w, sel, f, nav, ed, viewDeps)
  /** Each pane's cells as drawn: its merges and overflow follow what that pane draws. */
  const paneViews = panes.viewports.map((pv) => useCellView(s, geo, pv, w, sel, f, nav, ed, viewDeps))
  const list = useList(s, w, emit, props)
  /** The active cell's formatting, from its loaded window: the `state` event and the font shortcuts use it. */
  const activeLook = computed(() => (s.selected.value ? w.lookOfRow(s.selected.value.row, s.selected.value.col) : null))
  const cmd = useCommands(s, sel, ed, {
    reload,
    reloads: () => reloads,
    repaints: () => repaints,
    target: (t) => (target = t),
    activeStyle: () => activeLook.value?.style,
    frozen: () => v.bookFreeze.value,
    middlePanes: () => v.middlePanes(),
    splitPanes: () => panes.freezeLines(),
    showFreeze: (sheet, on) => v.showFreeze(sheet, on),
    structured: (op) => {
      originalWidths.clear()
      filter.moveColumns(op)
    },
    blocks: protection.blocks,
  })
  const clip = useClip(s, w, sel, v, ed, cmd, totals, { notify, editor, colShown: (col) => geo.widthOf(col) > 0, protection })
  const painter = usePainter(s, sel, v, ed, cmd, { formats: () => protection.can('formatCells') })
  const fill = useFill(s, geo, v, sel, ed, cmd, { editor, paneAt: panes.cellAtPoint, activePane: () => panes.active.value })
  const outline = useOutline(s, v, sel, cmd, { notify, ask: (op) => menu.askOutline(op) })
  const links = useLinks(s, sel, w, f, ed, extras, {
    notify,
    single: () => !!merge.area.value && !!sel.fullRect.value && rangeAddress(merge.area.value) === rangeAddress(sel.fullRect.value),
    goPlace: (text) => goto.jump(text),
    names: () => names.boxNames.value.map((n) => n.name),
    hostLinks,
    openLink: (link) => emit('openLink', link),
  })
  const notes = useNotes(s, w, extras, { author: () => props.noteAuthor })
  // the PivotTable Fields pane's requests for a field's dialogs open the sheet's; others go on to the host
  const pivots = usePivots(s, cmd, protection, { dialog: (request) => (pivotMenu.handles(request) ? void pivotMenu.request(request).then((done) => done || emit('pivotDialog', request)) : emit('pivotDialog', request)), ask: alerts.ask })
  const pivotDialogs = usePivotDialogs(s, cmd, { pivots, protection, sel, locale: f.localeReady })
  const pivotFilter = usePivotFilter(s, pivotDialogs)
  const pivotMenu = usePivotMenu(s, pivotDialogs, pivotFilter)
  const slicers = useSlicers(s, cmd, pivots, {
    ask: alerts.ask,
    geo,
    middle: () => {
      const pv = split.split.value ? (panes.viewports[panes.active.value] ?? v) : v
      const b = pv.viewBox.value
      return pv.cellAt(pv.leadW.value + b.width / 2, pv.headH.value + b.height / 2)
    },
  })
  const menu = useMenu(s, sel, cmd, { pickSheet, tabs: () => tabs.value, outline, clip, filter, explain, frozen: () => v.bookFreeze.value, defineName: { available: () => names.editable.value, run: () => nameDialogs.define() }, cellNotes: () => notes.items(), cellLinks: () => links.items(), cellPivots: () => pivotMenu.items(pivots.items()), cellPivotsLast: () => pivots.lastItems(), object: { items: slicers.items, name: () => slicers.selected.value?.name ?? '' }, protection })
  const merge = useMerge(s, w, sel, cmd, { ask: alerts.ask, blocked: () => protection.blocks('merge') })
  const goto = useGoTo(s, sel, nav, { ask: alerts.ask, names })
  const special = useSpecial(s, sel, { ask: alerts.ask, notify })
  /** Excel's Symbol dialog: open over an editable sheet with an active cell; it inserts into the edit it keeps open. */
  const symbolOpen = ref(false)
  function openSymbol(): boolean {
    if (!s.editable.value || !s.selected.value) return false
    symbolOpen.value = true
    return true
  }
  function closeSymbol(): void {
    symbolOpen.value = false
    if (editor.value) ed.focusEditor()
    else s.focusGrid()
  }
  /** Excel's Insert Function dialog: open over an editable sheet whose source lists its functions; it keeps an open edit open. */
  const insertFunctionOpen = ref(false)
  const canInsertFunction = computed(() => s.editable.value && !!s.sourceMethod('functionNames'))
  function openInsertFunction(): boolean {
    if (!canInsertFunction.value) return false
    insertFunctionOpen.value = true
    return true
  }
  function closeInsertFunction(name?: string): void {
    insertFunctionOpen.value = false
    if (name) ed.insertFunction(name)
    else if (editor.value) ed.focusEditor()
    else s.focusGrid()
  }
  const nameDialogs = useNameDialogs(s, sel, names, { editing: () => editor.value !== null })
  const createNames = useCreateNames(s, sel, names, { editing: () => editor.value !== null, ask: alerts.ask, notify })
  const statistics = useStatistics(s, notify)
  const split = useSplit(s, geo, v, panes, notify)
  // Excel's Trace Dependents, table commands and Spelling; the arrows end with copy mode's hook, so after `useClip`.
  const trace = useTrace(s, v, w, notify)
  const tables = useTables(s, w, sel, cmd)
  const pivotCreate = usePivotCreate(s, cmd, { tables, nextSheetName: () => menu.nextSheetName(), goPlace: (text) => nav.goPlace(text) })
  const autoFilter = useAutoFilter(s, sel, cmd, filter, notify)
  const autoSum = useAutoSum(s, ed, { editing: () => editor.value !== null })
  const spell = useSpellCheck(s, sel, ed, notify)
  const rules = useValidationDialog(s, sel, w, { scan: f.scanOptions, ask: alerts.ask, notify, changed: () => validation.refresh(), blocked: () => protection.blocks('rules') })
  const cf = useConditional(s, sel, w, ed, { notify, scan: f.scanOptions, blocked: () => protection.blocks('format') })
  const calc = useCalculation(s, ed)

  /** What the host's template ref gets: the commands as the sheet's own keys and menus run them. */
  const api: SheetViewApi = {
    undo: () => ed.stepHistory('undo'),
    redo: () => ed.stepHistory('redo'),
    format: cmd.format,
    structure: (op) => cmd.structure(op),
    outline: cmd.outline,
    formatCells: (at) => cmd.openFormat(at),
    freezePanes: cmd.freeze,
    reapplyFilter: filter.reapply,
    explain: explain.show,
    merge: merge.run,
    goTo: goto.openGoTo,
    goToSpecial: special.openSpecial,
    insertSymbol: openSymbol,
    fillDown: () => fill.fillFrom('down'),
    fillRight: () => fill.fillFrom('right'),
    showFormulas: formulaView.show,
    showGridlines: (on) => look.show('gridlines', on),
    showHeadings: (on) => look.show('headings', on),
    showNotes: (on) => notes.showAll(on),
    split: split.toggle,
    defineName: nameDialogs.define,
    nameManager: nameDialogs.openManager,
    createNames: createNames.open,
    workbookStatistics: statistics.open,
    setZoom: (z) => (z === 'selection' ? zoom.fitSelection() : zoom.apply(z)),
    watchWindow: (open) => watches.setOpen(open),
    traceDependents: trace.traceDependents,
    removeArrows: trace.removeArrows,
    insertTable: tables.openCreate,
    setTableStyle: tables.setStyle,
    convertToRange: tables.convert,
    deleteTable: tables.remove,
    checkSpelling: spell.check,
    autoSum: (fn) => autoSum.run(fn),
    insertFunction: openInsertFunction,
    pasteSpecial: clip.openSpecial,
    filterColumn: () => {
      const a = s.selected.value
      if (!a || !filter.canFunnel(a.col)) return false
      // the AutoFilter's button on its header row, or the column letter
      const at = s.scroller.value?.querySelector<HTMLElement>(filter.auto.value ? `[data-xs-af="${a.col}"]` : `.xs-head[data-col="${a.col}"]`)
      void filter.openFunnel(a.col, (at ?? s.scroller.value)?.getBoundingClientRect())
      return true
    },
    clearFilter: () => {
      if (!filter.active.value) return false
      filter.clear()
      return true
    },
    sortColumn: (dir) => {
      const a = s.selected.value
      if (!a || !filter.canFunnel(a.col)) return false
      filter.setSort(a.col, dir)
      return true
    },
    toggleAutoFilter: autoFilter.toggle,
    formatPainter: (mode) => painter.start(mode),
    clear: extras.clear,
    insertLink: links.open,
    dataValidation: rules.open,
    ...cf.api,
    calculate: calc.calculate,
    setCalculation: calc.setMode,
    refreshAll: calc.refreshAll,
    refreshPivot: pivots.refresh,
    insertPivotTable: pivotCreate.open,
    fieldList: pivots.fieldList,
    pivotDialog: pivots.dialog,
    insertSlicer: () => slicers.openInsert(false),
    insertTimeline: () => slicers.openInsert(true),
    slicerSettings: slicers.openSettings,
    reportConnections: slicers.openConnections,
    pivotCommand: pivotDialogs.command,
    groupPivot: pivotDialogs.group,
    ungroupPivot: pivotDialogs.ungroup,
    pivotDesign: pivotDialogs.design,
    protectSheet: protection.open,
    unprotectSheet: protection.unprotect,
  }

  // ── sheets ──
  /** Tabs: sheets hidden in the workbook get no tab, as in Excel; their indexes stay. */
  const tabs = computed(() => s.sheets.value.map((x, i) => ({ sheet: x, i })).filter(({ sheet }) => !sheet.hidden))
  /** Excel shows the tabs with a single sheet too; `hideLoneTab` shows them only from two. */
  const showTabs = computed(() => tabs.value.length > (props.hideLoneTab ? 1 : 0))
  const hasLayout = () => typeof s.source().layout === 'function'

  /** Makes a sheet active: windows, sizes, selection and scroll start over. */
  function activate(index: number): void {
    w.reset()
    w.resetSizes()
    editor.value = null
    s.active.value = index
    s.grown.value = { rows: 0, cols: 0 }
    s.reach.value = { rows: 0, cols: 0 }
    s.selected.value = s.sheet.value ? { row: 1, col: 1 } : null
    s.extent.value = null
    s.userWidths.value = hasLayout() ? {} : (s.memory.recall<Record<number, number>>(`widths:${s.sheetName.value}`) ?? {})
    originalWidths.clear()
    v.readFreeze()
    formulaView.read()
    filter.restore()
    zoom.enter()
    s.scrollGridTo(0, 0)
    panes.enter()
    w.ensure()
  }
  async function pickSheet(index: number): Promise<void> {
    if (index === s.active.value || !s.sheets.value[index]) return
    activate(index)
    await nextTick()
  }

  let initSeq = 0
  /** Reads the workbook from the start: sheets, the first visible sheet, and a pending focus. */
  async function init(): Promise<void> {
    const mine = ++initSeq
    const outdated = s.outdated()
    reloadSeq++
    names.read()
    void calc.read()
    clip.clear()
    w.reset()
    s.failure.value = null
    s.sheets.value = []
    s.active.value = -1
    s.loading.value = true
    try {
      const list = await s.source().sheets()
      if (mine !== initSeq || outdated()) return
      s.sheets.value = look.apply(list)
      const first = list.findIndex((x) => !x.hidden)
      activate(first >= 0 ? first : 0)
      const focus = nav.takePendingFocus()
      if (focus) await nav.goPlace(focus)
    } catch (e) {
      if (mine !== initSeq || outdated()) return
      s.loading.value = false
      s.failure.value = s.failureOf(e)
    }
  }
  let reloads = 0
  let repaints = 0
  let target: SheetTarget | null = null
  /** The latest reload: an earlier one answered later drops its list, as does one of a replaced workbook. */
  let reloadSeq = 0
  /** Reads the sheets and windows again, keeping the sheet, selection and scroll (a reload event or a conflict); a deleted or hidden sheet gives way to its neighbor. */
  async function reload(): Promise<void> {
    reloads++
    const mine = ++reloadSeq
    const outdated = s.outdated()
    const name = s.sheetName.value
    const at = s.active.value
    const asked = target
    names.read()
    void calc.read()
    try {
      const list = await s.source().sheets()
      if (mine !== reloadSeq || outdated()) return
      if (target === asked) target = null
      s.sheets.value = look.apply(list)
      const next = sheetAfter(list, name, at, asked)
      if (!next.keep) return activate(next.index)
      s.active.value = next.index
    } catch (e) {
      if (mine !== reloadSeq || outdated()) return
      if (target === asked) target = null
      s.failure.value = s.failureOf(e)
      return
    }
    s.grown.value = { rows: 0, cols: 0 }
    // The old windows and sizes stay on screen until the first new window replaces them
    w.refresh(() => {
      if (hasLayout()) s.userWidths.value = {}
    })
    if (filter.active.value) void filter.refresh()
    w.ensure()
  }
  /** The source's `sheets` event: the sheets read again with the windows, sizes and the display filter's rows kept; a reload started meanwhile wins. */
  async function relist(): Promise<void> {
    const since = reloadSeq
    const outdated = s.outdated()
    const name = s.sheetName.value
    try {
      const list = await s.source().sheets()
      const i = list.findIndex((x) => sameName(x.name, name))
      if (since !== reloadSeq || outdated() || i < 0) return
      s.sheets.value = look.apply(list)
      s.active.value = i
    } catch {
      // the sheets stay as they were until the next reload
    }
  }
  function retry(): void {
    void init()
  }

  /** A grip captures the pointer for its drag: the page neither selects nor scrolls, and the grid does not select the cell under it. */
  function holdPointer(e: PointerEvent): void {
    ;(e.target as HTMLElement).setPointerCapture?.(e.pointerId)
    e.preventDefault()
    e.stopPropagation()
  }

  // ── column width with the mouse ──
  /** Workbook widths before the first resize in this session, so a double click can restore them through the source. */
  const originalWidths = new Map<number, number>()
  let drag: { col: number; startX: number; startW: number } | null = null
  function startResize(e: PointerEvent, col: number): void {
    // a protected sheet without Format columns keeps its widths, as Excel's does
    if (!protection.can('formatColumns')) return
    drag = { col, startX: e.clientX, startW: geo.widthOf(col) }
    if (!originalWidths.has(col)) originalWidths.set(col, s.bookWidths.value.has(col) ? colPx(s.bookWidths.value.get(col) ?? s.defaultColumnWidth.value, s.columnDigitWidth.value) : geo.baseWidthOf(col))
    holdPointer(e)
  }
  function onResizeMove(e: PointerEvent): void {
    if (!drag) return
    // The pointer moves in zoomed pixels; the drawn width is the workbook's pixels.
    const px = Math.min(MAX_COL_PX, Math.max(MIN_COL_PX, drag.startW + (e.clientX - drag.startX) / s.zoom.value))
    // In place: a drag sets one width many times a second; under Show Formulas the stored width is the drawn one halved.
    s.userWidths.value[drag.col] = Math.round(px / geo.widthScale())
    triggerRef(s.userWidths)
  }
  function endResize(): void {
    if (!drag) return
    const { col } = drag
    drag = null
    const px = s.userWidths.value[col]
    if (px !== undefined) void saveWidth(col, px)
    w.ensure()
  }
  /** A double click on a column edge fits the column, as Excel does, together with every column of the selection when it is in it (entire columns or cells); without `layout` (or with `edgeRestoresWidth`) it restores the workbook's width. */
  const fitsOnEdge = computed(() => !props.edgeRestoresWidth && cmd.can('layout'))
  function onEdgeDouble(col: number): void {
    if (!protection.can('formatColumns')) return
    if (!fitsOnEdge.value) return resetWidth(col)
    const r = sel.fullRect.value
    const { first, last } = sel.linesOf(r ? { first: r.left, last: r.right } : null, col)
    void cmd.layout({ sheet: s.sheetName.value, columns: linesKey(first, last, 'columns'), fit: true })
  }
  /** The widths set with the mouse, except a column's. */
  function widthsWithout(col: number): Record<number, number> {
    const next = { ...s.userWidths.value }
    delete next[col]
    return next
  }
  /** Restores the workbook's width. */
  function resetWidth(col: number): void {
    const next = widthsWithout(col)
    if (!hasLayout()) {
      s.userWidths.value = next
      s.memory.remember(`widths:${s.sheetName.value}`, Object.keys(next).length ? next : null)
      return
    }
    const px = originalWidths.get(col)
    if (px === undefined) return
    s.userWidths.value = { ...next, [col]: px }
    void saveWidth(col, px)
  }
  /** With `layout` the width goes to the source; without it the browser stores it. */
  async function saveWidth(col: number, px: number): Promise<void> {
    const layout = s.sourceMethod('layout')
    if (!layout) {
      s.memory.remember(`widths:${s.sheetName.value}`, s.userWidths.value)
      return
    }
    const sheet = s.sheetName.value
    let ok = false
    let text = ''
    try {
      const got = await layout({ sheet, columns: linesKey(col, col, 'columns'), width: widthFromPx(px, s.columnDigitWidth.value) })
      ok = got.ok
      // cells whose display changes with the width (a date that no longer shows #####) come back as changes, as with an edit
      if (got.ok) w.applyChanges(got.changes)
      else text = got.message
    } catch (e) {
      text = errorText(e)
    }
    if (ok || sheet !== s.sheetName.value) return
    s.userWidths.value = widthsWithout(col)
    notify(text || s.messages.value.editFailed)
  }

  // ── row height with the mouse ──
  /** The grip on a row number's edge, where the source sets heights; not for touch, which would snap to it from the number (a long press opens the menu, which has Row Height). */
  const rowsResizable = computed(() => cmd.can('layout') && !v.touch.value && protection.can('formatRows'))
  /** The dragged row is drawn at the new height meanwhile; the release sets it for every selected entire row it is one of. */
  let rowDrag: { first: number; last: number; row: number; startY: number; startH: number; px: number } | null = null
  function startRowResize(e: PointerEvent, row: number): void {
    if (!rowsResizable.value || e.button !== 0) return
    const { first, last } = sel.linesOf(sel.wholeRows.value, row)
    const startH = s.heights.value.get(row) ?? s.defaultRowPx.value
    rowDrag = { first, last, row, startY: e.clientY, startH, px: startH }
    holdPointer(e)
  }
  function onRowResizeMove(e: PointerEvent): void {
    if (!rowDrag) return
    rowDrag.px = Math.min(MAX_ROW_PX, Math.max(MIN_ROW_PX, Math.round(rowDrag.startH + (e.clientY - rowDrag.startY) / s.zoom.value)))
    geo.setHeights([[rowDrag.row, rowDrag.px]])
  }
  /** A double click on a row number's edge fits the row, and every row of the selection when it is in it (entire rows or cells), as Excel's AutoFit does. */
  function onRowEdgeDouble(row: number): void {
    if (!rowsResizable.value) return
    const r = sel.fullRect.value
    const { first, last } = sel.linesOf(r ? { first: r.top, last: r.bottom } : null, row)
    void cmd.layout({ sheet: s.sheetName.value, rows: linesKey(first, last, 'rows'), fit: true })
  }
  async function endRowResize(): Promise<void> {
    const d = rowDrag
    rowDrag = null
    if (!d || d.px === d.startH) return
    const out = await cmd.layout({ sheet: s.sheetName.value, rows: linesKey(d.first, d.last, 'rows'), height: ptFromPx(d.px) })
    // A rejected height: the rows are read again as the source has them.
    if (!out?.ok) await reload()
    w.ensure()
  }

  // ── hyperlinks in cells ──
  /** A hyperlink clicked in a cell: a location in the workbook is handled by the component, anything else goes to the host if it listens, otherwise to the browser. */
  function onLink(e: MouseEvent, link: NonNullable<SheetWindow['links']>[string], row: number, col: number): void {
    if (links.openLink(link, row, col, true)) e.preventDefault()
  }

  // ── keys on the grid: search and Esc first (a popover, the Find bar, copy mode, the precedents), then formatting shortcuts, editing and navigation ──
  function onGridKey(e: KeyboardEvent): void {
    if (e.target !== s.scroller.value) return
    if (validation.onKey(e)) return
    if (!e.isComposing && (cmd.formatKey(e) || outline.key(e) || barKey(e) || goto.key(e) || fill.key(e) || formulaView.key(e))) return
    // Excel's Create Table (Ctrl+T, Ctrl+L), Spelling (F7), AutoSum, Paste Special, Calculate (F9, Shift+F9), Refresh All (Ctrl+Alt+F5) and Refresh (Alt+F5)
    if (!e.isComposing && (tables.key(e) || spell.key(e) || autoSum.key(e) || clip.specialKey(e) || calc.key(e) || pivots.key(e))) return
    // Excel's Data > Filter (Ctrl+Shift+L) and Alt+Down on an AutoFilter's header cell
    if (!e.isComposing && (autoFilter.key(e) || pivotFilter.key(e))) return
    if (isShortcut(e) && shortcutLetter(e) === 'f' && find.available.value) {
      e.preventDefault()
      find.openFind()
      return
    }
    // Ctrl+H on a Mac too, as in Excel for Mac: Cmd+H hides the browser.
    if (e.ctrlKey && !e.altKey && shortcutLetter(e) === 'h' && find.available.value) {
      e.preventDefault()
      find.openReplace()
      return
    }
    // Excel's Name Manager, Ctrl+F3 (on a Mac too), and Define Name, Ctrl+L in Excel for Mac (on Windows Ctrl+L is Create Table).
    if (createNames.key(e)) return
    if (e.ctrlKey && !e.altKey && !e.metaKey && !e.shiftKey && e.key === 'F3' && nameDialogs.openManager()) {
      e.preventDefault()
      return
    }
    if (onMac() && e.ctrlKey && !e.altKey && !e.metaKey && !e.shiftKey && shortcutLetter(e) === 'l' && nameDialogs.define()) {
      e.preventDefault()
      return
    }
    // Ctrl+1 on a Mac too: the browser reserves Cmd+1 for its first tab.
    if (e.ctrlKey && !e.altKey && !e.shiftKey && (e.key === '1' || e.code === 'Digit1') && cmd.openFormat()) {
      e.preventDefault()
      return
    }
    // Excel's Ctrl+K (Cmd+K on a Mac): Insert Link, or Edit Hyperlink on a cell with a link.
    if (isShortcut(e) && !e.shiftKey && shortcutLetter(e) === 'k' && links.open()) {
      e.preventDefault()
      return
    }
    if (e.key === 'Escape' && (filter.open.value !== null || find.isOpen.value)) {
      e.preventDefault()
      if (filter.open.value !== null) filter.close()
      else find.closeFind()
      return
    }
    // Esc puts Format Painter's brush down, then ends Excel's copy mode: the moving border disappears.
    if (painter.key(e)) return
    if (e.key === 'Escape' && clip.mark.value) {
      e.preventDefault()
      clip.clear()
      return
    }
    if (e.key === 'Escape' && explain.open.value) {
      e.preventDefault()
      explain.close()
      return
    }
    // Excel's Ctrl+Page Down and Ctrl+Page Up: the next or the previous visible sheet, stopping at the ends.
    if (e.ctrlKey && !e.altKey && !e.metaKey && !e.shiftKey && (e.key === 'PageDown' || e.key === 'PageUp')) {
      e.preventDefault()
      const next = tabs.value[tabs.value.findIndex((t) => t.i === s.active.value) + (e.key === 'PageDown' ? 1 : -1)]
      if (next) void pickSheet(next.i)
      return
    }
    // Excel's Reapply, Ctrl+Alt+L on a Mac too: Cmd+Option+L opens the browser's downloads.
    if (e.ctrlKey && e.altKey && !e.metaKey && !e.shiftKey && shortcutLetter(e) === 'l' && filter.active.value) {
      e.preventDefault()
      void filter.reapply()
      return
    }
    // Excel's Shift+F2: New Note, or Edit Note on a cell with one.
    if (e.key === 'F2' && e.shiftKey && !e.ctrlKey && !e.altKey && !e.metaKey && notes.open()) {
      e.preventDefault()
      return
    }
    // In list mode Enter opens the active cell's drill-down or row instead of moving.
    if (list.key(e)) return
    ed.onGridKey(e)
  }

  // ── the viewport ──
  function onScroll(): void {
    const el = s.scroller.value
    if (!el) return
    s.scrollTop.value = el.scrollTop / s.zoom.value
    s.scrollLeft.value = el.scrollLeft / s.zoom.value
    w.ensure()
  }
  // The scroller comes and goes with the fallback: whichever is mounted is measured and observed.
  const observer = typeof ResizeObserver !== 'undefined' ? new ResizeObserver(() => sel.measure()) : null
  watch(s.scroller, (el, old) => {
    if (old) observer?.unobserve(old)
    if (!el) return
    observer?.observe(el)
    sel.measure()
  })
  // What is drawn decides what is loaded: scrolling, resizing, freezing and new data all end up here.
  watch(
    () => [v.firstRow.value, v.lastRow.value, v.firstCol.value, v.lastCol.value, v.frozenRows.value, v.frozenCols.value, s.dataRows.value, s.dataCols.value],
    () => w.ensure(),
  )
  watch(panes.needs, () => w.ensure())
  onMounted(() => {
    sel.measure()
    subscribe()
    // The first window is requested after the viewport is measured, or it would be requested again at the real size.
    void init()
  })

  // ── the source's events ──
  let unsubscribe: (() => void) | null = null
  function subscribe(): void {
    unsubscribe?.()
    unsubscribe =
      s.source().subscribe?.((event) => {
        if (event.kind === 'changed') w.applyChanges(event.changes)
        else if (event.kind === 'repaint') {
          repaints++
          w.repaint(event.ranges)
        }
        else if (event.kind === 'calculation') return calc.told(event.calculation)
        else if (event.kind === 'sheets') return void relist()
        else {
          if (event.message) notify(event.message)
          void reload()
        }
        // A list of cells or the rules themselves may have changed, and the precedents' values too: requested once a burst of events ends.
        if (event.kind !== 'repaint') {
          validation.refresh(VALIDATION_DELAY_MS)
          explain.refresh()
        }
      }) ?? null
  }
  watch(
    () => props.source,
    () => {
      // A new workbook: the previous one's pending calls, marks and open alert end with it.
      s.endWorkbook()
      ed.forget()
      alerts.answer('cancel')
      goto.places.value = []
      links.draft.value = null
      notes.draft.value = null
      rules.state.value = null
      cf.closeAll()
      protection.draft.value = null
      createNames.draft.value = null
      special.open.value = false
      pivotDialogs.state.value = null
      pivotFilter.menu.value = null
      pivotFilter.dialog.value = null
      subscribe()
      void init()
    },
  )

  // The sheet and selection are reported: formula, value and formatting come from the loaded window; the Format Cells dialog reads them too.
  const viewState = computed<SheetViewState | null>(() => {
    if (!s.sheet.value || !sel.selectionRef.value) return null
    const look = activeLook.value
    const a = s.selected.value
    const cellValue = a ? w.valueOfRow(a.row, a.col) : undefined
    const columnWidth = a ? s.bookWidths.value.get(a.col) : undefined
    return {
      sheet: s.sheet.value.name,
      ref: sel.selectionRef.value,
      ...(editor.value ? { editing: true as const } : {}),
      ...((props.locale ?? props.source.locale) ? { locale: s.locale.value } : {}),
      ...(f.selectedFormula.value ? { formula: f.selectedFormula.value } : {}),
      ...(f.selectedValue.value ? { value: f.selectedValue.value } : {}),
      ...(look?.style ? { style: look.style } : {}),
      ...(look?.numberFormat !== undefined ? { numberFormat: look.numberFormat } : {}),
      ...(cellValue !== undefined && cellValue !== null ? { cellValue } : {}),
      ...(typeof columnWidth === 'number' ? { columnWidth } : {}),
      ...(merge.area.value ? { merged: rangeAddress(merge.area.value) } : {}),
      ...(merge.available.value ? { canMerge: true as const } : {}),
      ...(autoSum.available.value ? { canAutoSum: true as const } : {}),
      ...(painter.available.value ? { canFormatPainter: true as const } : {}),
      ...(painter.mode.value ? { painting: painter.mode.value } : {}),
      ...(filter.active.value ? { filtered: true as const } : {}),
      ...(s.sheet.value.autoFilter ? { autoFilter: s.sheet.value.autoFilter.range } : {}),
      ...(autoFilter.available.value ? { canAutoFilter: true as const } : {}),
      ...(s.formulaView.value ? { showFormulas: true as const } : {}),
      ...(zoom.percent.value !== 100 ? { zoom: zoom.percent.value } : {}),
      ...(s.sheet.value.gridlines === false ? { gridlines: false as const } : {}),
      ...(s.sheet.value.headings === false ? { headings: false as const } : {}),
      ...(notes.all.value ? { allNotes: true as const } : {}),
      ...(split.split.value ? { split: true as const } : {}),
      ...(s.defaultFont.value ? { font: s.defaultFont.value } : {}),
      ...(calc.state.value ? { calculation: calc.state.value.mode } : {}),
      ...(calc.pending.value ? { calculationPending: true as const } : {}),
      ...(calc.canRefresh.value ? { canRefreshAll: true as const } : {}),
      ...(pivots.active.value ? { pivot: pivots.active.value.name } : {}),
      ...(pivots.canRefresh.value ? { canRefreshPivot: true as const } : {}),
      ...(pivots.fieldListShown.value ? { fieldList: true as const } : {}),
      ...(pivotCreate.available.value ? { canInsertPivot: true as const } : {}),
      ...(slicers.canInsert.value ? { canInsertSlicer: true as const } : {}),
      ...(slicers.selected.value ? { object: slicers.selected.value } : {}),
      ...(pivotDialogs.can.value ? { canEditPivot: true as const } : {}),
      ...(protection.protection.value ? { protection: protection.protection.value } : {}),
      ...(s.areas.value ? { areas: s.areas.value.map(rangeAddress) } : {}),
    }
  })
  watch(viewState, (state) => emit('state', state), { immediate: true })
  onBeforeUnmount(() => {
    s.endWorkbook()
    observer?.disconnect()
    unsubscribe?.()
    if (messageTimer) clearTimeout(messageTimer)
    w.reset()
    emit('state', null)
  })

  return {
    ...s,
    geo,
    v,
    panes,
    paneViews,
    split,
    w,
    sel,
    f,
    nav,
    ed,
    point,
    totals,
    filter,
    autoFilter,
    find,
    explain,
    trace,
    tables,
    pivots,
    pivotCreate,
    pivotDialogs,
    pivotFilter,
    spell,
    views,
    list,
    cmd,
    extras,
    links,
    notes,
    api,
    clip,
    fill,
    formulaView,
    viewState,
    validation,
    rules,
    alerts,
    outline,
    protection,
    menu,
    slicers,
    goto,
    special,
    symbolOpen,
    closeSymbol,
    painter,
    insertFunctionOpen,
    canInsertFunction,
    openInsertFunction,
    closeInsertFunction,
    names,
    nameDialogs,
    createNames,
    statistics,
    zoomer: zoom,
    watches,
    cf,
    calc,
    editor,
    message,
    notify,
    dismiss,
    cellInput,
    barInput,
    barOpen,
    toggleBar,
    tabs,
    showTabs,
    pickSheet,
    reload,
    retry,
    startResize,
    onResizeMove,
    endResize,
    rowsResizable,
    startRowResize,
    onRowResizeMove,
    endRowResize,
    onRowEdgeDouble,
    fitsOnEdge,
    onEdgeDouble,
    onLink,
    onScroll,
    onGridKey,
  }
}

export type SheetContext = ReturnType<typeof useSheet>
