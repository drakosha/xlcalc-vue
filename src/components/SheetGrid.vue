<script setup lang="ts">
// The grid: a real <table> with sticky column letters and row numbers, Excel's outline bars next to them, frozen panes,
// spacers for what is off screen, the marks over the cells (the copy border, the fill handle, the tracer arrows) and the in-cell editor.
// A split window draws one for each pane, scrolled apart; the active pane has the editor and the boxes over the active cell.
import { computed, onMounted, provide, useId } from 'vue'
import { colLetters } from 'xlcalc/a1'
import AutoFilterButtons from './AutoFilterButtons.vue'
import PivotButtons from './PivotButtons.vue'
import CellEditor from './CellEditor.vue'
import { cellOfData } from '../core/selection'
import type { PaneId } from '../core/panes'
import { sheetContextKey, useSheetContext } from './context'
import { refInto } from './dom'
import NoteBox from './NoteBox.vue'
import ShownNotes from './ShownNotes.vue'
import SheetObjects from './SheetObjects.vue'
import { IconFilter, IconSpinner } from './icons'
import OutlineCell from './OutlineCell.vue'
import OutlineLevels from './OutlineLevels.vue'
import SheetMarks from './SheetMarks.vue'
import SheetRow from './SheetRow.vue'
import TraceArrows from './TraceArrows.vue'
import ValidationDropdown from './ValidationDropdown.vue'
import ValidationPrompt from './ValidationPrompt.vue'

const props = defineProps<{
  /** A pane of a split window (Excel's View > Split), drawing what its own scroll shows; none for the single window. */
  pane?: PaneId
}>()
const root = useSheetContext()
const pane = props.pane
/** A pane's parts draw its rows and columns through its own viewport and cell views. */
const ctx = pane === undefined ? root : { ...root, v: root.panes.viewports[pane]!, views: root.paneViews[pane]! }
if (pane !== undefined) provide(sheetContextKey, ctx)
const { v, geo, sel, views, ed, list } = ctx
/** The window's only pane, or a split window's active one: it takes the keys and has the editor and the boxes over the active cell. */
const active = computed(() => pane === undefined || root.panes.active.value === pane)
const m = ctx.messages

/** Drawn columns: the frozen ones, a spacer for those scrolled away, the body's, a spacer for the rest (c = 0). */
const cols = computed(() => {
  const out: { key: string; c: number; w: number }[] = []
  for (const c of v.frozenColList.value) out.push({ key: `f${c}`, c, w: geo.widthOf(c) })
  if (v.leftPad.value) out.push({ key: 'lp', c: 0, w: v.leftPad.value })
  for (const c of v.shownCols.value) out.push({ key: `b${c}`, c, w: geo.widthOf(c) })
  if (v.rightPad.value) out.push({ key: 'rp', c: 0, w: v.rightPad.value })
  return out
})
/** The same columns for the rows, without widths: the same list while the columns are the same, so dragging a width does not redraw every row. */
const rowCols = computed((prev?: { key: string; c: number }[]) => {
  const next = cols.value.map(({ key, c }) => ({ key, c }))
  return prev && prev.length === next.length && prev.every((x, i) => x.key === next[i]!.key) ? prev : next
})
/** Drawn rows: the frozen ones (sticky), a spacer, the body's, a spacer; `d` is the display row, `r` the sheet row. */
const rows = computed(() => {
  const out: { key: string; d: number; r: number; frozen: boolean; pad: number }[] = []
  for (const d of v.frozenRowList.value) out.push({ key: `f${d}`, d, r: ctx.rowOf(d), frozen: true, pad: 0 })
  if (v.topPad.value) out.push({ key: 'tp', d: 0, r: 0, frozen: false, pad: v.topPad.value })
  for (const d of v.shownRows.value) out.push({ key: `b${d}`, d, r: ctx.rowOf(d), frozen: false, pad: 0 })
  if (v.bottomPad.value) out.push({ key: 'bp', d: 0, r: 0, frozen: false, pad: v.bottomPad.value })
  return out
})
const span = computed(() => (v.barW.value ? 1 : 0) + (v.showNums.value ? 1 : 0) + cols.value.length)
/** The outline bars' sizes for the sticky headers and numbers (left of the row numbers, above the column letters), and the workbook's default font, which cells without a font of their own inherit. */
const tableStyle = computed(() => ({ width: v.tableWidth.value + 'px', '--xs-outline-w': v.barW.value + 'px', '--xs-outline-h': v.barH.value + 'px', ...ctx.defaultFontStyle.value }))
const empty = computed(() => ctx.rowCount.value === 0 || ctx.colCount.value === 0)
const freezeCols = computed(() => ctx.sheet.value?.freeze?.cols ?? 0)
const headLabel = (c: number) => ctx.sheet.value?.columns?.[c - 1]?.title ?? colLetters(c)
const colOn = (c: number) => !!sel.selRect.value && c >= sel.selRect.value.left && c <= sel.selRect.value.right

/** The pane's active cell id; the grid names it as its active descendant while the cell is drawn, so a screen reader follows the active cell as focus stays on the grid. */
const activeId = `${useId()}-active`
const activeDrawn = computed(() => {
  const a = ctx.selected.value
  if (!a) return false
  const d = ctx.indexOf(a.row)
  return rows.value.some((x) => !x.pad && x.d === d) && cols.value.some((k) => k.c === a.col)
})
/** Rows and columns for a screen reader: the header row and the row numbers count as the first. */
const gridAria = computed(() => ({
  role: 'grid',
  'aria-label': ctx.sheetName.value,
  'aria-rowcount': ctx.rowCount.value + 1,
  'aria-colcount': ctx.colCount.value + 1,
  'aria-multiselectable': true,
  ...(ctx.editable.value ? {} : { 'aria-readonly': true }),
  ...(activeDrawn.value ? { 'aria-activedescendant': activeId } : {}),
}))

/** The active cell (an entire merged range) in the scroller's content coordinates, for its rule's dropdown and input message. */
const activeBox = computed(() => {
  const a = ctx.selected.value
  if (!a) return null
  const d = ctx.indexOf(a.row)
  if (d === undefined) return null
  const sp = views.spanOf(a.row, a.col)
  const { top, left, width, height } = v.boxOf(d, a.col, d + (sp?.rs ?? 1) - 1, a.col + (sp?.cs ?? 1) - 1)
  return { top, left, width, height }
})
const vd = ctx.validation

// ── presses, clicks and double clicks on cells, handled on the scroller for every cell ──
/** A click on a cell: list mode opens what a cell leads to, and a double tap on a phone opens the editor. */
function onClick(e: MouseEvent): void {
  const was = [ctx.selected.value, ctx.extent.value]
  clicked(e)
  follow(was)
}
function clicked(e: MouseEvent): void {
  const at = cellUnder(e)
  // The release of a long press that opened the cell menu keeps the selection, and so does a press that inserted a reference.
  if (!at || ctx.menu.press.after() || ctx.point.took()) return
  // List mode: a plain click on a drill-down cell, or on a first-column cell, opens what it leads to.
  if (!ctx.editor.value && !e.shiftKey && !e.ctrlKey && !e.metaKey && list.click(at.row, at.col)) return
  // A double tap on a phone opens the editor within the tap, so the keyboard appears.
  if (sel.onCellTap(e, at.row, at.col)) ed.startEdit({ mode: 'edit' })
}
function onDouble(e: MouseEvent): void {
  const at = cellUnder(e)
  if (!at || ctx.point.took() || (e.target as HTMLElement).closest('a,button')) return
  sel.pickCell(at.row, at.col)
  ed.startEdit({ mode: 'edit' })
}
/** Funnels on the column letters: when the source can filter, the sheet has no AutoFilter and there is more than a header to filter; touch input gets one in the formula bar instead. */
const funnels = computed(() => ctx.filter.letters.value && ctx.dataRows.value > 1 && !v.touch.value)
const filtered = (c: number) => ctx.filter.letters.value && (!!ctx.filter.cols.value[c] || ctx.filter.sort.value?.col === c)
function openFunnel(e: MouseEvent, c: number): void {
  const th = (e.currentTarget as HTMLElement).closest('th')
  void ctx.filter.openFunnel(c, th?.getBoundingClientRect())
}
// ── the context menus on row numbers, column letters and cells: a right click, or a long press on a touch screen ──
/** The row number or column letter an event is on (not its edge or funnel). */
function headerOf(e: Event): { kind: 'rows' | 'columns'; line: number } | null {
  const el = e.target as HTMLElement
  const th = el.closest?.<HTMLElement>('th[data-row], th[data-col]')
  if (!th || el.closest('.xs-grip, .xs-funnel')) return null
  return th.dataset.row ? { kind: 'rows', line: Number(th.dataset.row) } : { kind: 'columns', line: Number(th.dataset.col) }
}
/** The cell an event is on, including a link in it. */
function cellUnder(e: Event): { row: number; col: number } | null {
  const td = (e.target as HTMLElement).closest?.<HTMLElement>('td[data-cell]')
  return td ? cellOfData(td.dataset.cell) : null
}
/** The same, but not a web link in it (the browser's menu has its own items for a link), unless the cell menu has Excel's hyperlink items. */
const cellOf = (e: Event) => ((e.target as HTMLElement).closest?.('a[href]') && !ctx.links.available.value ? null : cellUnder(e))
function onContext(e: MouseEvent): void {
  const h = headerOf(e)
  const cell = h ? null : cellOf(e)
  if (!(h && ctx.menu.linesAvailable.value) && !cell) return
  if (!ctx.menu.press.context(e)) return
  if (h) ctx.menu.openLines(h.kind, h.line, e.clientX, e.clientY)
  else ctx.menu.openCells(cell!.row, cell!.col, e.clientX, e.clientY)
}
/**
 * A press in a pane that is not active makes it active first, as Excel's click does, but not one on its scrollbars (on the
 * scroller itself); with an edit open, only a press that moves the selection does (`follow`).
 */
function onPress(e: PointerEvent): void {
  // a press off the slicers and timelines leaves the one selected, as a click on a cell does in Excel
  if (!(e.target as Element).closest?.('[data-xs-object]')) ctx.slicers.select(null)
  if (pane !== undefined && !active.value && !ctx.editor.value && e.target !== e.currentTarget) root.panes.activate(pane)
}
/** After a press that `onPress` left (an edit was open): the pane becomes active once the press moved the selection to it; a reference pointed at keeps the edit's pane. */
function follow(was: unknown[]): void {
  if (pane === undefined || active.value || (was[0] === ctx.selected.value && was[1] === ctx.extent.value)) return
  root.panes.activate(pane)
  ctx.focusGrid()
}
function onDown(e: PointerEvent): void {
  const was = [ctx.selected.value, ctx.extent.value]
  pressed(e)
  follow(was)
}
function pressed(e: PointerEvent): void {
  ctx.painter.down()
  const h = headerOf(e)
  const under = h ? null : cellUnder(e)
  // A press on a cell: Excel's Point mode while a formula accepts a reference there, otherwise the selection.
  if (under && !ctx.point.down(e, { kind: 'cells', row: under.row, col: under.col })) sel.onCellDown(e, under.row, under.col)
  const cell = under && cellOf(e)
  // A column letter or a row number may insert a reference to its column or row.
  if (!cell && ctx.point.down(e, h && { kind: h.kind, row: h.kind === 'rows' ? h.line : 1, col: h.kind === 'columns' ? h.line : 1 })) return
  // A column letter or a row number selects its line at once, and a drag over more of them selects those too, as Excel's do; a list's sortable title sorts on its click instead.
  if (h && !(h.kind === 'columns' && list.sortable(h.line))) sel.onLineDown(e, h.kind, h.line)
  if (h && ctx.menu.linesAvailable.value) return ctx.menu.press.start(e, (x, y) => ctx.menu.openLines(h.kind, h.line, x, y))
  if (cell) ctx.menu.press.start(e, (x, y) => ctx.menu.openCells(cell.row, cell.col, x, y))
}
function onMove(e: PointerEvent): void {
  sel.onGridMove(e)
  ctx.point.move(e)
  ctx.menu.press.move(e)
  peekNote(e)
}
/** A cell's note while the mouse rests on it, not while a button is held (a selection being dragged) or for touch. */
function peekNote(e: PointerEvent): void {
  const at = e.pointerType === 'mouse' && !e.buttons ? (e.target as Element).closest<HTMLElement>('[data-cell]')?.dataset.cell?.split(':').map(Number) : undefined
  if (at && at.length === 2) ctx.notes.hover(at[0]!, at[1]!)
  else ctx.notes.hover(null)
}
function onUp(): void {
  sel.onGridUp()
  ctx.painter.up()
  ctx.point.up()
  ctx.menu.press.cancel()
}
/** A click on a column letter or a row number selects its column or row, and a sortable title in list mode sorts; the release of a long press that opened the menu does not, nor does a press that inserted a reference. */
function pickLine(kind: 'rows' | 'columns', line: number, extend: boolean): void {
  if (ctx.menu.press.after() || ctx.point.took()) return
  if (kind === 'columns' && !extend && list.sortable(line)) return list.toggleSort(line)
  if (kind === 'rows') sel.pickRow(line, extend)
  else sel.pickColumn(line, extend)
}
const setScroller = pane === undefined ? refInto(ctx.scroller) : (el: unknown) => root.panes.setEl(pane, (el as HTMLElement | null) ?? null)
const onScroll = pane === undefined ? ctx.onScroll : () => root.panes.onScroll(pane)
// The single window drawn again after a split was removed keeps the scroll the split left.
onMounted(() => {
  if (pane === undefined && (ctx.scrollTop.value || ctx.scrollLeft.value)) ctx.scrollGridTo(ctx.scrollTop.value, ctx.scrollLeft.value)
})
/** The zoom, and zoomed out the gridline's width that draws as one screen pixel (`--xs-line`). */
const zoomStyle = computed(() => (ctx.zoom.value !== 1 ? { zoom: String(ctx.zoom.value), ...(ctx.zoom.value < 1 ? { '--xs-line': `${v.line.value}px` } : {}) } : undefined))
</script>

<template>
  <div
    :ref="setScroller"
    :class="['xs-scroller', { 'xs-painting': ctx.painter.mode.value, 'xs-pane-scroller': pane !== undefined, 'xs-pane-active': pane !== undefined && active }]"
    :tabindex="active ? 0 : -1"
    v-bind="ctx.sheet.value && !empty ? gridAria : {}"
    :data-xs-pane="pane"
    @scroll.passive="onScroll"
    @pointerdown.capture="onPress"
    @keydown="ctx.onGridKey"
    @copy="ctx.clip.onCopy"
    @cut="ctx.clip.onCut"
    @paste="ctx.clip.onPaste"
    @contextmenu="onContext"
    @pointerdown="onDown"
    @click="onClick"
    @dblclick="onDouble"
    @mousedown="ctx.point.onMouseDown"
    @pointermove="onMove"
    @pointerleave="ctx.notes.hover(null)"
    @pointerup="onUp"
    @pointercancel="onUp"
    @wheel="ctx.zoomer.onWheel"
    @touchstart="ctx.zoomer.onTouchStart"
    @touchmove="ctx.zoomer.onTouchMove"
    @touchend="ctx.zoomer.onTouchEnd"
    @touchcancel="ctx.zoomer.onTouchEnd"
    @gesturestart="ctx.zoomer.onGesture"
    @gesturechange="ctx.zoomer.onGesture"
    @gestureend="ctx.zoomer.onGesture"
  >
    <p v-if="empty && ctx.sheet.value && active" class="xs-empty">{{ m.empty }}</p>
    <!-- Excel's zoom: the content is drawn under CSS zoom in its unzoomed pixels; the page's pixels (pointers, rectangles) are zoomed ones. -->
    <div class="xs-zoom" :style="zoomStyle">
      <table v-if="ctx.sheet.value && !empty" role="presentation" :class="['xs-table', ctx.sheet.value.gridlines === false ? 'xs-nogrid' : '']" :style="tableStyle">
        <colgroup>
          <col v-if="v.barW.value" :style="{ width: v.barW.value + 'px' }" />
          <col v-if="v.showNums.value" :style="{ width: v.numW.value + 'px' }" />
          <col v-for="k in cols" :key="k.key" :style="{ width: k.w + 'px' }" />
        </colgroup>
        <thead role="rowgroup">
          <tr v-if="v.barH.value" role="row" class="xs-ol-head" :style="{ height: v.barH.value + 'px' }">
            <th v-if="v.barW.value && (v.showNums.value || !v.showHeads.value)" class="xs-ol-corner" aria-hidden="true"></th>
            <OutlineLevels v-if="v.showHeads.value && (v.barW.value || v.showNums.value)" axis="columns" :class="v.showNums.value ? 'xs-ol-over-nums' : ''" />
            <template v-for="k in cols" :key="k.key">
              <th v-if="k.c === 0" class="xs-ol xs-ol-columns" aria-hidden="true"></th>
              <OutlineCell
                v-else
                axis="columns"
                :line="k.c"
                :class="k.c <= v.frozenCols.value ? 'xs-ol-fz' : ''"
                :style="k.c <= v.frozenCols.value ? { left: v.stickyLeft(k.c) } : undefined"
              />
            </template>
          </tr>
          <tr v-if="v.headRow.value" role="row" aria-rowindex="1">
            <OutlineLevels v-if="v.barW.value" axis="rows" />
            <th v-if="v.showNums.value" role="columnheader" aria-colindex="1" class="xs-corner" :title="m.selectAll" @click="sel.selectAll()"></th>
            <template v-for="k in cols" :key="k.key">
              <th v-if="k.c === 0" class="xs-head" aria-hidden="true"></th>
              <th
                v-else
                role="columnheader"
                :aria-colindex="k.c + 1"
                :class="[
                  'xs-head',
                  k.c <= v.frozenCols.value ? 'xs-fz-col' : '',
                  colOn(k.c) ? 'xs-on' : '',
                  k.c === freezeCols ? 'xs-fz-edge-r' : '',
                  filtered(k.c) ? 'xs-filtered' : '',
                  list.sortable(k.c) ? 'xs-sortable' : '',
                ]"
                :style="k.c <= v.frozenCols.value ? { left: v.stickyLeft(k.c) } : undefined"
                :title="list.sortable(k.c) ? m.sortColumn : m.selectColumn"
                :aria-sort="list.sortOf(k.c) === 'asc' ? 'ascending' : list.sortOf(k.c) === 'desc' ? 'descending' : undefined"
                :data-col="k.c"
                @click="pickLine('columns', k.c, $event.shiftKey)"
              >
                <span class="xs-head-label" :style="list.alignOf(k.c) ? { textAlign: list.alignOf(k.c) } : undefined"
                  >{{ headLabel(k.c) }}<span v-if="ctx.filter.letters.value && ctx.filter.sort.value?.col === k.c" class="xs-sortmark">{{ ctx.filter.sort.value.dir === 'asc' ? '↑' : '↓' }}</span
                  ><span v-else-if="list.sortOf(k.c)" class="xs-sortmark xs-list-sort">{{ list.sortOf(k.c) === 'asc' ? '↑' : '↓' }}</span
                  ><span v-else-if="list.sortable(k.c)" class="xs-sortmark xs-sorthint" aria-hidden="true">↕</span></span
                >
                <button
                  v-if="funnels"
                  type="button"
                  :class="['xs-funnel', ctx.filter.cols.value[k.c] ? 'xs-on' : '', ctx.filter.open.value === k.c ? 'xs-open' : '']"
                  :title="ctx.filter.cols.value[k.c] ? m.filterOn : m.filter"
                  @click.stop="openFunnel($event, k.c)"
                >
                  <IconFilter />
                </button>
                <span
                  aria-hidden="true"
                  class="xs-grip"
                  :title="ctx.fitsOnEdge.value ? m.resizeFit : m.resize"
                  @pointerdown="ctx.startResize($event, k.c)"
                  @pointermove="ctx.onResizeMove"
                  @pointerup="ctx.endResize"
                  @pointercancel="ctx.endResize"
                  @click.stop
                  @dblclick.stop="ctx.onEdgeDouble(k.c)"
                ></span>
              </th>
            </template>
          </tr>
        </thead>
        <tbody role="rowgroup">
          <template v-for="row in rows" :key="row.key">
            <tr v-if="row.pad" class="xs-spacer" aria-hidden="true" :style="{ height: row.pad + 'px' }">
              <td :colspan="span"></td>
            </tr>
            <SheetRow v-else :d="row.d" :r="row.r" :frozen="row.frozen" :cols="rowCols" :active-id="activeId" @pick="(r, extend) => pickLine('rows', r, extend)" />
          </template>
        </tbody>
        <tfoot v-if="list.totals.value" role="rowgroup">
          <tr role="row">
            <th v-if="v.barW.value" class="xs-total xs-total-bar" aria-hidden="true"></th>
            <th v-if="v.showNums.value" class="xs-total xs-total-num" aria-hidden="true"></th>
            <template v-for="k in cols" :key="k.key">
              <td v-if="k.c === 0" class="xs-total" aria-hidden="true"></td>
              <td
                v-else
                role="gridcell"
                :aria-colindex="k.c + 1"
                :class="['xs-total', k.c <= v.frozenCols.value ? 'xs-fz-col' : '', k.c === freezeCols ? 'xs-fz-edge-r' : '']"
                :style="{ ...(k.c <= v.frozenCols.value ? { left: v.stickyLeft(k.c) } : {}), ...(list.alignOf(k.c) ? { textAlign: list.alignOf(k.c) } : {}) }"
                :data-col="k.c"
                :title="list.totals.value[k.c - 1] ?? ''"
              >
                {{ list.totals.value[k.c - 1] ?? '' }}
              </td>
            </template>
          </tr>
        </tfoot>
      </table>
      <SheetMarks v-if="ctx.sheet.value && !empty" />
      <AutoFilterButtons v-if="ctx.sheet.value && !empty" />
      <PivotButtons v-if="ctx.sheet.value && !empty && ctx.pivotDialogs.views.value.length" />
      <TraceArrows v-if="ctx.sheet.value && !empty" />
      <SheetObjects v-if="ctx.sheet.value && !empty && (ctx.slicers.slicers.value.length || ctx.slicers.timelines.value.length)" />
      <ShownNotes v-if="ctx.notes.shown.value.length" />
      <NoteBox v-if="ctx.notes.draft.value && active" />
      <NoteBox v-else-if="ctx.notes.peek.value && !ctx.notes.draft.value" peek />
      <template v-if="activeBox && active && !ctx.editor.value && !ctx.notes.draft.value">
        <ValidationPrompt v-if="vd.prompt.value" :rect="activeBox" :prompt="vd.prompt.value" :view="v.viewBox.value" />
        <ValidationDropdown
          v-if="vd.list.value && ctx.editable.value"
          :rect="activeBox"
          :items="vd.list.value"
          :open="vd.open.value"
          :active="vd.index.value"
          :view="v.viewBox.value"
          :touch="v.touch.value"
          :messages="m"
          @toggle="vd.toggle()"
          @pick="(i) => vd.choose(i)"
          @hover="(i) => (vd.index.value = i)"
          @close="vd.close()"
        />
      </template>
    </div>
    <CellEditor v-if="ctx.editable.value && active" />
    <div v-if="ctx.loading.value && active" class="xs-loading">
      <IconSpinner class="xs-spin" />
      {{ m.loading }}
    </div>
  </div>
</template>
