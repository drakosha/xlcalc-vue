# API reference

Everything the package exports, with signatures. How the sheet uses each part, key by key, is described in the other files of `docs/`; this page covers what to pass and what is returned. The types are declared in `src/contract/`, behind `src/contract.ts`: `source.ts` (the source contract), `view.ts` (the sheet's props, state, events and methods), `memory.ts` (`memorySource`) and `messages.ts` (the interface texts' keys); those of `@xlcalc/vue/local` are in `src/local/types.ts`, those of `@xlcalc/vue/remote` and `@xlcalc/vue/server` in `src/remote/types.ts`.

## Entry points

| Import | Exports | Runtime dependencies |
| --- | --- | --- |
| `@xlcalc/vue` | `SheetView`, `SheetToolbar`, `FormatDialog`, `PivotFieldsPane`, `memorySource`, `enMessages`, `ruMessages`, `TOOLBAR_GROUPS` and the types below | `vue` |
| `@xlcalc/vue/local` | `localSource`, `openXlsx`, `openXlsb`, `openXls`, `saveXlsx`, `groupIssues`, `openCsv`, `saveCsv` and the print, drawing and chart readers below | `vue`, `xlcalc` 0.92.0 or later (optional peer) |
| `@xlcalc/vue/remote` | `remoteSource` | none |
| `@xlcalc/vue/server` | `serveSource` | none (a server with standard `Request` and `Response`) |
| `@xlcalc/vue/style.css` | Styles of the sheet, the toolbar, the PivotTable Fields pane and the dialog | |

The main entry point bundles xlcalc's engine-free subpaths `xlcalc/a1` and `xlcalc/text` (addresses, references in formula text, the range of a paste), and a workbook in ru-RU loads the ru-RU formula text as a separate chunk. With a source without `editText`, `xlcalc/entry` (parsing of typed entries, without the engine) is loaded as another chunk, bundled in full separately from the main entry point, when the first cell needs its text; `memorySource` loads it for Find and Replace.

Cell and style types come from `xlcalc/contract` (`CellValue`, `CellStyle`, `StylePatch`, `NumberFormat`, `ConditionalAppearance`, `StructureOp`). A host whose source is on a server needs `xlcalc` only in `devDependencies`, for these types; the main entry point imports nothing from it at runtime.

## `SheetView`

The sheet: a virtualized grid with the formula bar, sheet tabs, context menus, Find, the Trace Precedents panel, the Watch Window, the zoom and the dialogs. It reads its data only through `source`.
The sheet: a virtualized grid with the formula bar, sheet tabs, context menus, Find, the Trace Precedents panel, tracer arrows and the dialogs (Create Table, Spelling and others). It reads its data only through `source`.

```vue
<script setup lang="ts">
import { shallowRef } from 'vue'
import { SheetView, memorySource, type SheetLinkEvent, type SheetViewState } from '@xlcalc/vue'
import '@xlcalc/vue/style.css'

const source = memorySource({
  sheets: [
    {
      name: 'Summary',
      cells: {
        A1: 'Total',
        B1: { value: 60, formula: 'SUM(Data!B1:B3)' },
        A2: { value: 'The data', link: { location: 'Data!A1' } }, // a location in the workbook: the sheet goes there itself
        A3: { value: 'The report', link: { href: 'https://example.com/report' } }, // a web link: the host opens it
      },
    },
    { name: 'Data', cells: { A1: 'North', B1: 10, A2: 'South', B2: 20, A3: 'West', B3: 30 } },
  ],
})

const focus = shallowRef<{ ref: string } | null>(null)
const state = shallowRef<SheetViewState | null>(null)
// Each new object is a new jump, even to the same location
const show = (ref: string) => (focus.value = { ref })
// The host page's address for a location, for the cell menu's "Link to the cell"
const cellUrl = (ref: string) => `${location.origin}${location.pathname}#${encodeURIComponent(ref)}`
const openLink = (link: SheetLinkEvent) => window.open(link.href, '_blank', 'noopener')
</script>

<template>
  <button @click="show('Data!B1:B3')">Show the data</button>
  <span>{{ state ? `${state.sheet}!${state.ref}` : '' }}</span>
  <SheetView :source="source" :focus="focus" :cell-url="cellUrl" style="height: 360px" @state="state = $event" @open-link="openLink">
    <template #fallback="{ failure, retry }">
      <p>{{ failure.text }} <button @click="retry">Try again</button></p>
    </template>
  </SheetView>
</template>
```

### Props (`SheetViewProps`)

| Prop | Type | Default | Meaning |
| --- | --- | --- | --- |
| `source` | `SheetSource` | required | The sheet's data source. A new source means a new workbook: what the previous source answers afterwards (its sheets, an edit's outcome, a correction) is ignored, even from a source that ignores the abort signal, and its open alert closes. |
| `messages` | `Partial<SheetMessages>` | English | Interface texts; a partial set overrides the English defaults. |
| `storageKey` | `string` | none | Key in the browser's storage for the frozen panes display choice, Show Formulas on each sheet, column widths, Insert Function's recently used functions and the Symbol dialog's recently used symbols; without it they last as long as the component. |
| `focus` | `{ ref: string } \| null` | `null` | A location to show: `Sheet!B12:D15`, `B7`, `Sheet`. Each new object is a new jump. |
| `cellUrl` | `(ref: string) => string` | none | The host page's address for a location; without it there is no "Link to the cell" button. |
| `readOnly` | `boolean` | `false` | Disables editing regardless of what the source supports. A source without `edit` is read-only anyway. |
| `formulaBar` | `boolean` | `true` | Shows the formula bar above the grid. |
| `compact` | `boolean` | `false` | Requests compact controls when the host has little room, including a landscape phone. Narrow touch sheets also use these controls automatically. Cell sizes are unchanged. |
| `locale` | `string` | the source's `locale` | The workbook's locale for texts the component produces itself (a cell's edit text without `editText`, selection totals), in place of the source's `locale`, which it is by default; en-US without either. See [Locales](#locales). |
| `hideLoneTab` | `boolean` | `false` | Hides the tabs of a workbook with a single sheet. |
| `edgeRestoresWidth` | `boolean` | `false` | Double-clicking a column edge restores the workbook's width instead of fitting the column. |
| `sort` | `ListSort \| null` | `null` | List mode: the order the host sorted the list in, shown as an arrow on that column's title. |
| `openRows` | `boolean` | `false` | List mode: the first column opens its row, and so does Enter on a cell that is not a drill-down. |
| `hostLinks` | `boolean` | `false` | The host opens links itself through `openLink`, as when it listens: for a host whose listener the sheet cannot see, such as a custom element's. |
| `zoom` | `Record<string, number>` | none | Excel's zoom by sheet name, in percent (10 to 400), as the host kept it from the `zoom` event; a sheet without one opens at the workbook's saved zoom (`SheetInfo.zoom`), otherwise 100%. A new object applies its changed entries, to the active sheet at once. See [view.md](view.md#zoom). |
| `watches` | `SheetWatch[]` | none | The Watch Window's list, as the host kept it from the `watches` event; a new array replaces the list. See [view.md](view.md#watch-window). |
| `noteAuthor` | `string` | none | The author's name for a new note, shown in bold on its first line, as Excel takes the user name from its Options; without it a new note has no author. |
| `pivotFields` | `boolean` | `true` | Draws Excel's PivotTable Fields pane to the right of the grid (below it in a sheet under 600 px) while `state.fieldList` is on; `false` for a host that places `PivotFieldsPane` itself. See [pivot-tables.md](pivot-tables.md#the-pivottable-fields-pane). |

### Events

| Event | Payload | When |
| --- | --- | --- |
| `state` | `SheetViewState \| null` | The selection, the active cell or its formatting changed; `null` while there is no sheet. A toolbar and `FormatDialog` take it as their `state`. |
| `openLink` | `SheetLinkEvent` | A cell's hyperlink that does not point into the workbook was clicked, and the host listens or sets `hostLinks`: the host opens it (its `href`, or a `target` of its own). Without either, a web link opens as an ordinary link. The sheet follows links into the workbook (`location`) itself. |
| `sort` | `ListSort` | List mode: a sortable column's title was clicked. The host sorts the list, sets `sort` and sends `reload`. |
| `cellDrill` | `{ sheet: string; cell: string }` | List mode: a drill-down cell (`SheetWindow.drill`) was clicked or Enter was pressed on it. |
| `rowOpen` | `{ sheet: string; row: number }` | List mode, with `openRows`: a row was opened from its first column or by Enter. |
| `zoom` | `SheetZoomEvent` | The user changed a sheet's zoom: Ctrl+wheel, a pinch (once it ends), the status bar, the Zoom dialog. `SheetZoomEvent` is `{ sheet: string; zoom: number }`, in percent. `setZoom` and the `zoom` prop are not reported. |
| `watches` | `SheetWatch[]` | The user added or deleted watches in the Watch Window: the whole list. `SheetWatch` is `{ sheet: string; cell: string }`. |
| `pivotDialog` | `PivotDialogRequest` | A request for a dialog over a PivotTable's field that the sheet does not open itself: of another kind, or where the source has no `pivotCells` or `structure`; Field Settings, Value Field Settings and the field's sort and filter menu (`fieldSettings`, `valueFieldSettings`, `fieldFilter`) are the sheet's own otherwise. See [pivot-tables.md](pivot-tables.md#dialogs-the-pane-asks-for). |

### Slot

| Slot | Scope | Meaning |
| --- | --- | --- |
| `fallback` | `{ failure: SheetFailure; retry: () => void }` | The workbook cannot be displayed: the source's error and a retry function. Without the slot the sheet shows its own message and a Retry button. |

### `SheetViewState`

| Field | Type | Meaning |
| --- | --- | --- |
| `sheet` | `string` | The displayed sheet. |
| `ref` | `string` | The selection as Excel writes it: `B2:D5`, `B:D`, `2:5`, `1:1048576`; of several ranges, the active cell's (`areas` has them all). |
| `editing` | `true?` | A cell editor is open, in the grid or formula bar. Absent after commit or cancellation; a host can collapse its own panels while it is set. |
| `formula` | `string?` | The active cell's formula as displayed. |
| `value` | `string?` | The active cell's displayed text. |
| `locale` | `string?` | The sheet's locale, its `locale` prop or the source's; absent without either (en-US). `SheetToolbar` and `FormatDialog` take it as theirs. |
| `style` | `CellStyle?` | The active cell's style; absent while its window is not loaded. |
| `numberFormat` | `string?` | The active cell's number format code; absent for General. |
| `cellValue` | `CellValue?` | The active cell's value from the loaded window, absent for an empty cell; the toolbar's Increase and Decrease Decimal step from it. |
| `columnWidth` | `number?` | The active cell's column width as the workbook stores it (xlcalc's units), absent for the default. |
| `merged` | `string?` | The merged range containing the active cell. |
| `canMerge` | `true?` | The merge commands are available: the source has `structure`, the sheet is editable, and no display filter is on. |
| `canAutoSum` | `true?` | AutoSum is available (`autoSum()`): the source has `autoSum` and the sheet is editable. |
| `canFormatPainter` | `true?` | Format Painter is available (`formatPainter()`): the source has `structure`, the sheet is editable, and no display filter is on. |
| `painting` | `FormatPainterMode?` | Format Painter holds a brush: `'once'` or `'keep'`; a ribbon shows its button pressed. |
| `filtered` | `true?` | The display filter has a condition or a sort: a ribbon shows Filter pressed and enables Clear. |
| `autoFilter` | `string?` | The sheet's AutoFilter range (`SheetInfo.autoFilter`): a ribbon shows Data > Filter pressed ([autofilter.md](autofilter.md)). |
| `canAutoFilter` | `true?` | Data > Filter is available (`toggleAutoFilter()`): the source has `setAutoFilter` and the sheet is editable. |
| `showFormulas` | `true?` | Excel's Show Formulas is on for the displayed sheet, so a ribbon shows its button pressed ([view.md](view.md#show-formulas)). |
| `zoom` | `number?` | The sheet's zoom in percent; absent at 100%. |
| `allNotes` | `true?` | Excel's Show All Notes is on (`showNotes()`), so a ribbon shows its button pressed. |
| `split` | `true?` | The sheet's window is split (`SheetInfo.split`, `split()`), so a ribbon shows View > Split pressed ([view.md](view.md#split)). |
| `gridlines`, `headings` | `false?` | The displayed sheet hides its gridlines or its row numbers and column letters (View > Show), so a ribbon shows their boxes unchecked ([view.md](view.md#gridlines-and-headings)). |
| `font` | `{ name; size }?` | The workbook's default font (`SheetInfo.font`), which a cell without a font of its own displays; the toolbar's Font and Font Size boxes show it for such a cell. |
| `calculation` | `CalculationMode?` | The workbook's calculation option, from a source with `calculation`: a ribbon shows the checked item of Calculation Options ([calculation.md](calculation.md)). |
| `calculationPending` | `true?` | In Manual, cells wait for a calculation: the status bar shows Calculate. |
| `canRefreshAll` | `true?` | Data > Refresh All is available (`refreshAll()`): the source has `refreshConnections` and the sheet is editable. |
| `pivot` | `string?` | The name of the PivotTable under the active cell (`SheetInfo.pivots`, its Filters area too): a ribbon shows Excel's PivotTable Analyze and Design tabs while it is there ([pivot-tables.md](pivot-tables.md)). |
| `canRefreshPivot` | `true?` | Refresh is available (`refreshPivot()`): the active cell is in a PivotTable, the source has `structure`, and the sheet is editable and not protected, as Excel refreshes no PivotTable on a protected sheet whatever it allows ([pivot-tables.md](pivot-tables.md#protection)). |
| `fieldList` | `true?` | The PivotTable Fields pane is shown: the active cell is in a PivotTable, the source has `pivotTable`, and Excel's Field List is on (`fieldList()`). |
| `canInsertPivot` | `true?` | Insert > PivotTable is available (`insertPivotTable()`): the source has `structure` and the sheet is editable. |
| `canInsertSlicer` | `true?` | Insert Slicer and Insert Timeline are available (`insertSlicer()`, `insertTimeline()`): the active cell is in a PivotTable, the source has `structure`, the sheet is editable and its protection allows Edit objects and Use PivotTable and PivotChart ([slicers.md](slicers.md)). |
| `object` | `SheetObjectRef?` | The slicer or timeline selected, `{ kind: 'slicer' \| 'timeline'; name }`: a ribbon shows Excel's Slicer or Timeline tab while it is there. |
| `canEditPivot` | `true?` | The PivotTable under the active cell can be changed: its dialogs, PivotTable Analyze and Design (`pivotCommand()`, `groupPivot()`, `ungroupPivot()`, `pivotDesign()`). The source has `structure`, `pivotTable` and `pivotCells`, the sheet is editable, and its protection allows Use PivotTable and PivotChart. |
| `protection` | `SheetProtection?` | The displayed sheet is protected (`SheetInfo.protection`), with what users may still do: the toolbar disables formatting without `formatCells`, as Excel does ([protection.md](protection.md)). |
| `areas` | `string[]?` | A selection of several ranges, as Go To Special makes it: each range as Excel writes it, `ref` (the active cell's range) among them; absent for a single range. `SheetToolbar` and `FormatDialog` format every range ([go-to-and-symbol.md](go-to-and-symbol.md#a-selection-of-several-ranges)). |

`SheetLinkEvent` is a window's hyperlink (`href`, `location`, `tooltip`, `target`) with the `sheet` and `cell` it belongs to. `SheetFailure` is `{ error: unknown; text: string }`.

### `SheetViewApi`

`SheetView` exposes these methods through a template ref (`ref="sheet"`, `const sheet = ref<SheetViewApi | null>(null)`). Each call goes through the source just as the sheet's own keyboard commands do: the outcome is applied, its selection is set without the flash and the Back history entry that `focus` creates, a rejection is displayed in the sheet's message line, and after `format`, `structure`, `outline`, `freezePanes` or a table command the sheet reloads unless the source has sent `reload` (after `format`, also unless it has sent `repaint`, which re-reads the windows over its ranges). A method that returns a promise of `EditOutcome | null` resolves to the source's outcome, or to `null` when nothing was sent (the source lacks the method, the sheet is read-only, or an undo is still pending).

| Method | Returns | Meaning |
| --- | --- | --- |
| `undo()` | `Promise<EditOutcome \| null>` | The source's `undo`. |
| `redo()` | `Promise<EditOutcome \| null>` | The source's `redo`. |
| `format(patches: SheetFormatPatch[])` | `Promise<EditOutcome \| null>` | Formats the active sheet in one call to the source's `format`. A patch without `range` applies to the selection, written as Excel writes it (`B:B`, `2:5`). |
| `structure(op: SheetOp)` | `Promise<EditOutcome \| null>` | A structure operation; the sheet displayed afterwards is the one Excel displays. |
| `outline(change: OutlineChange)` | `Promise<EditOutcome \| null>` | Group, Ungroup, a group's button, a level button. |
| `freezePanes(mode?: FreezeMode)` | `Promise<EditOutcome \| null>` | Excel's Freeze Panes through the source's `freeze`: `'panes'` (the default, at the active cell), `'unfreeze'`, `'topRow'`, `'firstColumn'`. Nothing is sent when there is nothing to freeze or unfreeze. |
| `merge(command: MergeCommand)` | `Promise<EditOutcome \| null>` | `'mergeCenter'`, `'mergeAcross'`, `'mergeCells'` or `'unmergeCells'` over the selection through `structure`, with Excel's warning first when values would be lost. `null` also for a single cell outside a merged range, under a display filter, and on Cancel in the warning. |
| `fillDown()` | `Promise<EditOutcome \| null>` | Excel's Fill Down (Ctrl+D) through `structure`: the selection's top row copied over its other rows, or the row above into a selection one row tall ([editing.md](editing.md)). `null` also under a display filter, for row 1 alone, and when a filled cell is locked. |
| `fillRight()` | `Promise<EditOutcome \| null>` | Excel's Fill Right (Ctrl+R): the same along the columns, from the selection's left column or the column to its left. |
| `showFormulas(on?: boolean)` | `boolean` | Turns Excel's Show Formulas on or off on the displayed sheet, or toggles it without `on`, as Ctrl+` does; whether it is on afterwards. A view setting: nothing goes to the source. |
| `showNotes(on?: boolean)` | `boolean` | Excel's Show All Notes: every note drawn all the time, toggled without `on`; whether it is on afterwards. A view setting: nothing goes to the source ([links-notes.md](links-notes.md#notes-shown-all-the-time)). |
| `split(on?: boolean)` | `boolean` | Excel's View > Split, toggled without `on`: splits the window above and to the left of the active cell (at the middle with the first cell in view active) or removes the split, through the source's `split`, not an undo step; whether the sheet is split afterwards. `false` without `split`, on a read-only sheet, with frozen panes or under a display filter. The sheet draws the split's panes, which scroll apart, and its bars, which move and remove the lines ([view.md](view.md#split)). |
| `showGridlines(on?: boolean)`, `showHeadings(on?: boolean)` | `boolean` | Excel's View > Show > Gridlines and Headings on the displayed sheet, toggled without `on`; whether they show afterwards. Drawn at once and kept through the source's `show`, not an undo step; for a read-only sheet or a source without `show`, in the browser as Show Formulas is ([view.md](view.md#gridlines-and-headings)). |
| `formatCells(at?: FormatCellsAt)` | `boolean` | Opens Excel's Format Cells dialog, on the tab it was last on or at `at` (a tab, and on the Number tab an item of its list picked, as the toolbar's More Accounting Formats... opens it at Accounting); `false` when the sheet cannot be formatted. |
| `reapplyFilter()` | `Promise<boolean>` | Excel's Reapply; `false` when no display filter is on. |
| `explain()` | `boolean` | Opens the Trace Precedents panel for the active cell; `false` if the source has no `explain`, or on a protected sheet, as Excel disables formula auditing there. |
| `goTo()` | `boolean` | Opens Excel's Go To dialog (F5, Ctrl+G); `false` while no sheet is displayed ([go-to-and-symbol.md](go-to-and-symbol.md#go-to)). |
| `workbookStatistics()` | `boolean` | Opens Excel's Workbook Statistics for the displayed sheet with the source's `workbookStatistics` answer: its end and counts and the workbook's, in the rows Excel for Mac shows. `false` without `workbookStatistics` or while no sheet is displayed ([sheets.md](sheets.md#workbook-statistics)). |
| `goToSpecial()` | `boolean` | Opens Excel's Go To Special dialog; OK selects the cells it finds, several ranges at once. `false` without the source's `specialCells`, while no sheet is displayed, under a display filter or on a protected sheet ([go-to-and-symbol.md](go-to-and-symbol.md#go-to-special)). |
| `insertSymbol()` | `boolean` | Opens Excel's Symbol dialog: Insert puts the character at the caret of an open edit, otherwise starts editing the active cell with it; `false` on a read-only sheet or without an active cell ([go-to-and-symbol.md](go-to-and-symbol.md#symbol)). A host button that calls it during an edit keeps the edit open only if it does not take focus (`@mousedown.prevent`). |
| `defineName()` | `boolean` | Opens Excel's New Name dialog (Define Name) for the selection; `false` when names cannot be defined (no `names` or `setNames`, a read-only sheet) or a cell is being edited. See [names.md](names.md). |
| `nameManager()` | `boolean` | Opens Excel's Name Manager (Ctrl+F3); `false` without the source's `names` or while a cell is being edited. Without `setNames` or on a read-only sheet it only lists the names. |
| `createNames()` | `boolean` | Opens Excel's Create Names from Selection dialog (Ctrl+Shift+F3, Cmd+Shift+F3 on a Mac) with the boxes Excel checks; OK makes the names through the source's `namesFromSelection` and `setNames` as a single undo step. `false` without `namesFromSelection`, `names` or `setNames`, on a read-only sheet or while a cell is being edited ([names.md](names.md#create-from-selection)). |
| `setZoom(zoom: number \| 'selection')` | `number` | Excel's zoom of the active sheet: a percentage, rounded and kept within 10 to 400, or `'selection'` for Zoom to Selection. Returns the zoom set; it is not reported by the `zoom` event. |
| `watchWindow(open?: boolean)` | `boolean` | Opens the Watch Window (`true`, the default) or closes it (`false`); returns whether it is open. |
| `traceDependents()` | `Promise<boolean>` | Excel's Trace Dependents through the source's `dependents`: arrows from the active cell to its direct dependents, and the next level with each further call; `false` when nothing was added, or on a protected sheet. See [view.md](view.md#trace-dependents). |
| `removeArrows()` | `boolean` | Excel's Remove Arrows: every tracer arrow; `false` when there were none. |
| `insertTable(style?: TableStyle)` | `Promise<boolean>` | Excel's Insert Table and Format as Table (Ctrl+T, Ctrl+L): the Create Table dialog for the selection or the active cell's current region; `false` without the source's `table` or on a read-only sheet. See [tables.md](tables.md). |
| `setTableStyle(style?: TableStyle)` | `Promise<EditOutcome \| null>` | Sets the active table's built-in or custom style and options. Omit `style` for Excel's default, or pass `{}` for no style. |
| `convertToRange()` | `Promise<EditOutcome \| null>` | Excel's Convert to Range on the table at the active cell, after Excel's question. |
| `deleteTable()` | `Promise<EditOutcome \| null>` | Delete Table: the table at the active cell with its cells. |
| `checkSpelling()` | `boolean` | Excel's Spelling (F7) through the source's `spelling`: the dialog from the active cell, within a selection of more than one cell; `false` without `spelling`. See [editing.md](editing.md#spelling). |
| `autoSum(fn?: AutoSumFunction)` | `Promise<boolean>` | Excel's AutoSum (Alt+=) through the source's `autoSum`: the active cell's edit opens with `=SUM(range)`, the range selected, so Enter enters it and typing or the arrows replace it; with `fn` (`'average'`, `'count'`, `'max'`, `'min'`), that function of Excel's AutoSum list. `false` without `autoSum`, with a function the source does not list in `autoSumFunctions`, on a read-only sheet, while a cell is being edited or when the source guesses nothing. See [editing.md](editing.md#autosum). |
| `pasteSpecial()` | `boolean` | Opens Excel's Paste Special dialog (Ctrl+Alt+V, Ctrl+Cmd+V on a Mac) for the copied range: its Paste choices, Operation, Skip blanks and Transpose, through `structure` (`copyRange` with `paste`, `transpose`, `operation` and `skipBlanks`; xlcalc 0.65). `false` without a copy in copy mode (a cut has none), without `structure`, on a read-only sheet or under a display filter. See [clipboard.md](clipboard.md#paste-special). |
| `formatPainter(mode?: FormatPainterMode \| 'off')` | `boolean` | Excel's Format Painter: `'once'` (the default) takes the selection's formats and paints them onto the next range selected with the mouse or a touch, `'keep'` until Esc or `'off'`; each painting is a single undo step through `structure` (`copyRange` with `paste: 'formats'`). Whether painting is on afterwards. See [clipboard.md](clipboard.md#format-painter). |
| `filterColumn()` | `boolean` | Opens the display filter's menu for the active cell's column, below its AutoFilter button or its column letter; `false` without the source's `visibleRows` and `columnValues`, or for a column without a funnel (outside the AutoFilter, or on a sheet without one whose source has `setAutoFilter`). See [view.md](view.md#the-display-filter-on-a-ribbon). |
| `clearFilter()` | `boolean` | Data > Clear: every condition and the sort of the display filter; `false` when none is on. |
| `sortColumn(dir: 'asc' \| 'desc')` | `boolean` | Sort A to Z or Z to A by the active cell's column, as the display filter sorts (the data do not change); `false` without the display filter or for a column without a funnel, as for `filterColumn()`. |
| `toggleAutoFilter()` | `Promise<EditOutcome \| null>` | Excel's Data > Filter (Ctrl+Shift+L) through the source's `setAutoFilter`, as a single undo step: removes the sheet's AutoFilter with its conditions, or puts one over the selection, or over the active cell's current region, trimmed to the data as Excel trims it. `null` without `setAutoFilter`, on a read-only sheet, or with no data there, when the sheet displays Excel's message. See [autofilter.md](autofilter.md). |
| `insertFunction()` | `boolean` | Opens Excel's Insert Function dialog, as the formula bar's fx and AutoSum's More Functions… do; `false` on a read-only sheet or without the source's `functionNames`. See [autocomplete.md](autocomplete.md#insert-function). |
| `clear(what: ClearKind)` | `Promise<EditOutcome \| null>` | Excel's Home > Clear > Clear Formats (`'formats'`) or Clear All (`'all'`) over the selection through the source's `clear`, as a single undo step; under a display filter, over its visible rows. `null` also over a locked cell. See [links-notes.md](links-notes.md#clear-formats-and-clear-all). |
| `insertLink()` | `boolean` | Opens Excel's Insert Hyperlink dialog (Ctrl+K) for the selection, as Edit Hyperlink when the active cell has a link; OK writes the link through the source's `link`. `false` without `link`, on a read-only sheet or over a locked cell. See [links-notes.md](links-notes.md#hyperlinks). |
| `dataValidation()` | `boolean` | Opens Excel's Data Validation dialog for the selection over the source's `rules` and `setRules`, after Excel's question where the selection holds rules of more than one kind or cells without the rule; `false` when the sheet is read-only or the source lacks either method. See [validation.md](validation.md#the-data-validation-dialog). |
| `quickRule(kind: QuickRule)` | `boolean` | Opens the dialog of a quick rule from Excel's Highlight Cells Rules or Top/Bottom Rules for the selection; OK adds the rule first in priority. `false` without the source's `rules` and `setRules` or on a read-only sheet, as for the methods below. See [conditional-formatting.md](conditional-formatting.md). |
| `dataBars(color: DataBarColor, fill?: 'gradient' \| 'solid')` | `Promise<EditOutcome \| null>` | Adds Excel's data bar of that color over the selection. |
| `colorScale(preset: ColorScalePreset)` | `Promise<EditOutcome \| null>` | Adds a color scale of Excel's gallery over the selection. |
| `iconSet(icons: IconSetName)` | `Promise<EditOutcome \| null>` | Adds an icon set over the selection, with Excel's thresholds in percent. |
| `clearRules(from: ClearRulesFrom)` | `Promise<EditOutcome \| null>` | Excel's Clear Rules from Selected Cells (`'selection'`: a rule keeps the rest of its cells) or from Entire Sheet (`'sheet'`); `null` when no rule is there to clear. |
| `newRule()` | `boolean` | Opens Excel's New Formatting Rule dialog for the selection. |
| `manageRules()` | `boolean` | Opens Excel's Conditional Formatting Rules Manager. |
| `calculate(scope?: 'workbook' \| 'sheet')` | `Promise<EditOutcome \| null>` | Excel's Calculate Now (F9, `'workbook'`, the default) or Calculate Sheet (Shift+F9, `'sheet'`, the active sheet) through the source's `calculate`; `null` without it or on a read-only sheet. See [calculation.md](calculation.md). |
| `setCalculation(mode: CalculationMode)` | `Promise<EditOutcome \| null>` | Excel's Calculation Options (`'automatic'`, `'autoNoTable'`, `'manual'`) through the source's `setCalculation`; `null` without it or on a read-only sheet. |
| `insertSlicer()` | `boolean` | Opens Excel's Insert Slicers dialog over the PivotTable under the active cell, a box for each field of its cache; OK adds a slicer of each field checked (`addSlicer` through `structure`) and selects the last. `false` while `state.canInsertSlicer` is absent. See [slicers.md](slicers.md#insert-slicer-and-insert-timeline). |
| `insertTimeline()` | `boolean` | Opens Excel's Insert Timelines dialog, its fields of dates, or without one Excel's alert; OK adds a timeline of each field checked (`addTimeline`). `false` while `state.canInsertSlicer` is absent. |
| `slicerSettings()` | `boolean` | Opens Excel's Slicer Settings for the selected slicer (`state.object`): its caption and header, the sorting and the items with no data, applied by OK as one `editSlicer`. `false` without a slicer selected or where its choice cannot change. |
| `reportConnections()` | `boolean` | Opens Excel's Report Connections for the selected slicer or timeline: the PivotTables of its pivot cache, those it filters checked; OK sends the new list as one `editSlicer` or `editTimeline`. `false` without one selected or where its choice cannot change. |
| `refreshPivot()` | `Promise<EditOutcome \| null>` | Excel's PivotTable Analyze > Refresh (Alt+F5) of the PivotTable under the active cell through the source's `structure` (`refreshPivots` naming it), one step of undo, after which the sheet reloads; `null` without a PivotTable there, without `structure`, on a read-only sheet or on a protected one. See [pivot-tables.md](pivot-tables.md#refresh-and-refresh-all). |
| `insertPivotTable()` | `Promise<boolean>` | Excel's Insert > PivotTable: opens its dialog (PivotTable from table or range) with the table at the active cell, the selection or the active cell's current region; OK creates the PivotTable on a new sheet at A3 or at the location given through the source's `structure` (`addPivotTable`), one step of undo, and selects its top-left cell. `false` without `structure` or on a read-only sheet. See [pivot-tables.md](pivot-tables.md#insert-pivottable). |
| `fieldList(show?: boolean)` | `boolean` | Excel's PivotTable Analyze > Field List, toggled without `show`: whether the PivotTable Fields pane shows while the active cell is in a PivotTable; on by default. Returns whether it is on. |
| `pivotDialog(request: PivotDialogRequest)` | `boolean` | Opens a dialog over a PivotTable's field, as the pane's menus do: Field Settings, Value Field Settings (the value field by its index in the saved `values`), or the field's sort and filter menu at `at`; a request of another kind, or one the sheet cannot open (a source without `pivotCells` or `structure`), goes to the host as the `pivotDialog` event. `false` on a read-only sheet. See [pivot-tables.md](pivot-tables.md#dialogs-over-a-pivottable). |
| `pivotCommand(command: 'options' \| 'calculatedField' \| 'calculatedItem' \| 'groupField')` | `Promise<boolean>` | Opens Excel's PivotTable Options, Insert Calculated Field, Insert Calculated Item of the active cell's field, or Grouping of its field (PivotTable Analyze > Group Field) over the PivotTable under the active cell; each OK is one step of undo through `structure`. `false` where it cannot open (`canEditPivot` off, no field there). |
| `groupPivot()` | `Promise<boolean>` | Excel's PivotTable Analyze > Group Selection: Grouping over a field of dates or numbers with one item selected, or the items selected gathered into a group by hand (`groupPivotField`, `by: 'items'`). `false` where nothing opened or was sent. |
| `ungroupPivot()` | `Promise<EditOutcome \| null>` | Excel's Ungroup: the groups selected of a field grouped by hand, or the active cell's field of dates or numbers (`ungroupPivotField`); `null` when nothing was sent. |
| `pivotDesign(change: PivotDesignChange)` | `Promise<EditOutcome \| null>` | A command of Excel's Design tab over the PivotTable under the active cell, one `editPivotTable`: Subtotals, Grand Totals, Report Layout, Blank Rows. `null` when nothing was sent. |
| `refreshAll()` | `Promise<EditOutcome \| null>` | Excel's Data > Refresh All (Ctrl+Alt+F5) through the source's `refreshConnections`: every call outside the workbook asked again, not a step of undo, and in `./local` the PivotTables refreshed, one step of undo; `null` without it or on a read-only sheet. See [calculation.md](calculation.md#refresh-all). |
| `protectSheet()` | `boolean` | Opens Excel's Protect Sheet dialog for the displayed sheet, without a password; OK protects it through the source's `protect`, as a single undo step. `false` without `protect`, on a read-only sheet, or on a protected one ([protection.md](protection.md)). |
| `unprotectSheet()` | `Promise<EditOutcome \| null>` | Excel's Unprotect Sheet on the displayed sheet through the source's `protect`; `null` when nothing was sent (no `protect`, a read-only sheet, an unprotected one). |

`QuickRule` is `'greaterThan' | 'lessThan' | 'between' | 'equalTo' | 'textContains' | 'dateOccurring' | 'duplicateValues' | 'top10' | 'top10Percent' | 'bottom10' | 'bottom10Percent' | 'aboveAverage' | 'belowAverage'`, `DataBarColor` is `'blue' | 'green' | 'red' | 'orange' | 'lightBlue' | 'purple'`, `ColorScalePreset` names a color scale of Excel's gallery from the highest numbers' color to the lowest's (`'greenYellowRed'`, `'redYellowGreen'`, `'greenWhiteRed'`, `'redWhiteGreen'`, `'blueWhiteRed'`, `'redWhiteBlue'`, `'whiteRed'`, `'redWhite'`, `'greenWhite'`, `'whiteGreen'`, `'greenYellow'`, `'yellowGreen'`), and `ClearRulesFrom` is `'selection' | 'sheet'`; `IconSetName` is xlcalc's.

`SheetFormatPatch` is a `FormatPatch` whose `range` is optional. `FreezeMode` is `'panes' | 'unfreeze' | 'topRow' | 'firstColumn'`, `MergeCommand` is `'mergeCenter' | 'mergeAcross' | 'mergeCells' | 'unmergeCells'`. `ListSort` is `{ col: number; dir: 'asc' | 'desc' }`, with a 1-based column.

The host's own buttons calling the sheet's methods; the source here is `localSource`, which has `format`, `undo`, `structure` and `freeze`:

```vue
<script setup lang="ts">
import { onUnmounted, ref } from 'vue'
import { SheetView, type SheetViewApi } from '@xlcalc/vue'
import { localSource } from '@xlcalc/vue/local'
import '@xlcalc/vue/style.css'

const source = localSource({
  sheets: [
    {
      name: 'Plan',
      cells: {
        A1: { value: 'Item' }, B1: { value: 'Sum' },
        A2: { value: 'Rent' }, B2: { value: 1200 },
        A3: { value: 'Food' }, B3: { value: 400 },
        A4: { value: 'Total' }, B4: { formula: 'SUM(B2:B3)' },
      },
    },
  ],
})
onUnmounted(() => void source.close())

const sheet = ref<SheetViewApi | null>(null)
// Bold on a yellow fill over the selection, a single undo step
const highlight = () => sheet.value?.format([{ style: { font: { bold: true }, fill: { color: '#FFF2CC' } } }])
</script>

<template>
  <button @click="sheet?.undo()">Undo</button>
  <button @click="highlight">Highlight</button>
  <button @click="sheet?.freezePanes('topRow')">Freeze the top row</button>
  <button @click="sheet?.merge('mergeCenter')">Merge and center</button>
  <button @click="sheet?.formatCells()">Format Cells…</button>
  <SheetView ref="sheet" :source="source" style="height: 360px" />
</template>
```

## `SheetToolbar`

Excel's formatting toolbar over the same source; shown only when the source has `format`. See [toolbar.md](toolbar.md).

| Prop | Type | Meaning |
| --- | --- | --- |
| `source` | `ToolbarSource` (the same as `SheetSource`) | The sheet's source. |
| `state` | `SheetViewState \| null` | The payload of the sheet's `state` event; with `null` the buttons are disabled. |
| `messages` | `Partial<SheetMessages>` | Interface texts. |
| `locale` | `string` | The workbook's locale, in which the Number Format box names its categories and items and Accounting Number Format's menu puts its currency first, with Excel's codes in that locale; by default the sheet's (`state.locale`), else the source's `locale`, en-US without any. The prop overrides them. |
| `sheet` | `SheetViewApi \| null` | The sheet's template ref. With it the toolbar formats, undoes, redoes and merges through the sheet; without it, through the source, and it emits `select` and `error`. |
| `hostDialog` | `boolean` | The host opens its own dialog on `formatCells`, as when it listens: for a host whose listener the toolbar cannot see, such as a custom element's. |
| `fonts` | `readonly string[]` | The Font box's list, in place of Excel's common fonts (Aptos, Arial, Calibri and others): a browser does not tell which fonts are installed. |
| `items` | `readonly ToolbarItem[]` | The groups to draw, in order, and the host's buttons among them; without it every group in the default order, `TOOLBAR_GROUPS`. An unknown or repeated group is skipped. See [toolbar.md](toolbar.md#choosing-the-buttons). |
| `rows` | `number` | How many lines the items may take before the rest go into the menu under More; 1 by default, one line on a touch screen below 600 px or in a window no more than 500 px high. 2 lays the toolbar out as Excel's ribbon: one sequence of groups, each two rows tall, whole groups that do not fit going into More; other values wrap the items onto that many lines, `Infinity` all of them. See [toolbar.md](toolbar.md#two-rows-as-excels-ribbon). |

| Event | Payload | When |
| --- | --- | --- |
| `select` | `{ sheet: string; range: string }` | Where the selection goes after an undo or a redo, for the sheet's `focus`; not emitted with `sheet`. |
| `error` | `string` | The source rejected a call or the call failed; not emitted with `sheet`. |
| `done` | none | A call has completed, or Esc left the Font or Font Size box: the host may return focus to the grid. |
| `formatCells` | `FormatCellsAt \| undefined` | Format Cells… was clicked (no payload), or More Accounting Formats... (`{ tab: 'number', choice: 'accounting' }`) or Format Cell Alignment (`{ tab: 'alignment' }`), with where the dialog opens, for `FormatDialog`'s `at`. With a listener or `hostDialog`, they open the host's dialog; without one, the sheet's dialog (through `sheet`), and without either there is no button and no such item. |

| Type or value | Meaning |
| --- | --- |
| `ToolbarGroup` | `'undo' \| 'formatPainter' \| 'font' \| 'fontStyle' \| 'borders' \| 'colors' \| 'verticalAlign' \| 'orientation' \| 'align' \| 'merge' \| 'number' \| 'formatCells' \| 'autoSum' \| 'autoFilter' \| 'pivotTable' \| 'refreshAll' \| 'pivotAnalyze' \| 'pivotDesign'`, in the default order: Undo and Redo; Format Painter; the Font and Font Size boxes with Increase and Decrease Font Size; Bold, Italic and Underline with its menu (Underline, Double Underline); borders; fill and font color; Top, Middle and Bottom Align; Orientation with its menu; horizontal alignment with Decrease and Increase Indent and Wrap Text; Merge & Center; the Number Format box with Accounting Number Format and its menu of currencies, Percent Style, Comma Style and Increase and Decrease Decimal; Format Cells; AutoSum; Insert > PivotTable, with `sheet` and the source's `structure`; Data > Refresh All with its list's Refresh All and Refresh, with `sheet` and the source's `refreshConnections`; PivotTable Analyze's Options, Group Selection, Ungroup, Group Field and Fields, Items, & Sets (`pivotAnalyze`), and Design's Subtotals, Grand Totals, Report Layout and Blank Rows with their lists (`pivotDesign`), shown with `sheet` and the source's `pivotCells` while the active cell is in a PivotTable. |
| `ToolbarButton` | `{ id: string; label: string; icon?: Component \| string; run?: () => void; menu?: readonly ToolbarMenuItem[]; disabled?: boolean; pressed?: boolean; group?: string; size?: 'large' }`: a host's button. `label` is its tooltip and accessible name, and its text without `icon`; `icon` is a Vue component (it gets the class `xs-icon`) or SVG markup, drawn at the toolbar's icon size; `pressed` shows it pressed, with `aria-pressed`. With `menu`, a click opens the list (`data-tb-host-menu="<id>"`); with `run` too the button is split, its part running `run` and its arrow opening the list. `group` puts it in a ribbon group: host buttons next to each other with the same `group` (or all without one) form one group, and a `group` named as an adjacent stacked group of the toolbar's (`'autoSum'`) joins that one; `size: 'large'` draws it as tall as both rows of `rows: 2`, with `label` (without its key) under its icon, as Excel's PivotTable ([toolbar.md](toolbar.md#two-rows-as-excels-ribbon)). Its hook is `data-tb-host="<id>"`. |
| `ToolbarMenuItem` | `{ id: string; label: string; run: () => void; disabled?: boolean }`: an item of a host's button's list, hook `data-tb-host-item="<id>"`. |
| `ToolbarItem` | `ToolbarGroup \| ToolbarButton`. |
| `FormatPainterMode` | `'once' \| 'keep'`: Format Painter's brush paints one range, or until it is turned off. |
| `TOOLBAR_GROUPS` | `readonly ToolbarGroup[]`: every group in the default order, Excel for Windows' ribbon order, for a host that adds its buttons (`[...TOOLBAR_GROUPS, button]`). |

## `PivotFieldsPane`

Excel's PivotTable Fields pane over the PivotTable under the active cell, for a host that places it itself (`SheetView`'s `pivotFields` off); `SheetView` draws it next to the grid by default. It fills its container's height; a host shows it while `state.fieldList` is on. See [pivot-tables.md](pivot-tables.md#the-pivottable-fields-pane).

| Prop (`PivotFieldsPaneProps`) | Type | Meaning |
| --- | --- | --- |
| `source` | `SheetSource` | The sheet's source: the pane reads the PivotTable through its `pivotTable` and again on its `reload` and `sheets` events. |
| `sheet` | `SheetViewApi \| null` | The sheet's template ref: the pane's changes go through its `structure`, its close button is `fieldList(false)`, and its menus' dialogs go to `pivotDialog`. Without it the pane only shows the PivotTable. |
| `state` | `SheetViewState \| null` | The payload of the sheet's `state` event: the pane shows the PivotTable of `pivot` while `fieldList` is on. |
| `messages` | `Partial<SheetMessages>` | Interface texts. |

| Type | Meaning |
| --- | --- |
| `PivotDesignChange` | `{ subtotals: 'none' \| 'bottom' \| 'top' } \| { grandTotals: 'off' \| 'on' \| 'rows' \| 'columns' } \| { layout: 'compact' \| 'outline' \| 'tabular' } \| { repeatLabels: boolean } \| { blankLine: boolean }`: a command of Excel's Design tab (`pivotDesign()`): Subtotals' Do Not Show and Show all at Bottom or at Top of Group, Grand Totals' four items, Report Layout's forms and Repeat All or Do Not Repeat Item Labels, Blank Rows' Insert or Remove. |
| `PivotDialogRequest` | `{ dialog: 'fieldSettings' \| 'valueFieldSettings' \| 'fieldFilter'; sheet: string; pivot: string; field: number; value?: number; at?: { left; top; width; height } }`: Field Settings… of a field on Filters, Columns or Rows, Value Field Settings… of a value field (`value` its index in the PivotTable's `values` as the source holds it), or the field's sort and filter menu (the arrow beside it in the list). `field` is the index of the cache field; `at` is the pane's control in the viewport's coordinates, where a menu opens. |

## `FormatDialog`

Excel's Format Cells dialog for the selection, for a host that places its own dialog. `SheetView` has a built-in one; see [toolbar.md](toolbar.md#formatdialog).

| Prop | Type | Meaning |
| --- | --- | --- |
| `open` | `boolean` | Shown while true; each time it opens, it starts from the active cell's formatting. |
| `state` | `SheetViewState \| null` | The payload of the sheet's `state` event; with `null` nothing is shown. |
| `messages` | `Partial<SheetMessages>` | Interface texts. |
| `locale` | `string` | The workbook's locale for the Number tab; by default the sheet's (`state.locale`), en-US without it. The prop overrides it. |
| `at` | `FormatCellsAt \| null` | Where it opens: a tab, and on the Number tab an item of its list picked, as the toolbar's `formatCells` event gives it; without it, the tab it was last on. |

| Event | Payload | When |
| --- | --- | --- |
| `apply` | `SheetFormatPatch[]` | OK was clicked with changes: patches for the sheet's `format`. |
| `close` | none | OK or Cancel was clicked: the host hides the dialog. |

| Type | Meaning |
| --- | --- |
| `FormatCellsTab` | `'number' \| 'alignment' \| 'font' \| 'border' \| 'fill' \| 'protection'`: a tab of the dialog. |
| `FormatCellsAt` | `{ tab: FormatCellsTab; choice?: FormatChoiceKey }`: where the dialog opens, a tab and on the Number tab an item of its list (xlcalc's `FormatChoiceKey`, `'accounting'` for More Accounting Formats...) picked as it opens, so that OK applies it. |

## The source: `SheetSource`

The component accesses its data only through this interface. Rows and columns are 1-based, cells are A1 addresses, and formulas are displayed and typed in the source's own locale. Two methods are required; each optional method enables a feature. An editing method returns an `EditOutcome`.

A workbook calculated on the host's server reaches the sheet through `@xlcalc/vue/server` and `@xlcalc/vue/remote` ([below](#xlcalcvueremote-and-xlcalcvueserver), [remote.md](remote.md)), which carry every method of this contract; a host may also implement the contract over an API of its own.

A source may give the workbook's locale tag as `locale` (`ru-RU`; a property, not a method): the sheet, the toolbar and Format Cells take it as theirs unless their `locale` prop overrides it, and en-US without it. `localSource` and `remoteSource` have it; `memorySource` has none. Likewise `dateSystem` (`1900 | 1904`) gives the workbook's date system, 1900 without it, for the dates the toolbar formats itself (the Number Format list's samples); `localSource` has it for a workbook in 1904, and `remoteSource` passes on the server's.

### Required

| Method | Meaning |
| --- | --- |
| `sheets(signal?) => Promise<SheetInfo[]>` | The workbook's sheets in order; read again after a structure change and on `reload`. |
| `window(req: WindowRequest, signal?) => Promise<SheetWindow \| SheetPending>` | A rectangular block of a sheet's cells (a window), at most `maxCells` cells. `SheetPending` makes the sheet wait and request it again. |

### Optional methods

| Method | Turns on | Without it | More |
| --- | --- | --- | --- |
| `edit(entries: CellEntry[], opts?: EditOptions)` | Editing. `text: null` clears. | The sheet is read-only. | [editing.md](editing.md) |
| `paste(sheet, cell, text)` | A paste parsed by the source, as a single undo step. | The fields go to `edit`. | [editing.md](editing.md) |
| `fill(sheet, range, text, active, opts?)` | Ctrl+Enter over a selection. | Only the active cell gets the text. | [editing.md](editing.md) |
| `undo()`, `redo()` | Undo and redo. | No undo. | [editing.md](editing.md) |
| `structure(op: SheetOp)` | Structure operations on sheets, rows and columns (insert, delete, rename, move, hide); copying and moving ranges; merging; xlcalc's operations on PivotTables, slicers and timelines, among them Refresh (`refreshPivots`). | No structure menu, no fill handle, and a copy is pasted as text. | [sheets.md](sheets.md), [clipboard.md](clipboard.md) |
| `layout(change: LayoutChange)` | Column widths and row heights, hiding and fitting rows and columns. | A changed width lasts until the page reloads. | [sheets.md](sheets.md) |
| `copyText(sheet, range, opts?) => Promise<string>` | Excel's clipboard text for a range. | The sheet copies the displayed text of its windows. | [clipboard.md](clipboard.md) |
| `format(sheet, patches: FormatPatch[])` | Formatting, the toolbar, Format Cells, Ctrl+B/I/U, Ctrl+Shift+%. | No toolbar. | [toolbar.md](toolbar.md) |
| `subscribe(listener: (e: SourceEvent) => void) => () => void` | Changes made elsewhere. Returns the unsubscribe function. | The sheet sees only its own edits. | [editing.md](editing.md) |
| `validation(sheet, cell, signal?) => Promise<SheetValidation \| null>` | Excel's validation dropdown and input message. | None. | [validation.md](validation.md) |
| `pick(sheet, cell, item, text)` | A picked list item written as Excel writes it. | The item goes to `edit` with `accept`. | [validation.md](validation.md) |
| `freeze(sheet, panes: { rows; cols } \| null)` | Freeze Panes in the context menu. | Only the formula bar's lock button hides the workbook's frozen panes. | [view.md](view.md) |
| `split(sheet, split: SheetSplit \| null)` | Keeps Excel's View > Split (`split()`) with the workbook, null removing it. Not an undo step, as in Excel. `./local` keeps it with the sheet's view and writes it to the file (xlcalc 0.67.0). | No View > Split. | [view.md](view.md#split) |
| `show(sheet, show: SheetShow)` | Keeps Excel's View > Show (`showGridlines`, `showHeadings`) with the workbook: `SheetShow` is `{ gridlines?; headings? }`, a setting that does not change left out. Not an undo step, as in Excel. | The sheet keeps them in the browser. | [view.md](view.md#gridlines-and-headings) |
| `tabColor(sheet, color: string \| null)` | Excel's Tab Color on the tab menu (with or without `structure`): a `#RRGGBB` color, null for No Color, as a single undo step. | Tab colors are drawn but not changed. | [sheets.md](sheets.md#tab-color) |
| `protect(sheet, protection: SheetProtection \| null)` | Excel's Protect Sheet with what users may still do (`{}`: selecting cells only), null for Unprotect Sheet, as a single undo step; the sheet tab's menu offers both. A source that has it refuses on a protected sheet what Excel refuses there, with `code: 'protected'`. There is no password. | Neither command; the sheet still disables on a protected sheet what Excel disables. | [protection.md](protection.md) |
| `functionNames(signal?) => Promise<string[]>` | Formula AutoComplete and Insert Function. | No list, and the fx button is disabled. | [autocomplete.md](autocomplete.md) |
| `functionSignature(name, signal?) => Promise<SheetFunctionSignature \| null>` | A function's arguments for Excel's argument tooltip while a formula is typed (`SUM(number1, [number2], ...)`), and for Insert Function its syntax, `description` and `category` with `categoryName` (xlcalc 0.42); the name as typed, in any letter case; null for a function the source does not know. | No tooltip; Insert Function lists only the names. | [autocomplete.md](autocomplete.md) |
| `explain(sheet, cell) => Promise<string>` | Trace Precedents. | No panel. | [view.md](view.md) |
| `end(sheet, cell, direction, signal?) => Promise<string>` | Ctrl+arrow as Excel's Range.End. | The edge of the data known to the sheet. | [editing.md](editing.md) |
| `stats(sheet, range, filter?, signal?) => Promise<RangeStats>` | Selection totals over the entire range. | Counted over the loaded windows. | |
| `find(req: FindRequest, signal?) => Promise<FindResult>` | Find. | No search. | [find-replace.md](find-replace.md) |
| `replace(req: FindRequest, by) => Promise<ReplaceOutcome>` | Replace. | No Replace row. | [find-replace.md](find-replace.md) |
| `outline(change: OutlineChange)` | The outline buttons, Group and Ungroup. | The bars are drawn, but their buttons do nothing. | [sheets.md](sheets.md) |
| `visibleRows(sheet, filter, signal?) => Promise<{ rows: number[] \| null }>` | The display filter and sort. | No filter. | [view.md](view.md) |
| `columnValues(sheet, col, filter, signal?) => Promise<{ values: { text; count }[]; more }>` | The filter funnel's list of values. | No list in the funnel. | |
| `setAutoFilter(sheet, range: string \| null)` | Excel's Data > Filter: the sheet's AutoFilter over `range` (header row first), or none, showing the rows its filter hid; a single undo step. | A sheet keeps the AutoFilter it has, and one without an AutoFilter has the funnels on its column letters. | [autofilter.md](autofilter.md) |
| `setFilterCriteria(sheet, criteria: FilterCriteria \| null)` | Stores the sheet AutoFilter’s criteria. Supported value/substring conditions update hidden rows in one undo step; opaque conditions stay stored without evaluation. Null clears the criteria and shows the filter’s rows. Sort metadata does not reorder cells. `./remote` and `./server` carry it as a write. | Filter choices remain display-only. | [autofilter.md](autofilter.md) |
| `clear(sheet, ranges: string[], what: ClearKind)` | Excel's Clear Formats (`'formats'`: styles, number formats and the conditional formats over the cells) and Clear All (`'all'`: also contents, hyperlinks, notes and data validation rules), as a single undo step. Delete clears contents through `edit`. | Neither is offered. | [links-notes.md](links-notes.md) |
| `link(sheet, range, link: SheetLink \| null)` | Excel's Insert Link over a range, the cells' contents kept; null is Remove Hyperlinks. | Links can be followed but not edited. | [links-notes.md](links-notes.md) |
| `note(sheet, cell, note: SheetNote \| null)` | Excel's New Note and Edit Note; null is Delete Note. | Notes are shown but not edited. | [links-notes.md](links-notes.md) |
| `names(signal?) => Promise<SheetName[]>` | The workbook's defined names for the Name Box, Go To, Formula AutoComplete and the Name Manager. | No names. | [names.md](names.md) |
| `setNames(names: SheetName[])` | Replaces the workbook's names (the Name Manager, Define Name, a name typed into the Name Box), as a single undo step. | The names are shown but cannot be changed. | [names.md](names.md) |
| `namesFromSelection(sheet, range, labels: SelectionLabels, signal?) => Promise<SheetName[]>` | Excel's Create from Selection: the workbook names the labels on the chosen sides of the range make (xlcalc's `SelectionLabels`: `{ top?, left?, bottom?, right? }`), referring absolutely to their cells, in the source's locale; none for labels alone. `./local` gives xlcalc's `getNamesFromSelection` (0.66.0). | No Create from Selection. | [names.md](names.md#create-from-selection) |
| `dependents(sheet, range, signal?) => Promise<SheetDependents>` | Excel's Trace Dependents: the cells whose formulas refer directly to the range. | No arrows. | [view.md](view.md#trace-dependents) |
| `rules(sheet, signal?) => Promise<SheetRules>` | A sheet's conditional formatting and data validation rules, for their dialogs; with `setRules`, the Data Validation dialog. | The rules are applied but not shown for editing. | [conditional-formatting.md](conditional-formatting.md), [validation.md](validation.md#the-data-validation-dialog) |
| `setRules(sheet, rules: Partial<SheetRules>)` | Replaces a sheet's conditional formatting rules, its data validation rules, or both, as a single undo step. | The rules cannot be edited. | [conditional-formatting.md](conditional-formatting.md), [validation.md](validation.md#the-data-validation-dialog) |
| `table(op: TableOp)` | Excel's Format as Table, Insert Table, Rename, Set Table Style, Delete Table and Convert to Range. | No table commands. | [tables.md](tables.md) |
| `spelling(req: SpellingRequest, signal?) => Promise<SpellingHit \| null>` | Excel's Spelling: the next misspelt word from the active cell on, or null when there is none. | No Spelling. | [editing.md](editing.md#spelling) |
| `learnWord(word) => Promise<void>` | Add to Dictionary in the Spelling dialog: the word is the user's own from then on. | No Add to Dictionary. | [editing.md](editing.md#spelling) |
| `calculation(signal?) => Promise<SheetCalculation>` | Excel's calculation options: the workbook's option and, in Manual, whether cells wait for a calculation (the status bar's Calculate), read with the sheets; a `calculation` event tells a change. With `calculate`, F9 and Shift+F9. | The workbook calculates automatically; no Calculate. | [calculation.md](calculation.md) |
| `setCalculation(mode: CalculationMode)` | Changes the option, which the workbook keeps; not a step of undo, as in Excel. Automatic calculates what waits. | The option cannot be changed. | [calculation.md](calculation.md) |
| `calculate(sheet?)` | Excel's Calculate Now (F9), or with `sheet` Calculate Sheet (Shift+F9): the waiting cells show their values, as `changes` and as a `changed` event; not a step of undo. | No F9, and Calculate does nothing. | [calculation.md](calculation.md) |
| `pivotTable(sheet, name, signal?) => Promise<SheetPivotTable \| null>` | A PivotTable's definition as xlcalc holds it, for the PivotTable Fields pane and the dialogs over a PivotTable: `SheetPivotTable`, `{ table, cache }`, xlcalc's `PivotTable` without its saved lines (`rowLines`, `columnLines`) and its `PivotCache` without the rows it saved (`records`); null when the sheet has no such PivotTable. Read again after `reload` or `sheets`. `./local` reads it from the session's layout. | No PivotTable Fields pane. | [pivot-tables.md](pivot-tables.md#the-pivottable-fields-pane) |
| `pivotCells(sheet, name, cells?, signal?) => Promise<SheetPivotCells \| null>` | What a PivotTable's cells show as it was last laid out, for the cell menu, the filter buttons and the dialogs: `SheetPivotCells`, `{ labels, formats, calculated, buttons, cells? }`. `labels` holds, per cache field on an axis, its items' labels in the PivotTable field's order (null for the others); `formats`, per value field, the code of its number format as Format Cells shows it (a built-in one's too), null without one; `calculated` the cache's calculated fields and items, each a `SheetPivotCalculated` `{ field, item?, name, formula }`, the formula in the workbook's locale with `=`; `buttons` the cells with Excel's filter button, each `SheetPivotButton` `{ cell, axis, field?, labels? }` (`PivotAxis` is `'rows' \| 'columns' \| 'pages'`; `field` the one its menu is about, Row Labels' and Column Labels' their axis's first; without it, on Σ Values' name or an axis of Σ Values alone, the button opens no menu; `labels` marks Row Labels and Column Labels, which stand for the fields of their axis without a button of their own; a source of its own sets it on those buttons, without it their funnel looks at `field` alone); `cells` what each cell asked for is, a `SheetPivotCell`, xlcalc's `PivotCell` `{ pivot, kind, axis?, field?, item?, value?, rowItems?, columnItems?, button? }` (`kind` one of `value`, `item`, `subtotal`, `grand`, `valueName`, `field`, `valuesField`, `pageItem`, `blank`), or null outside it. `./local` takes the cells and the buttons from xlcalc's `pivotCells`. | No filter buttons, and the cell menu has no PivotTable commands but Refresh and Field List. | [pivot-tables.md](pivot-tables.md#dialogs-over-a-pivottable) |
| `refreshConnections(names?: string[])` | Excel's Data > Refresh All (Ctrl+Alt+F5): the workbook's calls outside itself asked again, of the functions `names` (upper-case) or of every one, the changed cells as `changes` and as a `changed` event, and the answers still on their way as later `changed` events; not a step of undo, as in Excel. Without `names`, the workbook's PivotTables refreshed after the calls (xlcalc's `refreshPivots`), one step of undo. `./local` gives xlcalc's `refreshConnections` (0.68.0) when the host gives a resolver (`session.externals.resolve`), and has the method for every workbook: without a resolver it asks no calls, and refreshes the PivotTables the workbook has then ([pivot-tables.md](pivot-tables.md#refresh-and-refresh-all)). | No Refresh All. | [calculation.md](calculation.md#refresh-all) |
| `autoSum(sheet, cell, signal?, fn?: AutoSumFunction) => Promise<SheetAutoSum \| null>` | Excel's AutoSum (Alt+=): the range it offers at the cell and its `SUM`, or with `fn` (one of `autoSumFunctions`) the same range under that function; null when the source guesses nothing. The sheet passes `fn` only for a function other than Sum. | No AutoSum. | [editing.md](editing.md#autosum) |
| `workbookStatistics(sheet, signal?) => Promise<WorkbookStatistics>` | Excel's Workbook Statistics with the sheet active: xlcalc's `WorkbookStatistics`, `{ sheet: { end, cells, tables, formulas, notes, pivotTables, charts, images, formControls, objects, comments }, workbook: { sheets, ... } }`, a count the workbook does not hold being null. `./local` gives xlcalc's `getWorkbookStatistics` (0.67.0). | No Workbook Statistics. | [sheets.md](sheets.md#workbook-statistics) |
| `specialCells(sheet, range, kind: SheetSpecialCells, signal?) => Promise<string[]>` | Excel's Go To Special: the rectangles Excel selects over the range (`['B2:D2', 'B4']`), none when it finds no cells; a range of one cell stands for the used range. `./local` gives xlcalc's `getSpecialCells` (0.66.0), and the used range's last cell for `lastCell`. | No Go To Special. | [go-to-and-symbol.md](go-to-and-symbol.md#go-to-special) |

After `link`, `note`, `clear` and `setRules` succeed, the sheet re-reads the windows over what they changed: their outcome's `changes` carry values, not hyperlinks, notes or formatting. A source need not send a `repaint` for its own sheet, but `./local` does, for other sheets over the same source.

| Property | Type | Meaning |
| --- | --- | --- |
| `maxCells` | `number` | The maximum number of cells in one window, 20,000 by default. |
| `history` | `{ undo: number; redo: number }` | The number of steps `undo` and `redo` can take, for the toolbar buttons. |
| `autoSumFunctions` | `readonly AutoSumFunction[]` | The functions of Excel's AutoSum list that `autoSum` builds besides Sum; without it the toolbar's list offers Sum and More Functions… only. `./local` builds all four. |

### Windows and sheets

A window is a rectangular block of cells that the sheet reads from the source as it scrolls. `WindowRequest` is `{ sheet, row, rows, col, cols, filter? }`; under a display filter, `row` is a position among the visible rows.

`SheetWindow`:

| Field | Type | Meaning |
| --- | --- | --- |
| `row`, `col` | `number` | The window's top-left cell. |
| `text` | `string[][]` | Displayed text, rows × columns; an empty cell is `''`. |
| `values` | `CellValue[][]` | Values of the same cells, for totals and alignment. |
| `formulas` | `Record<string, string>` | Formulas by address, as displayed, without `=`. |
| `editText` | `Record<string, string>?` | The text each cell opens with for editing; a cell missing from it opens empty. Without it the component produces the text from the formula, otherwise from the value's `entryText` (`xlcalc/entry`) according to `numberFormats`. |
| `richText` | `Record<string, TextRun[]>?` | Text constants’ whole run fonts with UTF-16 start offsets into the value, by cell address. The cell editor edits plain text. |
| `colors` | `Record<string, string>` | The color from the number format's section, `#RRGGBB`. |
| `styleIds`, `styles` | `Record<string, number>`, `CellStyle[]` | Each cell's style by index into `styles`. |
| `numberFormats` | `Record<string, string>?` | The format code each cell is displayed with; a cell missing from it is General. |
| `widths` | `(number \| null)[]` | Column widths in xlcalc's units, `null` for the default. |
| `rowHeights` | `Record<number, number>` | Row heights in points. |
| `defaultRowHeight` | `number?` | In points. |
| `merges` | `string[]` | Merged ranges. |
| `tables` | `{ name; range; headerRow }[]?` | Tables, whose header and border are drawn. |
| `appearance` | `Record<string, ConditionalAppearance>?` | The cells' conditional formatting, as xlcalc calculates it. |
| `links` | `Record<string, { href?; location?; tooltip?; target? }>?` | Hyperlinks. |
| `notes` | `Record<string, { author?; text; shown? }>?` | Notes; one with `shown` is drawn all the time, in its box next to its cell ([links-notes.md](links-notes.md#notes-shown-all-the-time)). |
| `notice` | `string?` | A notice above the grid. |
| `drill` | `Record<string, true>?` | List mode: drill-down cells, underlined; a click or Enter emits `cellDrill`. An empty cell is never a drill-down. |

`SheetPending` is `{ pending: { elapsedMs } }`: the workbook is recalculating, and the sheet requests the window again.

`SheetInfo`:

| Field | Type | Meaning |
| --- | --- | --- |
| `name` | `string` | The sheet's name. |
| `maxRow`, `maxCol` | `number` | The extent of the data. |
| `freeze` | `{ rows; cols }?` | The workbook's frozen panes. |
| `hidden` | `boolean \| 'very'?` | Not shown on the tabs; `'very'` is also not offered for Unhide. |
| `locked` | `{ range; reason }[]?` | Ranges that cannot be edited, with the reason displayed. |
| `columns` | `{ title; align?; sortable? }[]?` | List mode: titles in place of column letters, aligned by `align` (the totals too); clicking a `sortable` title emits `sort`. |
| `rowNumbers` | `boolean?` | Row numbers on the left, shown by default; a list hides them while its titles stay. |
| `totals` | `(string \| null)[]?` | List mode: a totals row pinned to the bottom of the viewport, the displayed text for each of the sheet's columns. |
| `outline` | `SheetOutline?` | Excel's outline: `rows` and `columns` as `OutlineGroup[]` (`{ from, to, level, collapsed }`), `summaryBelow`, `summaryRight`. |
| `font` | `{ name; size }?` | The workbook's default font (its Normal style), in which a cell without a font of its own is drawn; `--xs-font` without it. `./local` gives xlcalc's `BookInput.font`, Calibri 11 without one, the font in which xlcalc measures widths and `####`. |
| `zoom` | `number?` | The sheet's saved zoom in percent (xlsx `zoomScale`), with which it opens; 100 without it. |
| `gridlines`, `headings` | `boolean?` | False hides the gridlines, or the row numbers and column letters, as Excel's View > Show does (xlsx `showGridLines`, `showRowColHeaders`); shown by default ([view.md](view.md#gridlines-and-headings)). |
| `tabColor` | `string?` | Excel's Tab Color, `#RRGGBB`: another tab is filled with it, the active one underlined in it ([sheets.md](sheets.md#tab-color)). |
| `autoFilter` | `{ range; criteria?: FilterCriteria }?` | Excel's AutoFilter outside a table, header row first (`A1:D20`): the filter buttons on its header row, the display filter over its rows below ([autofilter.md](autofilter.md)). It is the range the AutoFilter acts on: `./local` gives xlcalc's `getAutoFilterRange`, the stored `SheetInput.autoFilter` down to the last row of its current region, and sends `sheets` when an edit changes it. |
| `protection` | `SheetProtection?` | Excel's Protect Sheet: the sheet is protected, with what users may still do (xlcalc's `SheetProtection`, the boxes of Excel's dialog; `{}` is its default). A locked cell (`CellStyle.protection` in the window's `styles`) takes no edit and a hidden one's formula is not displayed ([protection.md](protection.md)). |
| `split` | `SheetSplit?` | Excel's split window (View > Split) of a sheet without frozen panes: the lines in the file's points, the top-left cell of the pane after them, the active pane. `./local` gives xlcalc's `SheetView.split` ([view.md](view.md#split)). |
| `pivots` | `SheetPivot[]?` | The sheet's PivotTables as last laid out, each `{ name, range, filters?, headers?, rowLabels?, values?, cache?, fields? }`: its name and its areas as ranges (the table without its Filters area, the Filters area, the rows above its values, the row labels, the values, which a PivotTable without value fields has too, as Excel's `DataBodyRange`), its pivot cache's id and the cache's fields Insert Slicer offers (`SheetPivotField`, `{ name, dates? }`, `dates` for a field of dates). `./local` gives them from xlcalc's `PivotLocation.areas` ([pivot-tables.md](pivot-tables.md#where-the-pivottables-are)). |
| `slicers` | `SheetSlicer[]?` | The sheet's slicers, drawn over the cells: xlcalc's `Slicer` (`name`, `cache`, `caption?`, `showCaption?`, `place?`, `columns?`, `rowHeight?` in EMU, `startItem?`, `locked?` (Excel's Locked), `positionLocked?` (Disable resizing and moving), `style?`) with its cache's `field`, `pivots` (the PivotTables it filters, `{ sheet, name }`), `pivotCache?`, `sort?`, `customListSort?`, `noData?`, `showMissing?` and `items` (`SheetSlicerItem`, `{ item, label, selected?: false, noData?: true }` in the slicer's order). `./local` gives them from the workbook's layout ([slicers.md](slicers.md#what-the-source-gives)). |
| `timelines` | `SheetTimeline[]?` | The sheet's timelines: xlcalc's `Timeline` (`name`, `cache`, `caption?`, `place?`, `level?`, `selectionLevel?`, `showHeader?`, `showSelectionLabel?`, `showLevel?`, `showScrollbar?`, `scrollPosition?`, `locked?`, `style?`) with its cache's `field`, `pivots`, `pivotCache`, `selection?` (`{ start, end }`, the dates chosen) and `bounds?` (the dates it spans). |

### Edits and outcomes

`CellEntry` is `{ sheet, cell, text: string | null }`. `EditOptions` is `{ accept?: true; inPlace?: true }`: `accept` writes a value that a validation rule rejected after the user chose to keep it, and `inPlace` indicates that the text was edited starting from the cell's own text (F2, a double click, the formula bar), so Excel's automatic percentage entry adds no `%`.

`EditOutcome` is one of:

- `{ ok: true; changes: CellUpdate[]; select?: { sheet; range } }`: `select` is where the selection goes after `paste`, `fill`, `undo` or `redo`.
- `{ ok: false; reason; message; code?; at?; correction?; alert? }`, where `reason` is `'conflict'` (the workbook changed elsewhere), `'refused'` (the cell is locked or the operation is not allowed), `'invalid'` (the formula does not parse; `at` is the position in the typed text, and `correction` is the formula Excel suggests instead in its "We found a typo" dialog, which the sheet offers to accept) or `'failed'` (anything else). `code` is the source's code for the reason, for a host that reacts to it rather than to the text: `memorySource` and `@xlcalc/vue/local` give xlcalc's codes of an outline command's refusal (`outline_deep`, `not_grouped`, `detail`), and `./local` the code of any structure operation xlcalc refuses. `protected`: a protected sheet does not allow it; `pivot`: a PivotTable's cells do not take it, or an operation on a PivotTable failed ([pivot-tables.md](pivot-tables.md#what-its-cells-take)); the sheet shows both as Excel's alert, with the message. `alert` (`SheetValidationAlert`) makes the sheet display Excel's validation alert.

`CellUpdate` is `{ sheet, cell, text, value, color?, formula?, editText?, numberFormat?, richText? }`; `formula`, `editText` and `numberFormat` are present only for edited cells. `richText` carries new run fonts, null clears them and omission leaves the runs unchanged. The `filterStored` message explains saved conditions or sorts the menu cannot reapply.

`SourceEvent`, sent to `subscribe`'s listener:

- `{ kind: 'changed'; changes: CellUpdate[] }`: the loaded windows are patched.
- `{ kind: 'reload'; message? }`: the sheets and windows are read again.
- `{ kind: 'repaint'; ranges: { sheet; range }[] }`: the windows that overlap the ranges are re-read in place.
- `{ kind: 'calculation'; calculation: SheetCalculation }`: the calculation option changed, or cells began or stopped waiting for a calculation; the status bar follows it.
- `{ kind: 'sheets' }`: the sheets' information changed without their cells (an AutoFilter's range after data typed under it): the sheets are read again, and the windows and the display filter's rows stay.

`CalculationMode` is `'automatic' | 'autoNoTable' | 'manual'` (Excel's Automatic, Automatic Except for Data Tables and Manual), and `SheetCalculation` is `{ mode: CalculationMode; pending: boolean }`.

`FormatPatch` is `{ range, style?: StylePatch | null, numberFormat?: NumberFormat | null }`; `style: null` removes the cells' own style. `LayoutChange` is `{ sheet, columns, width?, hidden?, fit? }` or `{ sheet, rows, height?, hidden?, fit? }`. `SheetOp` is xlcalc's `StructureOp` without its table operations, which go to `table`. `OutlineChange` is `{ op: 'group' | 'ungroup', sheet, rows | columns }`, `{ op: 'collapse' | 'expand', sheet, rows | columns, level }` or `{ op: 'showLevel', sheet, axis, level }`.

### Beside cell values: links, notes, names, rules, tables, spelling

Formulas in these types are written as the source displays formulas: in its locale, without `=`.

| Type | Shape |
| --- | --- |
| `ClearKind` | `'formats' \| 'all'` |
| `SheetLink` | `{ href?; location?; tooltip? }`: an address outside the workbook, a place in it (`'Sheet 2'!B12`, a defined name), or both, and the ScreenTip. |
| `SheetNote` | `{ author?; text; shown? }`: `shown`, the note is drawn all the time (Excel's Show/Hide Note). |
| `SheetName` | `{ name; ref; scope? }`: what the name refers to as a formula, and the sheet it is visible on (the workbook without `scope`). |
| `SheetDependent`, `SheetDependents` | `{ sheet; cell }`; `{ cells: SheetDependent[]; more: boolean }`, `more` when the source left some out. |
| `SheetRules` | `{ conditionalFormats: ConditionalFormat[]; validations: DataValidation[] }`, xlcalc's types, conditional formats in priority order. |
| `TableOp` | xlcalc's table operations of `StructureOp`: `addTable`, `renameTable`, `deleteTable`, `convertTable`. |
| `SpellingRequest` | `{ sheet; range?; after?; from?; ignore? }`: from the active cell `after` (at position `from` of its text, after Ignore Once on a word of it) on, by rows, wrapping around, within `range` or the entire sheet, skipping the words of Ignore All. Formulas, words in uppercase and words with digits are not checked, as Excel's defaults. |
| `SpellingHit` | `{ cell; word; at; suggestions }`: the word, its position in the cell's text, and corrections, best first. |
| `SpellChecker` | `{ check(word): boolean; suggest(word): string[]; add?(word): void }`: the host's dictionary (hunspell's, for example) and the user's own words, which `memorySource` and `./local` take as `spelling`. |

### Find, filter, validation

| Type | Shape |
| --- | --- |
| `FindRequest` | `{ sheet, query, range?, matchCase?, wholeCell?, lookIn?: 'formulas' \| 'values', byColumns?, after?, filter? }`. `query` accepts Excel's wildcards `*`, `?` and `~`. |
| `FindResult` | `{ hits: { row, col }[]; total }` |
| `ReplaceOutcome` | `EditOutcome & { replaced: number; refused?: { sheet, cell, message }[] }` |
| `SheetFilter` | `{ head: number; last?: number; cols?: Record<number, { values?: string[]; text?: string }>; sort?: { col; dir: 'asc' \| 'desc' } }`: rows 1 to `head` stay on top, the conditions and the sort apply to the rows after them up to `last` (an AutoFilter's last row; the sheet's end without it), and the rows below `last` follow in their order. |
| `RangeStats` | `{ cells, numbers, sum, min, max }` |
| `SheetAutoSum` | `{ range: string \| null; formula: string }`: the range AutoSum offers (the run of numbers above the cell, else to its left, up to a subtotal), null without numbers, and its formula as the source displays formulas, without `=` (`SUM(B2:B9)`, `СУММ(B2:B9)` in ru-RU, `SUM()` without a range). `./local` gives xlcalc's `getAutoSum` (xlcalc 0.59 and later), null with an older one. |
| `AutoSumFunction` | `'sum' \| 'average' \| 'count' \| 'max' \| 'min'`: the functions of Excel's AutoSum list, Count Numbers being `COUNT`. |
| `SheetSplit` | xlcalc's `SplitPanes`, `{ x?, y?, topLeft?, activePane? }`: a split window's vertical line `x` and horizontal line `y` in points from the window's left and top edges, headings counted in, at the view's zoom (at least one), the top-left cell of the pane after both lines, and the pane that holds the active cell (`topRight`, `bottomLeft`, `bottomRight`; the first without it). |
| `SheetSpecialCells` | xlcalc's `SpecialCells` (`{ type: 'blanks' }`, `{ type: 'constants' \| 'formulas'; values?: ('numbers' \| 'text' \| 'logicals' \| 'errors')[] }`, `{ type: 'visible' }`) or `{ type: 'lastCell' }`: what `specialCells` finds. |
| `SheetFunctionSignature` | xlcalc's `FunctionSignature` with `description?`, a one-line description of the function in the source's locale, for Insert Function. |
| `SheetValidation` | `{ list?: string[]; prompt?: { title?; text } }` |
| `SheetValidationAlert` | `{ severity: 'stop' \| 'warning' \| 'information'; title?; message; sheet; cell }` |

## Locales

The workbook's locale comes from the source (`SheetSource.locale`): `SheetView` takes it, and `SheetToolbar` and `FormatDialog` take the sheet's through `state.locale` (the toolbar the source's before the sheet reports one), so a host passes it to none of them; a `locale` prop overrides it on that component. A locale other than en-US, ru-RU today, is loaded once for every component when a workbook in it first appears: its module is a separate chunk, loaded as the component mounts. Until it arrives nothing is read or written as en-US in its place: a cell opens for editing with its displayed text, the Number Format box and Accounting's menu have no list, the formula bar's references and AutoComplete wait, Grouping and a PivotTable's filter dialogs open once it has come, and Value Field Settings keeps a value field's name when its function changes; only Increase and Decrease Decimal step at once, as their step does not depend on the locale. A module that fails to load leaves all this waiting, and the next component that asks for it, a sheet mounted again, tries again; `./local` fails to open the workbook with the import's error.

The main entry point and `./local` each load the same locale into their own copy of xlcalc. The main entry carries no engine: it bundles the engine-free `xlcalc/a1` and `xlcalc/text`, and `xlcalc/entry` in a chunk of its own, while `./local` calculates with the host's `xlcalc`, which it loads the locale into before the workbook opens. A host that imports xlcalc's locale module itself does so for its own copy; the main entry's is loaded by the component.

## Interface texts: `SheetMessages`

`enMessages` (the default) and `ruMessages` are complete sets. A host passes a set, or part of one, as `messages`; the keys and their arguments are declared in `src/contract/messages.ts`, those of the conditional formatting dialogs (`cf…`) in its `ConditionalMessages`, those of sheet protection (Excel's alert, Protect Sheet, Format Cells' Protection tab) in its `ProtectionMessages`, those of Insert PivotTable and the PivotTable Fields pane in its `PivotFieldsMessages`, those of slicers and timelines (their buttons, levels and labels, their menu and dialogs) in its `SlicerMessages`, and those of the dialogs and menus over a PivotTable in its `PivotMessages` (with `PivotCompare`, the comparisons of the filters, and `PivotOptionsTab`, PivotTable Options' tabs), all of which `SheetMessages` extends.

```ts
import { ruMessages } from '@xlcalc/vue'
const messages = { ...ruMessages, loading: 'Загружаю…' }
```

Two types name the arguments of the Symbol dialog's texts: `SymbolSubset`, the Subset list's Unicode blocks (`'basicLatin'`, `'latin1'`, `'cyrillic'`, `'currency'` and so on, as `symbolSubset` names them), and `SymbolSpecial`, the Special Characters tab's characters (`'emDash'`, `'copyright'` and so on, as `symbolSpecial` names them).

## `memorySource`

`memorySource(book: MemoryBook, options?: MemorySourceOptions): MemorySource` is a source over an in-memory workbook, for an example or a test. It has no engine: a formula's value is whatever the cell's `value` specifies. Find and Replace search a cell's formula, otherwise its value's `entryText` in en-US (`xlcalc/entry`, loaded on the first search).

| Type | Shape |
| --- | --- |
| `MemoryBook` | `{ sheets: MemorySheet[]; styles?: CellStyle[]; functions?: string[]; names?: SheetName[] }`; `functions` enables `functionNames`; `names` are kept as text (there is no engine to calculate them). |
| `MemorySheet` | `SheetInfo` without `maxRow`, `maxCol` and `outline`, plus `cells: Record<string, MemoryCell \| CellValue>`, `widths?` (keyed by `B`, `B:D` or `C:C`, in xlsx units, 0 hides), `heights?` (keyed by `5`, `5:9` or `5:5`, in points, 0 hides), `defaultRowHeight?`, `merges?`, `tables?`, `notice?`, `outline?: MemoryOutline`, `validations?: MemoryValidation[]`. |
| `MemoryOutline` | `{ rows?: Record<string, number>; columns?: Record<string, number>; collapsed?: string[]; summaryBelow?: boolean; summaryRight?: boolean }`: outline levels (1 to 7) by row, column or span, keyed as in `widths` and `heights` (`'3:9': 1`, `'C:E': 2`), the summary rows and columns marked collapsed (`'10'`, `'F'`), and where the summaries are (below and to the right by default). |
| `MemoryCell` | `{ value?, text?, formula?, style?, color?, numberFormat?, link?, note?, appearance?, drill? }`; `numberFormat` is the code the cell is displayed with (`0.0%`, `dd.mm.yyyy`), which the windows return as `numberFormats`, so a percentage or a date opens for editing as in Excel. |
| `MemoryValidation` | `{ range; list?: string[]; whole?: { min?; max? }; prompt?: { title?; text }; alert?: { severity?; title?; message? } }` |
| `MemorySourceOptions` | `{ delay?: number; maxCells?: number; spelling?: SpellChecker }`; `delay` makes every response take that many milliseconds; `spelling` enables `spelling` and `learnWord`. |

`memorySource` also has `clear`, `link`, `note`, `names` and `setNames` (a name is checked as Excel checks one); without an engine it has no `dependents`, `rules`, `setRules` or `table`.

`MemorySource` is a `SheetSource` with four extra methods for tests and examples: `failNext(...outcomes)` makes the next edits fail with these outcomes, `emit(event)` sends an event to the subscribers, `setCells(sheet, entries)` changes cells as another tab would, and `recompute(ms)` makes windows return `pending` for that long.

A workbook with styles, a formula, a note, a frozen header row, a list validation rule and the functions for Formula AutoComplete:

```ts
import { memorySource } from '@xlcalc/vue'

const source = memorySource(
  {
    styles: [{ font: { bold: true }, fill: { color: '#E8EEF8' } }, { alignment: { horizontal: 'right' } }],
    functions: ['SUM', 'AVERAGE', 'COUNT', 'IF'],
    sheets: [
      {
        name: 'Orders',
        freeze: { rows: 1, cols: 0 },
        widths: { A: 18, B: 12 },
        cells: {
          A1: { value: 'Client', style: 0 },
          B1: { value: 'Amount', style: 0 },
          C1: { value: 'Status', style: 0 },
          A2: 'Acme',
          B2: { value: 1250.5, text: '1,250.50', style: 1 },
          C2: { value: 'Open', note: { author: 'Ann', text: 'Due on Friday' } },
          A3: 'Total',
          B3: { value: 1250.5, text: '1,250.50', formula: 'SUM(B2:B2)', style: 1 },
        },
        validations: [{ range: 'C2:C100', list: ['Open', 'Paid', 'Cancelled'] }],
      },
    ],
  },
  { delay: 100 }, // every response takes 100 ms, to show the sheet waiting
)
```

In a test the extra methods simulate what a server would do:

```ts
import { memorySource } from '@xlcalc/vue'

const source = memorySource({ sheets: [{ name: 'Sheet1', cells: { A1: 1 } }] })
source.failNext({ ok: false, reason: 'conflict', message: 'The workbook changed elsewhere' })
console.log(await source.edit?.([{ sheet: 'Sheet1', cell: 'A1', text: '2' }])) // the conflict
console.log(await source.edit?.([{ sheet: 'Sheet1', cell: 'A1', text: '2' }])) // ok, with A1's change
source.setCells('Sheet1', { B1: '5' }) // subscribers receive it as `changed`
```

## `@xlcalc/vue/local`

A source over an xlcalc workbook calculated in the browser, plus reading and writing xlsx files. See [local.md](local.md).

### `localSource(input: BookInput, opts?: LocalSourceOptions): LocalSource`

The options, `LocalSourceOptions`:

| Option | Type | Meaning |
| --- | --- | --- |
| `calc` | `'pool' \| 'inline' \| Calc` | Where the workbook is calculated: in Web Workers (the default where `Worker` exists), on the page's main thread in slices (the default elsewhere), or by the host's calculator, which the source does not close. |
| `pool` | `CalcPoolOptions` | Options for the pool the source starts, such as `spawn` for a bundler that relocates the thread script. |
| `session` | `AsyncSessionOptions` | Options for the workbook's session; `{ cached, file }` from `openXlsx` keeps a file's stored values and tells `CELL` and `INFO` its name, `externals` answers calls outside the workbook ([local.md](local.md#calls-outside-the-workbook)). `unknownFunctions` is `'held'` unless given: a formula over a function xlcalc does not know keeps the value its file stores. |
| `maxCells` | `number` | The maximum number of cells in one window, 20,000 by default. |
| `notice` | `string` | A notice included in every window. |
| `spelling` | `SpellChecker` | The host's word checker; enables `spelling` and `learnWord`. |
| `regex` | `'pcreSyntax' \| 'pcreEngine'` | A level of `xlcalc/regex` (0.66.0) for match mode 3 of `XLOOKUP` and `XMATCH`, loaded as its own chunk and registered before the workbook is calculated; xlcalc keeps it for every calculation of the page. See [local.md](local.md#regular-expressions). |

```ts
import { localSource } from '@xlcalc/vue/local'

const source = localSource(
  { sheets: [{ name: 'Sheet1', cells: { A1: { value: 2 }, A2: { formula: 'A1*21' } } }] },
  { calc: 'inline', notice: 'A copy: changes are not saved' }, // calculated on the page's main thread, with a notice above the grid
)
await source.ready // the workbook is calculated
console.log(source.locale, await source.book())
await source.close() // when the sheet is removed, as in onUnmounted
```

`LocalSource` has every method of `SheetSource` (the type marks `copyText` as optional, but the source always has it; `spelling` and `learnWord` only with the `spelling` option, `refreshConnections` always: it asks the calls again only with `session.externals.resolve`, and refreshes the PivotTables the workbook has at the call), plus:

| Member | Type | Meaning |
| --- | --- | --- |
| `locale` | `string` | The workbook's locale tag (`SheetSource.locale`), which `SheetView`, `SheetToolbar` and `FormatDialog` take as theirs. |
| `dateSystem` | `1900 \| 1904?` | The workbook's date system (`SheetSource.dateSystem`): its `BookInput.dateSystem` when it has one, as a workbook in 1904 does. |
| `ready` | `Promise<void>` | Resolves when the workbook is calculated; rejects if it could not be opened. |
| `history` | `SessionHistory` | The steps `undo` and `redo` can take now. |
| `book()` | `Promise<BookInput>` | The workbook with all changes so far. |
| `snapshot()` | `Promise<BookSnapshot>` | The workbook and its values captured at one moment, as `writeXlsx` takes them. |
| `chartData(chart, resolve?)` | `Promise<XlsxChart>` | Resolves series from the source's current values. A host can supply `ChartValueReader['resolve']` for names and other custom references. |
| `setExternalBooks(books: ExternalBook[])` | `Promise<EditOutcome>` | The links to other workbooks with the values the host read from them (xlcalc 0.62.0): the workbook is calculated again in one step of undo, and typed text finds a new link by its file name. See [local.md](local.md#links-to-other-workbooks). |
| `close()` | `Promise<void>` | Closes the session, and the pool when the source started it. |

### Files

| Function | Returns | Meaning |
| --- | --- | --- |
| `openXlsx(data, opts?)` | `Promise<OpenedXlsx>` | Reads XLSX or XLSM and its cached formula values. Accepts `locale`, `limits` and `keep`. Pass `print: true` for `OpenedXlsxWithPrint`, including `print`, `printIssues` and `sheetDefaults`. |
| `openXlsb(data, opts?)` | `Promise<OpenedXlsx>` | Imports a binary Excel workbook with `locale` and `limits`. Pass `print: true` for `OpenedXlsxWithPrint`. Save the resulting workbook as XLSX. |
| `openXls(data, opts?)` | `Promise<OpenedXlsx>` | Imports an Excel 97–2003, Excel 5 or 95 workbook, or a BIFF2 to BIFF4 worksheet, with `locale` and `limits` (xlcalc 0.91.0). Pass `print: true` for `OpenedXlsxWithPrint`. Save the resulting workbook as XLSX. |
| `saveXlsx(source, opts?)` | `Promise<XlsxWritten>` | Calculates and writes the workbook. Use `mode: 'values'` to export values, or `over` with the original XLSX to preserve its unmodeled parts. `print` writes the supplied sheet settings. When saving over an original, `writeValues`, `limits` and `prefixes` are forwarded to xlcalc. |
| `layoutWorkbookPrint(source, print?, opts?)` | `Promise<PrintWorkbookLayout>` | Lays out visible worksheets, including print areas, repeated titles and end notes, from the current workbook and `WorkbookPrintOptions`. |
| `openXlsxDrawings(data, opts?)` | `Promise<XlsxDrawings>` | Reads drawing anchors and exposes the image loader. |
| `openXlsxCharts(data, opts?)` | `Promise<XlsxCharts>` | Reads chart frames, cached points, series, axes and styles. Use `source.chartData` to refresh worksheet references. |
| `groupIssues(issues: XlsxIssue[])` | `IssueGroup[]` | Issues grouped by kind, in order of first appearance, for a notice of what a file lost; xlcalc reports every loss of a PivotTable's (a part the model does not hold, PivotTables it could not read, a cache's source on a deleted sheet) under the one code `pivotTable`, so they make one group with the first one's message. |
| `openCsv(data: Blob \| ArrayBuffer \| Uint8Array \| string, opts?: ReadCsvOptions)` | `Promise<CsvRead>` (`{ book, issues, delimiter, encoding }`) | Reads a CSV file into a workbook of one sheet through xlcalc's `readCsv` (0.68.0), as Excel opens it in `opts.locale` (a tag whose module is loaded on demand, or a locale object; en-US by default): numbers, dates and percentages as typed there, fields split at its list separator unless `opts.delimiter` or a `sep=` line names another, the encoding found. Formulas stay text unless `opts.formulas` is true, a deliberate difference from Excel. A `File` names the sheet unless `opts.name` does. See [local.md](local.md#csv-files). |
| `saveCsv(source: LocalSource, opts?: WriteCsvOptions)` | `Promise<CsvWritten>` (`{ data, text, issues }`) | Writes one sheet (`opts.sheet`, the workbook's active one by default) through xlcalc's `writeCsv`, as Excel saves CSV UTF-8: values as displayed in the workbook's locale, its list separator, the byte order mark. In Manual it calculates first. |

`WorkbookFileData` is `Blob | ArrayBuffer | Uint8Array`. `OpenedXlsx` and `OpenedXlsxWithPrint` add `file?: BookFile` to the engine's reader results. `XlsxIssuesOptions` is `{ locale?: string | Locale }`: the language of the issue messages, English by default. `ReadCsvOptions`, `WriteCsvOptions`, `CsvRead` and `CsvWritten` are `xlcalc/csv`'s. `IssueGroup` is `{ code, count, sheets: string[], message }`, where `message` is the first issue's message.

## `@xlcalc/vue/remote` and `@xlcalc/vue/server`

A workbook on a server: `serveSource` serves a source to viewers over HTTP, and `remoteSource` connects the browser's sheet to it. See [remote.md](remote.md).

| Function | Returns | Meaning |
| --- | --- | --- |
| `serveSource(source: SheetSource, opts?: ServeOptions)` | `SourceServer` | Serves the source to every viewer of its workbook, as a handler of standard requests and responses. |
| `remoteSource(url: string, opts?: RemoteSourceOptions)` | `Promise<RemoteSource>` | Connects to a source served at `url` and resolves with the methods the server allows this viewer; rejects when the server cannot be reached or refuses. |

| Type | Member | Meaning |
| --- | --- | --- |
| `SourceAccess` | | `'read' \| 'write'`: `read` calls only the methods that do not change the workbook. |
| `ServeOptions` | `access?: SourceAccess \| ((req: Request) => SourceAccess \| Promise<SourceAccess>)` | What each request may do; `read` by default. |
| | `keepAliveMs?: number` | How often the event stream sends a comment so that proxies keep it open; 25,000 by default. |
| `SourceServer` | `handle(req: Request): Promise<Response>` | Answers `GET …/manifest`, `POST …/call`, `POST …/batch` (calls that read, answered line by line) and `GET …/events` (server-sent events) at the end of any path; anything else is 404. |
| | `close(message?: string): void` | Sends every viewer `reload` with the message and ends their streams; later requests get 410. The source stays open. |
| `RemoteSourceOptions` | `fetch?: typeof fetch` | The fetch to call the server with; the global one without it. |
| | `headers?: HeadersInit \| (() => HeadersInit)` | Headers of every request, the event stream's included, or a function called for each. |
| | `retryMs?: number` | The first wait before the event stream connects again after it broke, doubled up to 30 s; 1,000 by default. |
| `RemoteSource` | the methods of `SheetSource` the server allows | Calls to the server: a method that returns an `EditOutcome` fails as one (`refused` for 403), any other rejects with the server's message; calls that read in one turn go as one batch, a change alone; a call's signal stops it. `subscribe` is one event stream for all listeners, which sends `reload` when the workbook changed while no stream was open. |
| | `access: SourceAccess` | What the server allows this viewer. |
| | `locale?: string` | The workbook's locale, when the served source has one. |
| | `dateSystem?: 1900 \| 1904` | The workbook's date system, when the served source has one. |
| | `close(): void` | Stops the event stream; calls keep working. |

## CSS variables

`@xlcalc/vue/style.css` styles `.xs-sheet`, `.xs-toolbar` and the dialog with `--xs-*` variables, declared on `.xs-sheet`, `.xs-toolbar` and `.xs-fmt-back` (a `FormatDialog` placed by the host) themselves. A host restyles them, or switches them to a dark theme, by overriding the variables on those elements with a selector more specific than the package's, such as one scoped under its own class; a value set only on an ancestor does not reach them.

```css
/* A dark sheet, toolbar and Format Cells under the host's .dark */
.dark .xs-sheet,
.dark .xs-toolbar,
.dark .xs-fmt-back {
  --xs-bg: #1e1f22;
  --xs-fg: #e3e3e3;
  --xs-muted: #9aa0a6;
  --xs-grid: #3a3b3e;
  --xs-head-bg: #2b2c2f;
  --xs-head-fg: #b0b3b8;
  --xs-head-on-bg: #2d4a75;
  --xs-head-on-fg: #d3e3fd;
  --xs-bar-bg: #26272a;
  --xs-link: #8ab4f8;
  --xs-font-size: 13px;
}
```

| Variable | Default | What |
| --- | --- | --- |
| `--xs-bg`, `--xs-fg`, `--xs-muted` | `#ffffff`, `#1f2328`, `#6b7280` | Background, text, secondary text. |
| `--xs-font`, `--xs-font-size` | `system-ui, …`, `12.5px` | The interface font. |
| `--xs-grid` | `#e1e3e6` | Gridlines and interface borders. |
| `--xs-head-bg`, `--xs-head-fg` | `#f3f4f6`, `#5f6368` | Row numbers and column letters. |
| `--xs-head-on-bg`, `--xs-head-on-fg` | `#d3e3fd`, `#0b57d0` | Headers of selected rows and columns. |
| `--xs-accent`, `--xs-sel-tint` | `#1a73e8`, `rgb(26 115 232 / 0.12)` | The selection border and tint. |
| `--xs-on-accent` | `#ffffff` | Text on the accent color: a primary button, a list's highlighted item. |
| `--xs-link`, `--xs-note` | `#1558d6`, `#dc2626` | Hyperlinks, a note indicator. |
| `--xs-tab-text-dark`, `--xs-tab-text-light` | `#000000`, `#ffffff` | The text of a tab filled with its Tab Color: on a light color, on a dark one. |
| `--xs-flash`, `--xs-hit` | `rgb(250 204 21 / 0.85)`, `rgb(250 204 21 / 0.45)` | The flash after a jump, Find matches. |
| `--xs-freeze-line`, `--xs-border-auto` | `#9aa0a6`, `#000000` | The frozen panes line, a border with automatic color. |
| `--xs-split-bar` | `#c4c7cc` | The bars of a split window (View > Split). |
| `--xs-table-head-bg`, `--xs-table-line` | `#e8eef8`, `#8faadc` | Tables. |
| `--xs-locked`, `--xs-pending`, `--xs-error` | `#8b8f96`, `#8b8f96`, `#b42318` | Locked cells, pending edits, errors. |
| `--xs-bar-bg` | `#fafafa` | The formula bar, the toolbar and the Trace Precedents panel. |
| `--xs-message-bg`, `--xs-message-fg` | `#1f2328`, `#ffffff` | The message line. |
| `--xs-copy-line`, `--xs-fill-frame` | `#1a73e8`, `#5f6368` | The moving border of a copy, the fill handle's outline. |
| `--xs-slicer-frame`, `--xs-slicer-bg` | `#c4c7cc`, `var(--xs-bg)` | A slicer's or timeline's frame and background, their buttons' border ([slicers.md](slicers.md#how-they-are-drawn)). |
| `--xs-slicer-on`, `--xs-slicer-on-line`, `--xs-slicer-off` | `#dbe5f5`, `#8faadc`, `var(--xs-bg)` | A slicer's chosen item and its border, an item not chosen. |
| `--xs-slicer-nodata`, `--xs-slicer-on-nodata` | `#a0a4ab`, `#eef2f8` | The text of an item with no data, a chosen one's fill. |
| `--xs-slicer-on-period`, `--xs-slicer-off-period`, `--xs-timeline-tile` | `#7ea1d8`, `#eceef1`, `40px` | A timeline's chosen and other periods, and a period's width. |
| `--xs-trace`, `--xs-trace-error`, `--xs-trace-sheet` | `#1d4ed8`, `#d92d20`, `#1f2328` | Trace Dependents: arrows to dependents, from a cell with an error, to another sheet's icon. |
| `--xs-shadow-pop`, `--xs-shadow-menu`, `--xs-shadow-modal` | `0 2px 6px rgb(0 0 0 / 0.2)`, `0 6px 20px rgb(0 0 0 / 0.18)`, `0 10px 30px rgb(0 0 0 / 0.25)` | Shadows of a list, a tooltip or a box under a cell; of a menu, the filter funnel's list and the message line; of a dialog or an alert. |
| `--xs-backdrop` | `rgb(0 0 0 / 0.25)` | The dimmed page under a dialog or an alert. |
| `--xs-z-menu`, `--xs-z-modal`, `--xs-z-alert` | `40`, `50`, `55` | Stacking layers above the page: a menu or the filter funnel's list, a dialog, an alert (above a dialog). |
| `--xs-outline-bg`, `--xs-outline-line` | `var(--xs-bar-bg)`, `#8c8c8c` | The outline bars and brackets. |
| `--xs-outline-button`, `--xs-outline-tick` | `13px`, `5px` | The outline button size and the bracket tick length. |
| `--xs-outline-button-bg`, `--xs-outline-button-fg`, `--xs-outline-button-border` | `var(--xs-bg)`, `#3c4043`, `#9aa0a6` | The outline buttons. |
| `--xs-explain-w`, `--xs-explain-h` | `340px`, `45%` | The Trace Precedents panel: its width, and its height in a sheet under 600 px. |
| `--xs-pf-w`, `--xs-pf-h` | `300px`, `50%` | The PivotTable Fields pane next to the grid: its width, and its height in a sheet under 600 px. |
| `--xs-watch-w`, `--xs-watch-h` | `560px`, `200px` | The Watch Window's size when it opens (within the sheet's box); in a sheet under 600 px its height is at most 45 %. |
| `--xs-prompt-bg`, `--xs-prompt-fg`, `--xs-prompt-line` | `#ffffe1`, `#1f2328`, `#767676` | The data validation input message. |
| `--xs-alert-stop`, `--xs-alert-warning`, `--xs-alert-information` | `#d13438`, `#ffb900`, `#0f6cbd` | The validation alert's icons. |
| `--xs-tb-tool`, `--xs-tb-tool-h`, `--xs-tb-icon` | `32px`, `30px`, `18px` | The toolbar's buttons (their least width and their height) and icons, at about Excel's ribbon; on a touch screen every target is 44 × 44 px instead. Set on `.xs-toolbar`. |
| `--xs-tb-field-h`, `--xs-tb-text`, `--xs-tb-font-w`, `--xs-tb-size-w` | `28px`, `13px`, `150px`, `52px` | The toolbar's boxes (height, text size) and the widths of the Font and Font Size boxes. |
| `--xs-tb-label` | `12px` | With `rows: 2`, the text size of a large button's name under its icon (the button is as wide as the name's longer line); and of the samples under the Number Format list's items. |
| `--xs-tb-note-w` | `200px` | The widest a sample under a Number Format item is: a longer one ends in an ellipsis, so the list keeps its width. |
| `--xs-fl-line` | `#7a7a7a` | The border of lists under a cell: Formula AutoComplete and validation lists. |
