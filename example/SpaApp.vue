<script setup lang="ts">
// An Excel-like app in the browser over the local source: a new workbook in a chosen language, an XLSX, XLSB or XLS file opened from the
// file picker or dropped on the page (in the interface's language when the file specifies none, on its saved active sheet),
// the formatting toolbar over the sheet with Excel's Format Cells dialog, Save as under the workbook's name, what the file
// lost, a status bar (reading, calculating, ready) and the workbook's settings. The workbook is calculated in a Web Worker; nothing is sent anywhere.
import { computed, defineAsyncComponent, onBeforeUnmount, onMounted, ref, shallowRef, watchEffect } from 'vue'
import type { BookFile, BookInput } from 'xlcalc'
import { quoteSheetIfNeeded } from 'xlcalc/text'
import { nameKey } from 'xlcalc/a1'
import type { XlsxCached } from 'xlcalc/xlsx'
import { SheetToolbar, SheetView, enMessages, ruMessages, type SheetViewApi, type SheetViewState } from '../src'
import { localSource, type LocalSource } from '../src/local'
import SpaDialog from './SpaDialog.vue'
import SpaLosses from './SpaLosses.vue'
import { download, emptyBook, timed } from './spa-book'
import { IconNew, IconOpen, IconPrint, IconSave, IconSettings } from './spa-icons'
import { bookLocaleOf, firstShownSheet, localeOfLang, lossesOf, type LossKind } from './spa-open'
import { readInThread, writeInThread } from './spa-files'
import type { PrintDocument } from './print/job'
import { BOOK_LOCALES, pickLang, TEXTS, type BookLocale, type SpaLang } from './spa-texts'

const PrintPreview = defineAsyncComponent(() => import('./print/PrintPreview.vue'))
const params = new URLSearchParams(location.search)
const lang = ref<SpaLang>(pickLang(params.get('lang')))
const t = computed(() => TEXTS[lang.value])
const messages = computed(() => (lang.value === 'ru' ? ruMessages : enMessages))
watchEffect(() => (document.documentElement.lang = lang.value))

/** The open workbook: its source, a key that mounts the sheet anew for each workbook, what its file lost and the sheet it opens on. */
interface Opened {
  source: LocalSource
  key: number
  lost: LossKind[]
  focus: { ref: string } | null
  file?: BookFile
  printDocument?: PrintDocument
}
const book = shallowRef<Opened | null>(null)
const name = ref('')
const state = ref<SheetViewState | null>(null)
/** The sheet the toolbar formats, undoes and redoes through, as the sheet's own keys do. */
const sheet = shallowRef<SheetViewApi | null>(null)
/** The toolbar's lines: `?rows=2` lays it out as Excel's ribbon, as an app with tabs does. */
const toolbarRows = Number(params.get('rows')) || 1
const lostShown = ref(true)
let keys = 0
let created = 0

// ── the status bar: reading a file, calculating its workbook, ready, or calculating while a change is pending ──
const reading = ref(false)
const opening = ref(false)
const saving = ref(false)
const out = ref(0)
const lastRead = ref(0)
const lastOpen = ref(0)
const lastChange = ref(0)
const lastSave = ref(0)
const note = ref('')
let noteTimer: ReturnType<typeof setTimeout> | null = null
function say(text: string): void {
  if (noteTimer) clearTimeout(noteTimer)
  note.value = text
  noteTimer = setTimeout(() => (note.value = ''), 8000)
}
const busy = computed(() => reading.value || opening.value || out.value > 0)
const status = computed(() => {
  const x = t.value
  return saving.value ? x.saving : reading.value ? x.reading : opening.value ? x.computing : out.value > 0 ? x.busy : x.ready
})
const errorText = (e: unknown) => (e instanceof Error ? e.message : String(e))

/**
 * The cells one change may write with a value or a formula: copying a cell over an entire column (1,048,576 cells, seconds
 * and hundreds of megabytes in the worker thread) is rejected at once instead. Excel has no such limit; the library's is off by default.
 */
const WRITES_MAX = 100_000

interface OpenOptions {
  lost?: LossKind[]
  since?: number
  sheet?: string
  cached?: XlsxCached
  file?: BookFile
  printDocument?: Opened['printDocument']
}

/**
 * Opens a workbook on a sheet: a new source with its changes timed, the old one closed; `since` is when the opening began.
 * `cached`, the values a file stores, opens a circular reference with those values kept, as Excel opens the file.
 */
function start(input: BookInput, bookName: string, options: OpenOptions = {}): void {
  const { cached, file, lost = [], printDocument, sheet, since = performance.now() } = options
  const previous = book.value?.source
  const source = timed(
    localSource(input, { session: { ...(cached ? { cached } : {}), ...(file ? { file } : {}), limits: { writes: WRITES_MAX } } }),
    () => out.value++,
    (ms) => {
      out.value--
      lastChange.value = ms
    },
  )
  book.value = { source, key: ++keys, lost, file, printDocument, focus: sheet === undefined ? null : { ref: quoteSheetIfNeeded(sheet) } }
  name.value = bookName
  lostShown.value = true
  state.value = null
  lastChange.value = 0
  opening.value = true
  const mine = () => book.value?.source === source
  source.ready
    .then(
      () => {
        if (!mine()) return
        lastOpen.value = performance.now() - since
      },
      (e: unknown) => mine() && say(t.value.openFailed(errorText(e))),
    )
    .finally(() => mine() && (opening.value = false))
  void previous?.close()
}
start(emptyBook(localeOfLang(lang.value)), t.value.defaultName(++created))

// ── New ──
const newOpen = ref(false)
const newLocale = ref<BookLocale>(localeOfLang(lang.value))
function create(): void {
  newOpen.value = false
  start(emptyBook(newLocale.value), t.value.defaultName(++created))
}

// ── Open: the file picker or a file dropped on the page ──
const picker = ref<HTMLInputElement | null>(null)
async function openFile(file: File): Promise<void> {
  const since = performance.now()
  reading.value = true
  try {
    // read in a separate thread; what the file lost, in the interface's language
    const read = await readInThread(file, localeOfLang(lang.value))
    lastRead.value = performance.now() - since
    const locale = bookLocaleOf(read.book.locale, lang.value)
    const original = /\.xls[xm]$/i.test(file.name) ? file : undefined
    const printDocument = read.printData && { ...read.printData, original }
    const issues = printDocument ? read.issues.filter((issue) => issue.code !== 'print'
      && !(issue.code === 'name' && /^_xlnm\.print_(area|titles)$/i.test(issue.name ?? ''))) : read.issues
    start({ ...read.book, locale }, file.name.replace(/\.xls[bxm]?$/i, ''), {
      lost: lossesOf(issues), since, sheet: firstShownSheet(read.book), cached: read.cached, file: read.file, printDocument,
    })
  } catch (e) {
    say(t.value.openFailed(errorText(e)))
  } finally {
    reading.value = false
  }
}
function onPick(e: Event): void {
  const input = e.target as HTMLInputElement
  const file = input.files?.[0]
  input.value = ''
  if (file) void openFile(file)
}
const dragging = ref(false)
function onDragOver(e: DragEvent): void {
  if (!e.dataTransfer?.types.includes('Files')) return
  e.preventDefault()
  dragging.value = true
}
function onDragLeave(e: DragEvent): void {
  if (!e.relatedTarget) dragging.value = false
}
function onDrop(e: DragEvent): void {
  if (!e.dataTransfer?.types.includes('Files')) return
  e.preventDefault()
  dragging.value = false
  const file = e.dataTransfer.files[0]
  if (file) void openFile(file)
}

// ── Save as: the workbook with its values (saveXlsx of ./local, written in the file thread), downloaded under its name ──
async function saveAs(): Promise<void> {
  const b = book.value
  if (!b) return
  saving.value = true
  const since = performance.now()
  try {
    const snapshot = await b.source.snapshot()
    // Excel saves the sheet on screen as the active one, and opens the file on it
    const sheet = state.value?.sheet
    const names = new Set(snapshot.book.sheets.map((entry) => nameKey(entry.name)))
    const print = b.printDocument?.print.filter((entry) => names.has(nameKey(entry.sheet)))
    const data = await writeInThread(sheet ? { ...snapshot, book: { ...snapshot.book, activeSheet: sheet } } : snapshot, print)
    download(data, `${name.value.trim().replace(/\.xlsx$/i, '') || t.value.defaultName(created)}.xlsx`)
    lastSave.value = performance.now() - since
  } catch (e) {
    say(t.value.saveFailed(errorText(e)))
  } finally {
    saving.value = false
  }
}

// ── the workbook's settings: its language (the workbook reopens in it, on the same sheet) and the interface's ──
const settingsOpen = ref(false)
const draftLocale = ref<BookLocale>('en-US')
const draftLang = ref<SpaLang>(lang.value)
function openSettings(): void {
  draftLocale.value = (book.value?.source.locale as BookLocale | undefined) ?? localeOfLang(lang.value)
  draftLang.value = lang.value
  settingsOpen.value = true
}
async function applySettings(): Promise<void> {
  settingsOpen.value = false
  lang.value = draftLang.value
  const b = book.value
  if (!b || draftLocale.value === b.source.locale) return
  try {
    const input = await b.source.book()
    start({ ...input, locale: draftLocale.value }, name.value, {
      lost: b.lost, sheet: state.value?.sheet, file: b.file, printDocument: b.printDocument,
    })
  } catch (e) {
    say(t.value.openFailed(errorText(e)))
  }
}

const printOpen = ref(false)
const canPrint = computed(() => !!book.value && !busy.value && !saving.value && !newOpen.value && !settingsOpen.value)
function printPreview(): void {
  if (canPrint.value) printOpen.value = true
}
function printShortcut(event: KeyboardEvent): void {
  if ((!event.ctrlKey && !event.metaKey) || event.altKey || event.shiftKey || event.key.toLowerCase() !== 'p') return
  if (!canPrint.value && !printOpen.value) return
  event.preventDefault()
  if (!printOpen.value) printPreview()
}
onMounted(() => window.addEventListener('keydown', printShortcut, true))
onBeforeUnmount(() => window.removeEventListener('keydown', printShortcut, true))

// ── focus returns to the grid after the toolbar's number format list took it ──
function refocus(): void {
  if (!window.matchMedia?.('(pointer: coarse)').matches) document.querySelector<HTMLElement>('.xs-scroller')?.focus({ preventScroll: true })
}

// The browser check reads the timings and the workbook through this.
;(window as unknown as { __spa: unknown }).__spa = {
  timings: () => ({ read: lastRead.value, open: lastOpen.value, change: lastChange.value, save: lastSave.value }),
  book: () => book.value?.source.book(),
  status: () => status.value,
}
onBeforeUnmount(() => void book.value?.source.close())
</script>

<template>
  <div :class="['spa', { 'spa-dragging': dragging }]" @dragover="onDragOver" @dragleave="onDragLeave" @drop="onDrop">
    <header class="spa-top">
      <span class="spa-mark" aria-hidden="true">xlcalc</span>
      <button type="button" class="spa-btn" data-spa="new" :title="t.newBook" :aria-label="t.newBook" @click="newOpen = true">
        <IconNew />
        <span class="spa-label">{{ t.newBook }}</span>
      </button>
      <button type="button" class="spa-btn" data-spa="open" :title="t.open" :aria-label="t.open" @click="picker?.click()">
        <IconOpen />
        <span class="spa-label">{{ t.open }}</span>
      </button>
      <input ref="picker" class="spa-file" type="file" accept=".xlsx,.xlsm,.xlsb,.xls,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet,application/vnd.ms-excel.sheet.macroEnabled.12" tabindex="-1" data-spa-file @change="onPick" />
      <button type="button" class="spa-btn" data-spa="save" :title="t.saveAs" :aria-label="t.saveAs" :disabled="!book || saving" @click="saveAs">
        <IconSave />
        <span class="spa-label">{{ t.saveAs }}</span>
      </button>
      <button type="button" class="spa-btn" data-spa="print" :title="t.print" :aria-label="t.print" :disabled="!canPrint" @click="printPreview">
        <IconPrint />
        <span class="spa-label">{{ t.print }}</span>
      </button>
      <label class="spa-name" :title="t.bookName">
        <input v-model="name" class="spa-name-input" :size="Math.min(60, Math.max(12, name.length + 1))" data-spa-name :aria-label="t.bookName" spellcheck="false" autocomplete="off" />
        <span class="spa-ext">.xlsx</span>
      </label>
      <button type="button" class="spa-btn" data-spa="settings" :title="t.settings" :aria-label="t.settings" @click="openSettings">
        <IconSettings />
        <span class="spa-label">{{ t.settings }}</span>
      </button>
    </header>
    <SpaLosses v-if="book && book.lost.length && lostShown" :key="book.key" :kinds="book.lost" :t="t" @close="lostShown = false" />
    <SheetToolbar
      v-if="book"
      :source="book.source"
      :state="state"
      :messages="messages"
      :sheet="sheet"
      :rows="toolbarRows"
      @done="refocus"
    />
    <SheetView
      v-if="book"
      :key="book.key"
      :ref="(el) => (sheet = el as SheetViewApi | null)"
      class="spa-sheet"
      :source="book.source"
      :messages="messages"
      :focus="book.focus"
      @state="state = $event"
    />
    <footer class="spa-status">
      <span :class="['spa-state', { 'spa-busy': busy || saving }]" role="status" data-spa-status>{{ status }}</span>
      <span v-if="note" class="spa-note" data-spa-note>{{ note }}</span>
      <span class="spa-meta">
        {{ book?.source.locale }}<template v-if="lastOpen"> · {{ t.opened(lastOpen) }}</template><template v-if="lastChange"> · {{ t.edited(lastChange) }}</template>
      </span>
    </footer>
    <div v-if="dragging" class="spa-drop" aria-hidden="true">{{ t.dropHere }}</div>

    <PrintPreview
      v-if="printOpen && book"
      :source="book.source"
      :sheet="state?.sheet"
      :file-name="name + '.xlsx'"
      :document="book.printDocument"
      :lang="lang"
      :texts="t"
      @close="printOpen = false"
    />
    <SpaDialog v-if="newOpen" :title="t.newTitle" @close="newOpen = false">
      <fieldset class="spa-field">
        <legend>{{ t.bookLocale }}</legend>
        <label v-for="l in BOOK_LOCALES" :key="l" class="spa-choice">
          <input v-model="newLocale" type="radio" name="spa-new-locale" :value="l" :data-spa-locale="l" />
          {{ t.localeName[l] }}
        </label>
      </fieldset>
      <template #foot>
        <button type="button" class="spa-btn" @click="newOpen = false">{{ t.cancel }}</button>
        <button type="submit" class="spa-btn spa-primary" data-spa="create" @click="create">{{ t.create }}</button>
      </template>
    </SpaDialog>

    <SpaDialog v-if="settingsOpen" :title="t.settings" @close="settingsOpen = false">
      <label class="spa-field">
        <span>{{ t.bookLocale }}</span>
        <select v-model="draftLocale" class="spa-select" data-spa-book-locale>
          <option v-for="l in BOOK_LOCALES" :key="l" :value="l">{{ t.localeName[l] }}</option>
        </select>
        <small class="spa-hint">{{ t.bookLocaleHint }}</small>
      </label>
      <label class="spa-field">
        <span>{{ t.uiLang }}</span>
        <select v-model="draftLang" class="spa-select" data-spa-ui-lang>
          <option v-for="l in ['ru', 'en'] as SpaLang[]" :key="l" :value="l">{{ t.langName[l] }}</option>
        </select>
      </label>
      <template #foot>
        <button type="button" class="spa-btn" @click="settingsOpen = false">{{ t.cancel }}</button>
        <button type="submit" class="spa-btn spa-primary" data-spa="apply" @click="applySettings">{{ t.apply }}</button>
      </template>
    </SpaDialog>
  </div>
</template>

<style src="./spa.css"></style>
