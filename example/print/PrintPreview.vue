<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch } from 'vue'
import type { BookSnapshot } from 'xlcalc'
import type { XlsxDrawings } from 'xlcalc/xlsx/print'
import { openXlsxDrawings, type LocalSource } from '../../src/local'
import type { SpaLang, SpaTexts } from '../spa-texts'
import { points, rectStyle } from './cells'
import { buildPrintPreview, MAX_PRINT_CELLS, MAX_PRINT_PAGES, PrintLimit, textRunStyle, type PreviewPage, type PrintDocument, type PrintScope } from './job'
import { printImages, type PrintImages } from './objects'

const props = defineProps<{
  source: LocalSource
  sheet?: string
  fileName: string
  document?: PrintDocument
  lang: SpaLang
  texts: SpaTexts
}>()
const emit = defineEmits<{ close: [] }>()
const modal = ref<HTMLDialogElement>()
const scroller = ref<HTMLElement>()
const scope = ref<PrintScope>('active')
const snapshot = shallowRef<BookSnapshot>()
const pages = shallowRef<PreviewPage[]>([])
const busy = ref(true)
const skipped = ref(false)
const error = ref('')
const width = ref(0)

let observer: ResizeObserver | undefined
let drawings: XlsxDrawings | undefined
let images: PrintImages | undefined
let drawingError = false
let pending: AbortController | undefined
let disposed = false

const pageWidth = computed(() => pages.value.reduce((largest, page) => Math.max(largest, page.layout.paper.width), 1))
const scale = computed(() => Math.min(1, Math.max(1, width.value - 32) / (pageWidth.value * 4 / 3)))
const paperName = ({ width, height }: { width: number; height: number }) =>
  `spa_${Math.round(width * 1000)}_${Math.round(height * 1000)}`
const pageRules = computed(() => [...new Set(pages.value.map(({ layout: { paper } }) =>
  `@page ${paperName(paper)} { size: ${points(paper.width)} ${points(paper.height)}; margin: 0; }`,
))].join('\n'))

function message(reason: unknown): string {
  const path = reason instanceof Error && 'path' in reason ? reason.path : undefined
  if (reason instanceof PrintLimit || path === 'target.maxPages' || path === 'options.maxPages') {
    const cells = props.texts.count(MAX_PRINT_CELLS)
    const pageCount = props.texts.count(MAX_PRINT_PAGES)
    return props.lang === 'ru' ? `В одном задании помещается до ${pageCount} страниц и ${cells} ячеек.`
      : `A job can contain up to ${pageCount} pages and ${cells} cells.`
  }
  return reason instanceof Error ? reason.message : String(reason)
}

async function refresh(): Promise<void> {
  if (!snapshot.value) return
  pending?.abort()
  const request = new AbortController()
  pending = request
  busy.value = true
  error.value = ''
  skipped.value = false
  pages.value = []
  try {
    const result = await buildPrintPreview(snapshot.value, scope.value, props.sheet, props.fileName, props.lang, request.signal, {
      document: props.document, drawings, images, drawingError,
    })
    if (request.signal.aborted) return
    skipped.value = result.skipped
    pages.value = result.pages
    if (scroller.value) scroller.value.scrollTop = 0
  } catch (reason) {
    if (!request.signal.aborted) error.value = message(reason)
  } finally {
    if (!request.signal.aborted) busy.value = false
  }
}
watch(scope, () => void refresh())

let inPrintFlow = false
function beforePrint(): void {
  const dialog = modal.value
  if (!dialog?.matches(':modal')) return
  // Chromium applies named paper sizes only when the sheets are part of the normal pagination flow.
  dialog.close()
  dialog.open = true
  inPrintFlow = true
}
function afterPrint(): void {
  if (!inPrintFlow || !modal.value) return
  modal.value.open = false
  modal.value.showModal()
  inPrintFlow = false
}
function close(): void {
  modal.value?.close()
  emit('close')
}

onMounted(async () => {
  modal.value?.showModal()
  window.addEventListener('beforeprint', beforePrint)
  window.addEventListener('afterprint', afterPrint)
  if (scroller.value) {
    width.value = scroller.value.clientWidth
    observer = new ResizeObserver(() => { width.value = scroller.value?.clientWidth ?? 0 })
    observer.observe(scroller.value)
  }
  try {
    const original = props.document?.original
    const [saved, drawn] = await Promise.all([
      props.source.snapshot(),
      original ? openXlsxDrawings(original).catch(() => { drawingError = true }) : undefined,
    ])
    if (disposed) return
    if (drawn) {
      drawings = drawn
      images = printImages(drawn)
    }
    snapshot.value = saved
    await refresh()
  } catch (reason) {
    if (disposed) return
    error.value = message(reason)
    busy.value = false
  }
})

onBeforeUnmount(() => {
  disposed = true
  pending?.abort()
  window.removeEventListener('beforeprint', beforePrint)
  window.removeEventListener('afterprint', afterPrint)
  observer?.disconnect()
  images?.close()
})

function printPages(): void {
  if (!busy.value && pages.value.length) window.print()
}
</script>

<template>
  <dialog ref="modal" class="spa-print" aria-labelledby="spa-print-title" @cancel.prevent="close" @dragover.stop.prevent @drop.stop.prevent>
    <component :is="'style'">{{ pageRules }}</component>
    <header class="spa-print-toolbar">
      <h2 id="spa-print-title">{{ texts.print }}</h2>
      <select v-model="scope" class="spa-select" :aria-label="texts.printScope" data-print-scope>
        <option value="active">{{ texts.printActive }}</option>
        <option value="workbook">{{ texts.printWorkbook }}</option>
      </select>
      <span v-if="pages.length" class="spa-print-count" role="status">{{ texts.printPages(pages.length) }}</span>
      <button type="button" class="spa-btn spa-primary" :disabled="busy || !pages.length" data-print-submit @click="printPages">{{ texts.print }}</button>
      <button type="button" class="spa-btn" autofocus @click="close">{{ texts.close }}</button>
    </header>
    <p v-if="skipped" class="spa-print-notice" role="status">{{ texts.printSkipped }}</p>
    <div ref="scroller" class="spa-print-scroll">
      <p v-if="busy" class="spa-print-state" role="status">{{ texts.printLoading }}</p>
      <p v-else-if="error" class="spa-print-state" role="alert">{{ texts.printFailed(error) }}</p>
      <p v-else-if="!pages.length" class="spa-print-state">{{ texts.printEmpty }}</p>
      <article
        v-for="page in pages" :key="page.layout.position" class="spa-print-sheet"
        :style="{
          width: points(page.layout.paper.width), height: points(page.layout.paper.height), page: paperName(page.layout.paper),
          '--spa-print-zoom': scale, '--xs-font-size': points((snapshot?.book.font?.size ?? 11) * page.layout.scale),
          '--xs-font': snapshot?.book.font?.name ? JSON.stringify(snapshot.book.font.name) + ', Arial, sans-serif' : 'Calibri, Arial, sans-serif',
          '--spa-print-filter': page.blackAndWhite ? 'grayscale(1)' : 'none',
        }"
        :data-print-page="page.layout.position" :aria-label="page.layout.sheet"
      >
        <div class="spa-print-body" :style="rectStyle(page.layout.body)">
          <div
            v-for="(region, index) in page.regions" :key="index" class="spa-print-region"
            :style="rectStyle({ ...region.target, x: region.target.x - page.layout.body.x, y: region.target.y - page.layout.body.y })"
          >
            <div v-for="cell in region.cells" :key="cell.key" class="spa-print-cell" :style="cell.box">
              <span :style="cell.ink">
                <template v-if="cell.runs">
                  <span v-for="(run, i) in cell.runs" :key="i" :style="run.style">{{ run.text }}</span>
                </template>
                <template v-else>{{ cell.text }}</template>
              </span>
            </div>
          </div>
          <div
            v-for="(object, index) in page.objects" :key="index" class="spa-print-object"
            :style="rectStyle({ ...object.clip, x: object.clip.x - page.layout.body.x, y: object.clip.y - page.layout.body.y })"
          >
            <div v-if="object.kind === 'picture'" class="spa-print-picture" :style="object.style">
              <img :src="object.url" :alt="object.alt" :style="object.imageStyle" />
            </div>
            <div v-else class="spa-print-note" :style="object.style">{{ object.text }}</div>
          </div>
        </div>
        <template v-for="(band, index) in [page.header, page.footer]" :key="index">
          <div v-if="band" class="spa-print-band" :class="{ 'spa-print-footer': index === 1 }" :style="rectStyle(band.layout.bounds)">
            <div v-for="side in (['left', 'center', 'right'] as const)" :key="side" :style="{ textAlign: side }">
              <template v-for="(run, i) in band.sections[side]" :key="i">
                <span v-if="'text' in run" :style="textRunStyle(run.style, band.layout.scale)">{{ run.text }}</span>
              </template>
            </div>
          </div>
        </template>
        <template v-for="(line, i) in page.layout.noteLines" :key="i">
          <div v-if="line.label" class="spa-print-note-line" :style="rectStyle(line.label.bounds)">{{ line.label.text }}</div>
          <div class="spa-print-note-line" :style="rectStyle(line.bounds)">{{ line.text }}</div>
        </template>
      </article>
    </div>
  </dialog>
</template>

<style src="./print.css"></style>
