import { viewportOf, type BookSnapshot } from 'xlcalc'
import { nameKey, rangeAddress } from 'xlcalc/a1'
import {
  formatPrintHeaderFooter, layoutPrintWorkbook, printDrawingBounds, printPaperSize, printSheetGeometry,
  type PrintAxisGeometry, type PrintHeaderFooterContext, type PrintHeaderFooterSections, type PrintPageBand, type PrintWorkbookPage,
  type PrintWorkbookSheet, type XlsxDrawings,
} from 'xlcalc/xlsx/print'
import { fontCss, decorationCss } from '../../src/core/cell-style'
import type { FilePrintData } from '../spa-files'
import type { SpaLang } from '../spa-texts'
import { HEADINGS, paintRegions, points, type PageRegion } from './cells'
import { paintObjects, type PageObject, type PrintImages } from './objects'

export type PrintDocument = FilePrintData & { original?: File }
export type PrintScope = 'active' | 'workbook'

export interface PreviewPage {
  layout: PrintWorkbookPage
  regions: PageRegion[]
  objects: PageObject[]
  header?: PageBand
  footer?: PageBand
  blackAndWhite: boolean
}

interface PageBand {
  layout: PrintPageBand
  sections: PrintHeaderFooterSections
}

export const MAX_PRINT_PAGES = 250
export const MAX_PRINT_CELLS = 200_000

export class PrintLimit extends Error {}

function endLine(axis: PrintAxisGeometry, point: number): number {
  let lo = 1
  let hi = axis.count
  while (lo < hi) {
    const mid = (lo + hi) >>> 1
    if (axis.edge(mid + 1) < point) lo = mid + 1
    else hi = mid
  }
  return lo
}

function sheetJobs(
  snapshot: BookSnapshot, sheets: BookSnapshot['book']['sheets'], lang: SpaLang, document?: PrintDocument, drawings?: XlsxDrawings,
): PrintWorkbookSheet[] {
  const formats = new Map(document?.print.map((entry) => [nameKey(entry.sheet), entry]))
  const defaults = new Map(document?.sheetDefaults.map(({ sheet, ...rest }) => [nameKey(sheet), rest]))
  const fallback = printPaperSize({ paperSize: lang === 'ru' ? 9 : 1 })!
  const noteLabels = lang === 'ru' ? { address: 'Ячейка:', body: 'Примечание:' } : undefined
  return sheets.map((sheet) => {
    const settings = { ...formats.get(nameKey(sheet.name)), sheet: sheet.name }
    const geometry = printSheetGeometry(sheet, { ...defaults.get(nameKey(sheet.name)), font: snapshot.book.font })
    const used = viewportOf(snapshot, sheet.name, 'A1').usedRange
    let bottom = used.rows
    let right = used.columns
    for (const drawing of drawings?.drawings ?? []) {
      if (drawing.sheet !== sheet.name || drawing.hidden || !drawing.printable || drawing.kind !== 'picture' || settings.setup?.draft) continue
      const bounds = printDrawingBounds(drawing.anchor, geometry)
      if (bounds) {
        bottom = Math.max(bottom, endLine(geometry.rows, bounds.y + bounds.height))
        right = Math.max(right, endLine(geometry.columns, bounds.x + bounds.width))
      }
    }
    if (bottom && right) geometry.usedRange = rangeAddress({ top: 1, left: 1, bottom, right })
    const paper = printPaperSize(settings.setup, fallback)!
    const notes = { cells: sheet.cells, font: snapshot.book.font, labels: noteLabels }
    return { settings, geometry, target: { ...paper, headings: HEADINGS, maxPages: MAX_PRINT_PAGES }, notes }
  })
}

export function textRunStyle(style: Extract<PrintHeaderFooterSections['left'][number], { text: string }>['style'], scale: number): Record<string, string> {
  const { color, script, ...font } = style
  return {
    ...fontCss({ font }, typeof color === 'string' ? color : undefined),
    ...decorationCss({ font }, false),
    fontSize: points((font.size ?? 11) * scale),
    ...(script ? { verticalAlign: script === 'superscript' ? 'super' : 'sub' } : {}),
  }
}

function pageBand(band: PrintPageBand | undefined, context: PrintHeaderFooterContext): PageBand | undefined {
  if (band) return { layout: band, sections: formatPrintHeaderFooter(band.text, context) }
}

export async function buildPrintPreview(
  snapshot: BookSnapshot,
  scope: PrintScope,
  activeSheet: string | undefined,
  fileName: string,
  lang: SpaLang,
  signal: AbortSignal,
  resources: { document?: PrintDocument; drawings?: XlsxDrawings; images?: PrintImages; drawingError?: boolean },
): Promise<{ pages: PreviewPage[]; skipped: boolean }> {
  const visible = snapshot.book.sheets.filter((sheet) => !sheet.hidden)
  const active = visible.find((sheet) => nameKey(sheet.name) === (activeSheet && nameKey(activeSheet))) ?? visible[0]
  const sheets = scope === 'workbook' ? visible : active ? [active] : []
  const { document, drawings, images } = resources
  const jobs = sheetJobs(snapshot, sheets, lang, document, drawings)
  const layout = layoutPrintWorkbook(jobs, { maxPages: MAX_PRINT_PAGES })
  const jobsByName = new Map(jobs.map((job, index) => [job.settings.sheet, { job, sheet: sheets[index]! }]))
  let skipped = !!resources.drawingError || !!drawings?.issues.some((issue) => jobsByName.has(issue.sheet))
    || !!document?.printIssues.some((issue) => jobsByName.has(issue.sheet)) || !!layout.issues.length
    || !!drawings?.drawings.some((drawing) => drawing.kind === 'chart' && jobsByName.has(drawing.sheet) && drawing.printable && !drawing.hidden)

  const now = new Date()
  const locale = lang === 'ru' ? 'ru-RU' : 'en-US'
  const date = new Intl.DateTimeFormat(locale).format(now)
  const time = new Intl.DateTimeFormat(locale, { hour: 'numeric', minute: '2-digit' }).format(now)
  const pages: PreviewPage[] = []
  let capacity = MAX_PRINT_CELLS
  const reserve = (cells: number) => {
    capacity -= cells
    if (capacity < 0) throw new PrintLimit()
  }
  for (const page of layout.pages) {
    signal.throwIfAborted()
    const { job, sheet } = jobsByName.get(page.sheet)!
    const drawn = drawings && images ? await paintObjects(page, job, sheet, drawings, images) : undefined
    skipped ||= !!drawn?.skipped
    const fields = { pageNumber: page.number, pageCount: layout.totalPages, sheetName: page.sheet, fileName, date, time }
    pages.push({
      layout: page,
      regions: paintRegions(snapshot, page.sheet, page, job.geometry, job.settings, reserve),
      objects: drawn?.objects ?? [],
      header: pageBand(page.header, fields),
      footer: pageBand(page.footer, fields),
      blackAndWhite: job.settings.setup?.blackAndWhite === true,
    })
    // Large sheets give the preview a turn to close while their pages are being prepared.
    if (pages.length % 8 === 0) await new Promise<void>((done) => setTimeout(done))
  }
  return { pages, skipped }
}
