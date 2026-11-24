import { nameKey, rangeAddress } from 'xlcalc/a1'
import type { ReadXlsxOptions } from 'xlcalc/xlsx'
import type { PrintWorkbookLayout, PrintWorkbookSheet, SheetPrint, XlsxDrawings } from 'xlcalc/xlsx/print'
import type { LocalSource, WorkbookFileData, WorkbookPrintOptions } from './types'
import { bytesOf, readOptions } from './xlsx'

export async function openXlsxDrawings(data: WorkbookFileData, opts: ReadXlsxOptions = {}): Promise<XlsxDrawings> {
  const [bytes, read, { readXlsxDrawings }] = await Promise.all([bytesOf(data), readOptions(opts), import('xlcalc/xlsx/print')])
  return readXlsxDrawings(bytes, read)
}

/** Places the selected worksheets and end notes into a print job in point coordinates, ready for the host to render. */
export async function layoutWorkbookPrint(
  source: LocalSource, print: readonly SheetPrint[] = [], opts: WorkbookPrintOptions = {},
): Promise<PrintWorkbookLayout> {
  const [book, sheets, engine] = await Promise.all([source.book(), source.sheets(), import('xlcalc/xlsx/print')])
  const selected = opts.sheets && new Set(opts.sheets.map(nameKey))
  const settingsOf = new Map(print.map((entry) => [nameKey(entry.sheet), entry]))
  const defaultsOf = new Map(opts.sheetDefaults?.map(({ sheet, ...defaults }) => [nameKey(sheet), defaults]))
  const extentOf = new Map(sheets.map((sheet) => [nameKey(sheet.name), sheet]))
  const job: PrintWorkbookSheet[] = []
  for (const sheet of book.sheets) {
    const key = nameKey(sheet.name)
    if (sheet.hidden || (selected && !selected.has(key))) continue
    const settings = { ...settingsOf.get(key), sheet: sheet.name }
    const extent = extentOf.get(key)
    const usedRange = extent?.maxRow && extent.maxCol ? rangeAddress({ top: 1, left: 1, bottom: extent.maxRow, right: extent.maxCol }) : undefined
    const geometry = engine.printSheetGeometry(sheet, { ...defaultsOf.get(key), font: book.font, usedRange })
    const paper = engine.printPaperSize(settings.setup, opts.fallbackPaper ?? { width: 612, height: 792 })!
    const target = opts.target?.(settings, paper) ?? { ...paper, headings: { width: 24, height: 15 } }
    job.push({ settings, geometry, target, notes: { cells: sheet.cells, font: book.font } })
  }
  const { fromPage, toPage, maxPages } = opts
  return engine.layoutPrintWorkbook(job, { fromPage, toPage, maxPages })
}
