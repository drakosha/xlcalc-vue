// An xlsx file into a workbook and a workbook with its values into a file, through `xlcalc/xlsx`, which loads only when used.
import type { Locale } from 'xlcalc'
import type { ReadXlsxOptions, XlsxIssue, XlsxWritten } from 'xlcalc/xlsx'
import type { WriteKeptOptions } from 'xlcalc/xlsx/keep'
import type { SheetPrint } from 'xlcalc/xlsx/print'
import { loadLocale } from './locale'
import type { LocalSource, OpenedXlsx, OpenedXlsxWithPrint, WorkbookFileData } from './types'
import { loadTableStyles } from './table-styles'

/** The language of the issue messages: a tag (`ru-RU`, whose module is loaded on demand) or a locale object; en-US by default. */
export interface XlsxIssuesOptions {
  locale?: string | Locale
}

/** The reader's and writer's `locale`, with a tag's module loaded first: the library accepts a tag it has loaded and rejects others. */
async function issuesIn({ locale }: XlsxIssuesOptions): Promise<{ locale?: string | Locale }> {
  if (typeof locale === 'string') await loadLocale(locale)
  return locale === undefined ? {} : { locale }
}

export const bytesOf = async (data: WorkbookFileData) => (data instanceof Blob ? new Uint8Array(await data.arrayBuffer()) : data)

export async function readOptions(opts: ReadXlsxOptions): Promise<ReadXlsxOptions> {
  return { ...(await issuesIn(opts)), ...(opts.limits ? { limits: opts.limits } : {}) }
}

function fileNameOf<T extends OpenedXlsx>(book: T, data: WorkbookFileData): T {
  const name = typeof File === 'function' && data instanceof File ? data.name : undefined
  return name ? { ...book, file: { name } } : book
}

type OpenOptions = ReadXlsxOptions & { keep?: boolean; print?: boolean }

/** Opens an XLSX workbook, optionally retaining its print settings or keeping the original package for saveXlsx. */
export function openXlsx(data: WorkbookFileData, opts: OpenOptions & { print: true }): Promise<OpenedXlsxWithPrint>
export function openXlsx(data: WorkbookFileData, opts?: OpenOptions): Promise<OpenedXlsx>
export async function openXlsx(data: WorkbookFileData, opts: OpenOptions = {}): Promise<OpenedXlsx> {
  const [bytes, read] = await Promise.all([bytesOf(data), readOptions(opts), loadTableStyles()])
  if (opts.print) {
    const result = opts.keep
      ? await (await import('xlcalc/xlsx/print/keep')).openKeptWithPrint(bytes, read)
      : await (await import('xlcalc/xlsx/print')).readXlsxWithPrint(bytes, read)
    return fileNameOf(result, data)
  }
  const result = opts.keep
    ? await (await import('xlcalc/xlsx/keep')).openKept(bytes, read)
    : await (await import('xlcalc/xlsx')).readXlsx(bytes, read)
  return fileNameOf(result, data)
}

type BinaryOpenOptions = ReadXlsxOptions & { print?: boolean }

/** Imports an XLSB workbook, optionally with its print settings. Save the resulting workbook with saveXlsx. */
export function openXlsb(data: WorkbookFileData, opts: BinaryOpenOptions & { print: true }): Promise<OpenedXlsxWithPrint>
export function openXlsb(data: WorkbookFileData, opts?: BinaryOpenOptions): Promise<OpenedXlsx>
export async function openXlsb(data: WorkbookFileData, opts: BinaryOpenOptions = {}): Promise<OpenedXlsx> {
  const [bytes, read] = await Promise.all([bytesOf(data), readOptions(opts), loadTableStyles()])
  const result = opts.print
    ? await (await import('xlcalc/xlsb/print')).readXlsbWithPrint(bytes, read)
    : await (await import('xlcalc/xlsb')).readXlsb(bytes, read)
  return fileNameOf(result, data)
}

/** Imports an XLS workbook (Excel 97–2003, Excel 5 and 95, BIFF2 to BIFF4 worksheets), optionally with its print settings. Save it with saveXlsx. */
export function openXls(data: WorkbookFileData, opts: BinaryOpenOptions & { print: true }): Promise<OpenedXlsxWithPrint>
export function openXls(data: WorkbookFileData, opts?: BinaryOpenOptions): Promise<OpenedXlsx>
export async function openXls(data: WorkbookFileData, opts: BinaryOpenOptions = {}): Promise<OpenedXlsx> {
  const [bytes, read] = await Promise.all([bytesOf(data), readOptions(opts), loadTableStyles()])
  const result = opts.print
    ? await (await import('xlcalc/xls/print')).readXlsWithPrint(bytes, read)
    : await (await import('xlcalc/xls')).readXls(bytes, read)
  return fileNameOf(result, data)
}

type SaveOptions = XlsxIssuesOptions & { print?: readonly SheetPrint[] } & (
  | { mode?: 'formulas' | 'values'; over?: undefined; writeValues?: undefined; limits?: undefined; prefixes?: undefined }
  | { over: WorkbookFileData; mode?: undefined } & Pick<WriteKeptOptions, 'writeValues' | 'limits' | 'prefixes'>
)

/**
 * Writes the workbook and its current values. With `over` it preserves the parts of the original XLSX that the workbook
 * does not hold. With `print` it writes the specified worksheets' print settings as well.
 */
export async function saveXlsx(source: LocalSource, opts: SaveOptions = {}): Promise<XlsxWritten> {
  await source.calculate()
  const [snapshot, write] = await Promise.all([source.snapshot(), issuesIn(opts), loadTableStyles()])
  if (opts.over) {
    const original = await bytesOf(opts.over)
    const kept: WriteKeptOptions = { ...write }
    if (opts.writeValues !== undefined) kept.writeValues = opts.writeValues
    if (opts.limits !== undefined) kept.limits = opts.limits
    if (opts.prefixes !== undefined) kept.prefixes = opts.prefixes
    if (opts.print) return (await import('xlcalc/xlsx/print/keep')).writeKeptWithPrint(original, snapshot, opts.print, kept)
    return (await import('xlcalc/xlsx/keep')).writeKept(original, snapshot, kept)
  }
  const fresh = { ...write, ...(opts.mode ? { mode: opts.mode } : {}) }
  if (opts.print) return (await import('xlcalc/xlsx/print')).writeXlsxWithPrint(snapshot, opts.print, fresh)
  return (await import('xlcalc/xlsx')).writeXlsx(snapshot, fresh)
}

export interface IssueGroup {
  code: XlsxIssue['code']
  count: number
  /** The sheets the issues concern, in order of appearance. */
  sheets: string[]
  /** The first issue's message. */
  message: string
}

/** Issues grouped by kind, in order of first appearance: for a notice of what a file lost. */
export function groupIssues(issues: XlsxIssue[]): IssueGroup[] {
  const groups = new Map<string, IssueGroup>()
  for (const i of issues) {
    let g = groups.get(i.code)
    if (!g) groups.set(i.code, (g = { code: i.code, count: 0, sheets: [], message: i.message }))
    g.count++
    if (i.sheet && !g.sheets.includes(i.sheet)) g.sheets.push(i.sheet)
  }
  return [...groups.values()]
}
