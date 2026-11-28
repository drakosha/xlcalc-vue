// An xlsx file into a workbook and a workbook with its values into a file, through `xlcalc/xlsx`, which loads only when used.
import type { Locale } from 'xlcalc'
import type { ReadXlsxOptions, XlsxIssue, XlsxWritten } from 'xlcalc/xlsx'
import type { WriteKeptOptions } from 'xlcalc/xlsx/keep'
import { loadLocale } from './locale'
import type { LocalSource, OpenedXlsx, WorkbookFileData } from './types'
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

type OpenOptions = ReadXlsxOptions & { keep?: boolean }

/** Opens XLSX or XLSM, optionally keeping the original package for saveXlsx. */
export async function openXlsx(data: WorkbookFileData, opts: OpenOptions = {}): Promise<OpenedXlsx> {
  const [bytes, read] = await Promise.all([bytesOf(data), readOptions(opts), loadTableStyles()])
  const result = opts.keep
    ? await (await import('xlcalc/xlsx/keep')).openKept(bytes, read)
    : await (await import('xlcalc/xlsx')).readXlsx(bytes, read)
  return fileNameOf(result, data)
}

/** Imports an XLSB file into the workbook model. */
export async function openXlsb(data: WorkbookFileData, opts: ReadXlsxOptions = {}): Promise<OpenedXlsx> {
  const [bytes, read, { readXlsb }] = await Promise.all([bytesOf(data), readOptions(opts), import('xlcalc/xlsb'), loadTableStyles()])
  return fileNameOf(await readXlsb(bytes, read), data)
}

/** Imports an XLS workbook (Excel 97–2003, Excel 5 and 95, BIFF2 to BIFF4 worksheets). */
export async function openXls(data: WorkbookFileData, opts: ReadXlsxOptions = {}): Promise<OpenedXlsx> {
  const [bytes, read, { readXls }] = await Promise.all([bytesOf(data), readOptions(opts), import('xlcalc/xls'), loadTableStyles()])
  return fileNameOf(await readXls(bytes, read), data)
}

type SaveOptions = XlsxIssuesOptions & (
  | { mode?: 'formulas' | 'values'; over?: undefined; writeValues?: undefined; limits?: undefined; prefixes?: undefined }
  | { over: WorkbookFileData; mode?: undefined } & Pick<WriteKeptOptions, 'writeValues' | 'limits' | 'prefixes'>
)

/**
 * Writes the workbook and its current values. With `over` it preserves the parts of the original XLSX that the workbook
 * does not hold. The workbook supplies its saved print settings.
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
    return (await import('xlcalc/xlsx/keep')).writeKept(original, snapshot, kept)
  }
  const fresh = { ...write, ...(opts.mode ? { mode: opts.mode } : {}) }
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
