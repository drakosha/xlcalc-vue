// The app's file thread (see spa-files.ts): reads an xlsx, xlsb or xls file and sends the workbook back in slices, or receives a snapshot
// in slices and writes it into an xlsx file, whose bytes it transfers. One job per thread.
import { writeXlsx, type XlsxCached } from 'xlcalc/xlsx'
import { loadLocale } from '../src/local/locale'
import { openXls, openXlsb, openXlsx } from '../src/local/xlsx'
import { loadTableStyles } from '../src/local/table-styles'
import { slicesOf, take, withoutCells, type FilePrintData, type FromThread, type ToThread } from './spa-files'

const post = (m: FromThread, transfer: Transferable[] = []) => postMessage(m, { transfer })
/** The snapshot to write, as its slices arrive; its values in the shape of a file's stored values, which is all writeXlsx reads of a result. */
let snapshot: Extract<ToThread, { kind: 'snapshot' }> | null = null

async function run(m: ToThread): Promise<void> {
  if (m.kind === 'read') {
    const opts = { locale: m.locale }
    const opened = /\.xlsb$/i.test(m.file.name)
      ? await openXlsb(m.file, opts)
      : /\.xls$/i.test(m.file.name)
        ? await openXls(m.file, { ...opts, print: true })
        : await openXlsx(m.file, { ...opts, print: true })
    const { book, cached, issues, file } = opened
    const { print, printIssues, sheetDefaults } = opened as Partial<FilePrintData>
    const printData = print && printIssues && sheetDefaults ? { print, printIssues, sheetDefaults } : undefined
    post({ kind: 'head', book: { ...book, sheets: withoutCells(book.sheets) }, cached: { sheets: withoutCells(cached.sheets) }, issues, file, printData })
    for (const s of slicesOf(book.sheets)) post({ kind: 'cells', part: 'book', ...s })
    for (const s of slicesOf(cached.sheets)) post({ kind: 'cells', part: 'cached', ...s })
    post({ kind: 'read' })
  } else if (m.kind === 'snapshot') snapshot = m
  else if (m.kind === 'cells') take(m.part === 'book' ? snapshot!.book.sheets : snapshot!.values, m)
  else {
    // the writer parses the workbook in its locale, which this thread loads as the page did for the session
    if (snapshot!.book.locale) await loadLocale(snapshot!.book.locale)
    await loadTableStyles()
    const { book, values, print } = snapshot!
    const file = { book, result: { sheets: values as XlsxCached['sheets'] } }
    const { data } = print?.length
      ? await (await import('xlcalc/xlsx/print')).writeXlsxWithPrint(file, print)
      : await writeXlsx(file)
    post({ kind: 'written', data }, [data.buffer])
  }
}

onmessage = (e: MessageEvent<ToThread>) => {
  run(e.data).catch((err: unknown) => post({ kind: 'error', message: err instanceof Error ? err.message : String(err) }))
}
