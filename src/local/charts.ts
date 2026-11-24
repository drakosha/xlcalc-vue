import { InputError, type AsyncSession } from 'xlcalc'
import { nameKey } from 'xlcalc/a1'
import type { ReadXlsxOptions } from 'xlcalc/xlsx'
import type { ChartValueReader, XlsxChart, XlsxCharts } from 'xlcalc/xlsx/charts'
import type { WorkbookFileData } from './types'
import { bytesOf, readOptions } from './xlsx'

export async function openXlsxCharts(data: WorkbookFileData, opts: ReadXlsxOptions = {}): Promise<XlsxCharts> {
  const [bytes, read, { readXlsxCharts }] = await Promise.all([bytesOf(data), readOptions(opts), import('xlcalc/xlsx/charts')])
  return readXlsxCharts(bytes, read)
}

/** Let xlcalc parse the references, then fetch each referenced range once from the asynchronous session. */
export async function chartFromSession(session: AsyncSession, chart: XlsxChart, resolve?: ChartValueReader['resolve']): Promise<XlsxChart> {
  const { resolveChartData } = await import('xlcalc/xlsx/charts')
  const requests = new Map<string, { sheet: string; range: string }>()
  const sheets = new Map((await session.getLayout()).sheets.map(({ name }) => [nameKey(name), name]))
  const keyOf = (sheet: string, range: string) => `${nameKey(sheet)}\0${range}`
  const customValues = new Map<string, ReturnType<NonNullable<ChartValueReader['resolve']>>>()
  const resolved: ChartValueReader['resolve'] = resolve && ((reference, sheet) => {
    const key = keyOf(sheet, reference)
    if (!customValues.has(key)) customValues.set(key, resolve(reference, sheet))
    return customValues.get(key)
  })

  resolveChartData(chart, {
    resolve: resolved,
    getValues(sheet, range) {
      const name = sheets.get(nameKey(sheet))
      if (name) requests.set(keyOf(name, range), { sheet: name, range })
      return []
    },
  })
  const rows = await Promise.all(
    [...requests].map(async ([key, { sheet, range }]) => [key, await session.getValues(sheet, range)] as const),
  )
  const values = new Map(rows)
  return resolveChartData(chart, {
    resolve: resolved,
    getValues(sheet, range) {
      const rows = values.get(keyOf(sheet, range))
      if (!rows) throw new InputError('sheet', `Unknown sheet ${sheet}`)
      return rows
    },
  })
}
