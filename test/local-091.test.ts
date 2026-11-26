import { afterEach, describe, expect, it } from 'vitest'
import { openXls, openXlsx, saveXlsx } from '../src/local'
import { closeAll, source, win } from './local-fixture'

/** A BIFF2 worksheet built record by record: 21 in A1, Total in B1, A2 holding =A1*2 with its stored value 42, a 15-point
 * default row height, a 1.5-inch left margin and gridlines printed. */
function biff2Sheet(): Uint8Array<ArrayBuffer> {
  const u16 = (n: number) => [n & 0xff, n >> 8]
  const f64 = (x: number) => [...new Uint8Array(new Float64Array([x]).buffer)]
  const record = (id: number, data: number[]) => [...u16(id), ...u16(data.length), ...data]
  // row, column and three bytes of cell attributes
  const cell = (row: number, col: number) => [...u16(row), ...u16(col), 0, 0, 0]
  // tRef to A1 (row and column relative), tInt 2, tMul
  const tokens = [0x44, ...u16(0xc000), 0, 0x1e, ...u16(2), 0x05]
  return new Uint8Array([
    ...record(0x0009, [...u16(2), ...u16(0x10)]),
    ...record(0x0025, u16(300)),
    ...record(0x0026, f64(1.5)),
    ...record(0x002b, u16(1)),
    ...record(0x0003, [...cell(0, 0), ...f64(21)]),
    ...record(0x0004, [...cell(0, 1), 5, ...[...'Total'].map((c) => c.charCodeAt(0))]),
    ...record(0x0006, [...cell(1, 0), ...f64(42), 0, tokens.length, ...tokens]),
    ...record(0x000a, []),
  ])
}

const valuesOf = async (s: ReturnType<typeof source>) => (await win(s, 'Sheet1', 1, 2, 1, 2)).values

afterEach(closeAll)

describe('xlcalc 0.91', () => {
  it('opens an xls file with its stored values and name, edits it and saves it as xlsx', async () => {
    const file = new File([biff2Sheet()], 'Old.xls')
    const opened = await openXls(file, { locale: 'ru-RU' })
    expect(opened).toMatchObject({ file: { name: 'Old.xls' }, issues: [], cached: { sheets: [{ name: 'Sheet1', cells: { A2: { value: 42 } } }] } })
    const s = source(opened.book, { session: { cached: opened.cached, file: opened.file } })
    expect(await valuesOf(s)).toEqual([[21, 'Total'], [42, null]])
    await s.edit([{ sheet: 'Sheet1', cell: 'A1', text: '5' }])
    expect((await valuesOf(s))[1]?.[0]).toBe(10)
    const reopened = await openXlsx((await saveXlsx(s)).data)
    expect(reopened.book.sheets[0]?.cells).toMatchObject({ A1: { value: 5 }, A2: { formula: 'A1*2' } })
  })

  it('reads the print settings and row defaults of an xls file', async () => {
    const opened = await openXls(biff2Sheet(), { print: true })
    expect(opened.print).toMatchObject([{ sheet: 'Sheet1', options: { gridLines: true }, margins: { left: 1.5 } }])
    expect(opened.sheetDefaults).toEqual([{ sheet: 'Sheet1', defaultRowHeight: 15 }])
    expect(opened.book.sheets[0]?.cells).toMatchObject({ A2: { formula: 'A1*2' } })
  })

  it('calculates IF branches that a true condition takes out of a cycle', async () => {
    const s = source({
      sheets: [{ name: 'Sheet1', cells: { A1: { value: true }, B1: { formula: 'IF(A1,10,2*C1)' }, C1: { formula: 'IF(A1,4,B1/2)' } } }],
    })
    expect((await win(s, 'Sheet1', 1, 1, 1, 3)).values).toEqual([[true, 10, 4]])
  })
})
