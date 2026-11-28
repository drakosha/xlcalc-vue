import { afterEach, describe, expect, it } from 'vitest'
import type { BookInput } from 'xlcalc'
import type { XlsxChart } from 'xlcalc/xlsx/charts'
import type { SheetViewApi } from '../src'
import { layoutWorkbookPrint, openXlsx, saveXlsx } from '../src/local'
import { closeAll, source } from './local-fixture'
import { mountSheet, settle } from './helpers'

const book = (): BookInput => ({
  font: { name: 'Arial', size: 8 },
  styles: [{ fill: { color: '#FFFFFF', pattern: 'darkGrid', patternColor: '#000000' } }],
  sheets: [{
    name: 'S', defaultColumnWidth: 16,
    cells: { A1: { value: 'Qty' }, A2: { value: 42 }, B1: { value: 7, style: 0 } },
    tables: [{ name: 'Sales', range: 'A1:A3', columns: [{ name: 'Qty' }] }],
  }],
})

afterEach(closeAll)

describe('xlcalc 0.90', () => {
  it('draws workbook widths, a patterned fill, and the table style without changing its editable style', async () => {
    const s = source(book())
    const w = await mountSheet(s)
    await settle(20)
    const cell = (row: number, col: number) => w.get(`[data-cell="${row}:${col}"]`)
    expect(cell(1, 2).attributes('style')).toContain('repeating-linear-gradient')
    const first = cell(1, 1).element as HTMLElement
    const original = first.style.backgroundColor
    expect(original).toBeTruthy()
    const window = await s.window({ sheet: 'S', row: 1, col: 1, rows: 3, cols: 2 })
    expect(window).toMatchObject({ styleIds: { B1: 0 } })
    expect(window).not.toHaveProperty('styleIds.A1')
    expect(await (w.vm as unknown as SheetViewApi).setTableStyle({})).toMatchObject({ ok: true })
    await settle(20)
    expect(first.style.backgroundColor).toBe('')
    await s.undo()
    await settle(20)
    expect(first.style.backgroundColor).toBe(original)
    expect(w.findAll('colgroup col')[1]?.attributes('style')).toContain('85px')
    w.unmount()
  })

  it('resolves a chart from edited cell values and retains the cache for missing sheets', async () => {
    const s = source(book())
    const chart: XlsxChart = {
      frame: { kind: 'chart', sheet: 'S', id: 'chart', part: 'xl/charts/chart1.xml', sheetKind: 'worksheet', hidden: false, printable: true, anchor: { kind: 'absolute', bounds: { x: 0, y: 0, width: 10, height: 10 } } },
      axes: [],
      groups: [{ type: 'bar', axes: [], series: [{
        values: { reference: "'s'!$A$2", count: 1, points: [{ index: 0, value: 1 }] },
        categories: { reference: "'Missing'!$A$2", count: 1, points: [{ index: 0, value: 'cached' }] },
      }] }],
      plotVisibleOnly: true,
    }
    await s.edit([{ sheet: 'S', cell: 'A2', text: '62' }])
    const result = await s.chartData(chart)
    expect(result.groups[0]?.series[0]).toMatchObject({
      values: { points: [{ index: 0, value: 62 }] },
      categories: { points: [{ index: 0, value: 'cached' }] },
    })
  })

  it('keeps print settings across opening, pagination and saving over the original', async () => {
    const input = book()
    const print = { areas: ['A1:B3'], setup: { paperSize: 9 } }
    input.sheets[0]!.print = print
    const original = await saveXlsx(source(input))
    const opened = await openXlsx(original.data, { keep: true })
    expect(opened.book.sheets[0]?.print).toMatchObject(print)
    const loaded = source(opened.book, { session: { cached: opened.cached } })
    const layout = await layoutWorkbookPrint(loaded)
    expect(layout.pages[0]).toMatchObject({ sheet: 'S', regions: [{ range: 'A1:B3' }] })
    opened.book.sheets[0]!.print = { areas: ['A1:A2'] }
    const saved = await saveXlsx(source(opened.book), { over: original.data })
    expect((await openXlsx(saved.data)).book.sheets[0]?.print).toMatchObject({ areas: ['A1:A2'] })
  })
})
