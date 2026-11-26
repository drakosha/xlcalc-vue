import { describe, expect, it } from 'vitest'
import { memorySource } from '../src'
import { key, mountSheet, settle } from './helpers'

const book = () => ({
  sheets: [{ name: 'Data', cells: { A1: { value: 'Item' }, B1: { value: 'Qty' }, A2: { value: 'Tea' }, B2: { value: 3 } } }],
})

describe('grid accessibility', () => {
  it('is a grid whose active descendant follows the active cell, with headers and selected cells', async () => {
    const w = await mountSheet(memorySource(book()))
    await settle()
    const grid = w.find('.xs-scroller')
    expect(grid.attributes()).toMatchObject({ role: 'grid', 'aria-label': 'Data', 'aria-multiselectable': 'true' })
    expect(grid.attributes('aria-readonly')).toBeUndefined()
    expect(Number(grid.attributes('aria-rowcount'))).toBeGreaterThan(2)
    expect(w.find('table').attributes('role')).toBe('presentation')

    const cell = (address: string) => w.find(`[data-cell="${address}"]`)
    const activeCell = () => w.find(`#${CSS.escape(grid.attributes('aria-activedescendant')!)}`)
    expect(activeCell().attributes('data-cell')).toBe('1:1')
    expect(cell('1:1').attributes()).toMatchObject({ role: 'gridcell', 'aria-colindex': '2', 'aria-selected': 'true' })
    expect(cell('1:2').attributes('aria-selected')).toBe('false')
    expect(cell('1:1').element.closest('tr')!.getAttribute('aria-rowindex')).toBe('2')

    const header = w.find('[role="columnheader"][aria-colindex="3"]')
    expect(header.text()).toContain('B')
    expect(w.find('[role="rowheader"]').text()).toBe('1')

    await key(w, 'ArrowRight', { shiftKey: true })
    await settle()
    expect(cell('1:2').attributes('aria-selected')).toBe('true')
    expect(activeCell().attributes('data-cell')).toBe('1:1')
    await key(w, 'ArrowDown')
    await settle()
    expect(activeCell().attributes('data-cell')).toBe('2:1')
    expect(cell('1:2').attributes('aria-selected')).toBe('false')
    expect(w.findAll('[id$="-active"]')).toHaveLength(1)
    w.unmount()
  })

  it('marks a read-only sheet and hides the spacers from screen readers', async () => {
    const w = await mountSheet(memorySource(book()), { readOnly: true })
    await settle()
    expect(w.find('.xs-scroller').attributes('aria-readonly')).toBe('true')
    for (const row of w.findAll('tr.xs-spacer')) expect(row.attributes('aria-hidden')).toBe('true')
    w.unmount()
  })
})
