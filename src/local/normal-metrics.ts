import type { BookInput } from 'xlcalc'
import { DEFAULT_ROW_HEIGHT } from 'xlcalc/text'

export async function normalMetrics(font: BookInput['font']): Promise<{ digitWidth: number; rowHeight: number }> {
  if (!font || (font.name === 'Calibri' && font.size === 11)) return { digitWidth: 6, rowHeight: DEFAULT_ROW_HEIGHT }

  const { printSheetGeometry } = await import('xlcalc/xlsx/print')
  // A column with a stored width of 1 is exactly one Normal digit wide in the engine's point geometry.
  const { columns, rows } = printSheetGeometry({ columns: { A: { width: 1 } } }, { font })
  return { digitWidth: columns.edge(2), rowHeight: rows.edge(2) }
}
