import { viewportOf, type BookSnapshot, type SavedViewport, type ViewportCell } from 'xlcalc'
import { cellAddress, colLetters, parseRange } from 'xlcalc/a1'
import type { CellRect, CellStyle } from 'xlcalc/contract'
import type { PrintPage, PrintRect, PrintRegion, PrintSheetGeometry, SheetPrint } from 'xlcalc/xlsx/print'
import { alignCss, borderCss, decorationCss, fontCss, horizontalOf, setSide, verticalOf, wrapsOf } from '../../src/core/cell-style'
import { barLayers, lookStyle } from '../../src/core/conditional'
import { patternLayers } from '../../src/core/fill-pattern'
import { richRuns, type RichRun } from '../../src/core/rich-text'
import { rotationOf } from '../../src/core/rotation'

export interface PageCell {
  key: string
  box: Record<string, string>
  ink: Record<string, string>
  text: string
  runs?: RichRun[]
}

export interface PageRegion {
  target: PrintRect
  cells: PageCell[]
}

export const points = (value: number): string => `${value}pt`
export const rectStyle = ({ x, y, width, height }: PrintRect) => ({
  left: points(x), top: points(y), width: points(width), height: points(height),
})

const NORMAL_FONT = { name: 'Calibri', size: 11 }
const sides = [['Top', 'top'], ['Right', 'right'], ['Bottom', 'bottom'], ['Left', 'left']] as const
export const HEADINGS = { width: 24, height: 15 }

function boxOf(rect: CellRect, region: PrintRegion, geometry: PrintSheetGeometry, scale: number): PrintRect {
  const x = geometry.columns.edge(rect.left)
  const y = geometry.rows.edge(rect.top)
  return {
    x: (x - region.source.x) * scale,
    y: (y - region.source.y) * scale,
    width: (geometry.columns.edge(rect.right + 1) - x) * scale,
    height: (geometry.rows.edge(rect.bottom + 1) - y) * scale,
  }
}

function styleOf(view: SavedViewport, cell: ViewportCell | undefined): CellStyle | undefined {
  if (!cell) return undefined
  if (cell.resolvedStyle !== undefined) return view.resolvedStyles?.[cell.resolvedStyle]
  const base = cell.effectiveStyle === undefined ? undefined : view.styles[cell.effectiveStyle]
  return lookStyle(base, cell.appearance?.style)
}

function printedText(cell: ViewportCell | undefined, settings: SheetPrint, locale: string): string {
  if (!cell || cell.appearance?.hideValue) return ''
  if (cell.value !== null && typeof cell.value === 'object') {
    switch (settings.setup?.errors) {
      case 'blank': return ''
      case 'dash': return '--'
      case 'NA': return locale === 'ru-RU' ? '#Н/Д' : '#N/A'
    }
  }
  return cell.text ?? ''
}

function paintCell(snapshot: BookSnapshot, view: SavedViewport, addr: string, bounds: PrintRect, scale: number, settings: SheetPrint): PageCell | undefined {
  const cell = view.cells[addr]
  const style = styleOf(view, cell)
  const bookFont = snapshot.book.font ?? NORMAL_FONT
  const bar = cell?.appearance?.bar
  const gridlines = settings.options?.gridLines === true
  const text = printedText(cell, settings, snapshot.book.locale ?? 'en-US')
  if (!text && !style?.fill && !style?.border && !gridlines && !bar) return undefined

  const box: Record<string, string> = { ...rectStyle(bounds), ...fontCss(style, cell?.color) }
  box.fontSize = points((style?.font?.size ?? bookFont.size) * scale)
  for (const [css, side] of sides) {
    const border = borderCss(style?.border?.[side])
    if (border) {
      border.width = points(Math.max(0.3, parseFloat(border.width) * 0.75 * scale))
      setSide(box, css, border)
    } else if (gridlines && !style?.fill && (side === 'bottom' || side === 'right')) {
      setSide(box, css, { color: '#C9C9C9', style: 'solid', width: points(0.5 * scale) })
    }
  }
  const layers = [...(bar ? barLayers(bar) : []), ...patternLayers(style?.fill)]
  if (layers.length) {
    box.backgroundImage = layers.map((layer) => layer.img).join(', ')
    box.backgroundSize = layers.map((layer) => layer.size).join(', ')
    box.backgroundPosition = layers.map((layer) => layer.pos).join(', ')
    box.backgroundRepeat = layers.map((layer) => layer.repeat ?? 'no-repeat').join(', ')
  }
  const align = horizontalOf(style, cell?.value)
  const vertical = verticalOf(style)
  box.justifyContent = vertical === 'center' ? vertical : vertical === 'top' ? 'flex-start' : 'flex-end'
  const ink: Record<string, string> = {
    ...alignCss(align, 0),
    ...decorationCss(style, !!cell?.link),
    paddingInline: points(2 * scale),
    whiteSpace: wrapsOf(style) ? 'pre-wrap' : 'pre',
  }
  const indent = (style?.alignment?.indent ?? 0) * 6.75 * scale
  if (indent && (align === 'left' || align === 'right')) ink[align === 'right' ? 'paddingRight' : 'paddingLeft'] = points(2 * scale + indent)
  const rotation = rotationOf(style)
  if (rotation === 'vertical') Object.assign(ink, { writingMode: 'vertical-rl', textOrientation: 'upright' })
  else if (rotation) Object.assign(ink, { transform: `rotate(${-rotation}deg)`, transformOrigin: 'center' })
  const runs = richRuns(text, cell?.value, cell?.richText, bookFont, style, cell?.color, cell?.appearance?.style?.font, !!cell?.link)
  for (const run of runs ?? []) {
    // The shared grid helper expresses font sizes in its screen pixels.
    if (run.style.fontSize?.endsWith('px')) run.style.fontSize = points(parseFloat(run.style.fontSize) * 11 / 12.5 * scale)
  }
  return { key: addr, box, ink, text, runs }
}

const visible = (first: number, last: number, edge: (line: number) => number): number[] => {
  const out: number[] = []
  for (let line = first; line <= last; line++) if (edge(line + 1) > edge(line)) out.push(line)
  return out
}

function headingsOf(
  region: PrintRegion, page: PrintPage, geometry: PrintSheetGeometry, rows: number[], cols: number[],
): PageRegion[] {
  const { x, y, width, height } = region.target
  const top = page.regions[0]!.target.y
  const left = page.regions[0]!.target.x
  const headingWidth = HEADINGS.width * page.scale
  const headingHeight = HEADINGS.height * page.scale
  const headings: PageRegion[] = []
  const heading = (text: string, bounds: PrintRect): PageCell => ({
    key: text,
    text,
    box: { ...rectStyle(bounds), fontSize: points(10 * page.scale), justifyContent: 'center' },
    ink: { textAlign: 'center' },
  })
  if (y === top) {
    headings.push({
      target: { x, y: y - headingHeight, width, height: headingHeight },
      cells: cols.map((col) => {
        const bounds = boxOf({ top: rows[0]!, bottom: rows[0]!, left: col, right: col }, region, geometry, page.scale)
        return heading(colLetters(col), { x: bounds.x, y: 0, width: bounds.width, height: headingHeight })
      }),
    })
  }
  if (x === left) {
    headings.push({
      target: { x: x - headingWidth, y, width: headingWidth, height },
      cells: rows.map((row) => {
        const bounds = boxOf({ top: row, bottom: row, left: cols[0]!, right: cols[0]! }, region, geometry, page.scale)
        return heading(String(row), { x: 0, y: bounds.y, width: headingWidth, height: bounds.height })
      }),
    })
  }
  return headings
}

export function paintRegions(
  snapshot: BookSnapshot, sheet: string, page: PrintPage, geometry: PrintSheetGeometry, settings: SheetPrint, reserve: (cells: number) => void,
): PageRegion[] {
  const all: PageRegion[] = []
  for (const region of page.regions) {
    const range = parseRange(region.range)!
    const rows = visible(range.top, range.bottom, geometry.rows.edge)
    const cols = visible(range.left, range.right, geometry.columns.edge)
    if (!rows.length || !cols.length) continue
    const count = rows.length * cols.length
    reserve(count)
    const view = viewportOf(snapshot, sheet, region.range, { rows, columns: cols, appearance: true, maxCells: count })
    const cells: PageCell[] = []
    const merges = view.merges.map((merge) => parseRange(merge)!).filter(Boolean)
    const paintedMerges = new Set<CellRect>()
    for (const row of rows) {
      const across = merges.filter((merge) => row >= merge.top && row <= merge.bottom)
      for (const col of cols) {
        const merge = across.find((rect) => col >= rect.left && col <= rect.right)
        if (merge && paintedMerges.has(merge)) continue
        if (merge) paintedMerges.add(merge)
        const rect = merge ?? { top: row, left: col, bottom: row, right: col }
        const addr = cellAddress(rect.top, rect.left)
        const from = merge && !view.cells[addr] ? viewportOf(snapshot, sheet, addr, { appearance: true }) : view
        const bounds = boxOf(rect, region, geometry, page.scale)
        const cell = paintCell(snapshot, from, addr, bounds, page.scale, settings)
        if (cell) cells.push(cell)
      }
    }
    all.push({ target: region.target, cells })
    if (settings.options?.headings) all.push(...headingsOf(region, page, geometry, rows, cols))
  }
  return all
}
