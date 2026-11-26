// Excel's Format Cells dialog without its markup: the inputs as the active cell's formatting fills them, what each tab's
// buttons do to them, and the patches for `SheetView.format` that OK sends, only for what the user changed.
import type { AlignmentStyle, BorderLine, CellStyle, FontStyle, FormatChoice, NumberFormat } from 'xlcalc/contract'
import { parseRange } from 'xlcalc/a1'
import { codeRefused } from './number-formats'
import type { SheetFormatPatch, SheetViewState } from './contract/view'
import { BORDER_EDGES, edgePatches, edgesOf, INDENTED, parseFontSize, sameLine, upperColour, type BorderEdge, type EdgeLines } from './toolbar'
import { exhaustive } from './core/exhaustive'

/** The tabs named by `fmtTab`; Protection, the last, has its own text. */
export const FORMAT_TABS = ['number', 'alignment', 'font', 'border', 'fill'] as const

type Horizontal = NonNullable<AlignmentStyle['horizontal']>
type Vertical = NonNullable<AlignmentStyle['vertical']>
export const HORIZONTALS: readonly Horizontal[] = exhaustive<Horizontal>()(['general', 'left', 'center', 'right', 'fill', 'justify', 'centerContinuous', 'distributed'])
export const VERTICALS: readonly Vertical[] = exhaustive<Vertical>()(['top', 'center', 'bottom', 'justify', 'distributed'])
/** The line styles Excel's Border tab offers, in the order of its list. */
export const LINE_STYLES: readonly BorderLine['style'][] = exhaustive<BorderLine['style']>()(['hair', 'dotted', 'dashDotDot', 'dashDot', 'dashed', 'thin', 'mediumDashDotDot', 'slantDashDot', 'mediumDashDot', 'mediumDashed', 'medium', 'thick', 'double'])
type FontStyleKind = 'regular' | 'italic' | 'bold' | 'boldItalic'
type Underline = 'none' | NonNullable<FontStyle['underline']>
/** The font styles and underlines in the order of Excel's lists. */
export const FONT_STYLES: readonly FontStyleKind[] = exhaustive<FontStyleKind>()(['regular', 'italic', 'bold', 'boldItalic'])
export const UNDERLINES: readonly Underline[] = exhaustive<Underline>()(['none', 'single', 'double'])

/** The dialog's inputs; text inputs hold what is typed until OK parses them. */
export interface FormatDraft {
  /** The code the cells are displayed with: an item's from Excel's list, or a typed one (the box names its category). */
  numberCode: string
  /** What OK sets: an item's format (a built-in one by number), or the typed code; null leaves the format unchanged. */
  numberFormat: NumberFormat | null
  horizontal: Horizontal
  vertical: Vertical
  wrap: boolean
  indent: string
  /** Orientation: the degrees as typed (−90 to 90), and Vertical Text, which stacks the letters whatever the degrees. */
  degrees: string
  verticalText: boolean
  fontName: string
  fontSize: string
  fontStyle: FontStyleKind
  underline: Underline
  strike: boolean
  /** null: Automatic. */
  fontColour: string | null
  /** null: No Color. */
  fill: string | null
  /** The line the Border tab's buttons draw with. */
  line: BorderLine
  /** Edges as the Border tab set them; an edge not listed stays unchanged. */
  edges: EdgeLines
  /** The Protection tab's Locked and Hidden. */
  locked: boolean
  hidden: boolean
}

/** The dialog as it opened: the inputs, the range it formats and what its edges were (known for one cell, unknown for a range). */
export interface FormatStart {
  draft: FormatDraft
  ref: string
  /** Every range of a selection of several, whose edges the Border tab sets on each; absent for one range. */
  areas?: string[]
  /** One cell: the inside edges are off, and the outline is the cell's own sides. */
  single: boolean
  edges: EdgeLines
}

const fontStyleOf = (f: FontStyle | undefined): FontStyleKind => (f?.bold ? (f.italic ? 'boldItalic' : 'bold') : f?.italic ? 'italic' : 'regular')
const isBold = (k: FontStyleKind) => k === 'bold' || k === 'boldItalic'
const isItalic = (k: FontStyleKind) => k === 'italic' || k === 'boldItalic'
/** The typed indent: a whole number of characters, NaN for anything else. */
const parseIndent = (text: string): number => (/^\d+$/.test(text.trim()) ? Number(text.trim()) : NaN)
/** The typed degrees: a whole number, NaN for anything else. */
const parseDegrees = (text: string): number => (/^-?\d+$/.test(text.trim()) ? Number(text.trim()) : NaN)

/** The inputs as the active cell's formatting fills them: its style, its number format's code, and Excel's thin black line to draw with. */
export function startOf(state: SheetViewState): FormatStart {
  const s: CellStyle = state.style ?? {}
  const r = parseRange(state.ref)
  const single = !r || (r.top === r.bottom && r.left === r.right)
  const own = s.border ?? {}
  const draft: FormatDraft = {
    numberCode: state.numberFormat ?? 'General',
    numberFormat: null,
    horizontal: s.alignment?.horizontal ?? 'general',
    vertical: s.alignment?.vertical ?? 'bottom',
    wrap: !!s.alignment?.wrap,
    indent: String(s.alignment?.indent ?? 0),
    degrees: String(typeof s.alignment?.rotation === 'number' ? s.alignment.rotation : 0),
    verticalText: s.alignment?.rotation === 'vertical',
    fontName: s.font?.name ?? '',
    fontSize: s.font?.size === undefined ? '' : String(s.font.size),
    fontStyle: fontStyleOf(s.font),
    underline: s.font?.underline ?? 'none',
    strike: !!s.font?.strike,
    fontColour: upperColour(s.font?.color),
    fill: upperColour(s.fill?.color),
    line: { style: 'thin' },
    edges: {},
    locked: s.protection?.locked !== false,
    hidden: !!s.protection?.hidden,
  }
  // a cell's own sides are its outline; a range's edges cannot be known from its active cell, as Excel's gray buttons show
  const edges: EdgeLines = single ? { top: own.top ?? null, bottom: own.bottom ?? null, left: own.left ?? null, right: own.right ?? null } : {}
  return { draft, ref: state.ref, single, edges, ...(state.areas ? { areas: state.areas } : {}) }
}

/** The edges the selection has: a single cell has no inside lines. */
export const edgesIn = (start: FormatStart): BorderEdge[] => {
  const r = parseRange(start.ref)
  return r ? edgesOf(r) : []
}
/** What an edge shows now: as set in the dialog, otherwise as it was; undefined where that is not known. */
export const shownEdge = (start: FormatStart, draft: FormatDraft, e: BorderEdge): BorderLine | null | undefined =>
  draft.edges[e] !== undefined ? draft.edges[e] : start.edges[e]

/** An edge's button, as in Excel: puts the line on it, or turns it off when it already has that line. */
export function pressEdge(start: FormatStart, draft: FormatDraft, e: BorderEdge): void {
  draft.edges = { ...draft.edges, [e]: sameLine(shownEdge(start, draft, e), draft.line) ? null : { ...draft.line } }
}
/** Excel's presets: None removes every line, Outline and Inside draw the line around the selection or inside it. */
export function pressPreset(start: FormatStart, draft: FormatDraft, preset: 'none' | 'outline' | 'inside'): void {
  const next: EdgeLines = { ...draft.edges }
  for (const e of edgesIn(start)) {
    const inside = e === 'insideH' || e === 'insideV'
    if (preset === 'none') next[e] = null
    else if ((preset === 'inside') === inside) next[e] = { ...draft.line }
  }
  draft.edges = next
}

/** An input OK cannot parse, by its name: the code, the indent, the size. */
interface DraftErrors {
  numberCode?: 'empty' | 'refused'
  indent?: true
  degrees?: true
  fontSize?: true
}
/** Excel's limits: a font of 1 to 409 points, an indent of 0 to 250, whole degrees from −90 to 90, and a non-empty code Excel can open a file with, or the one the dialog opened with (`startCode`). */
export function draftErrors(draft: FormatDraft, startCode: string): DraftErrors {
  const out: DraftErrors = {}
  const code = draft.numberCode.trim()
  if (!code) out.numberCode = 'empty'
  else if (codeRefused(code, startCode)) out.numberCode = 'refused'
  if (!(parseIndent(draft.indent) <= 250)) out.indent = true
  if (!draft.verticalText && !(Math.abs(parseDegrees(draft.degrees)) <= 90)) out.degrees = true
  const size = parseFontSize(draft.fontSize)
  if (size !== undefined && !(size >= 1 && size <= 409)) out.fontSize = true
  return out
}

/** An item from Excel's list: its format, and its code in the input to edit from there, as Excel's Custom starts. */
export function pickNumber(draft: FormatDraft, item: FormatChoice): void {
  draft.numberCode = item.code
  draft.numberFormat = item.format
}
/** A code typed into the input: OK sets it as written. */
export function typeNumber(draft: FormatDraft, code: string): void {
  draft.numberCode = code
  draft.numberFormat = code.trim()
}

/** The typed font size, rounded to Excel's half points; undefined for an empty input (the workbook's size). */
function sizeOf(text: string): number | undefined {
  const size = parseFontSize(text)
  return size === undefined ? undefined : Math.round(size * 2) / 2
}

/** An alignment chosen in the list; one without an indent resets it to 0, as Excel grays out the input. */
export function setHorizontal(draft: FormatDraft, h: string): void {
  const next = HORIZONTALS.find((x) => x === h)
  if (!next) return
  draft.horizontal = next
  if (!INDENTED.has(next)) draft.indent = '0'
}

/**
 * OK's patches: one over the selection with the changes to the font, the alignment, the fill and the number format, and
 * the Border tab's edges on their ranges, all for one call and so a single undo step; none when nothing changed. An input
 * reset to its default removes the cell's own setting (null), as Excel stores no defaults.
 */
export function patchesOf(start: FormatStart, draft: FormatDraft): SheetFormatPatch[] {
  const was = start.draft
  const font: Record<string, unknown> = {}
  const name = draft.fontName.trim()
  if (name !== was.fontName) font.name = name || null
  const size = sizeOf(draft.fontSize)
  if (size !== sizeOf(was.fontSize)) font.size = size ?? null
  if (isBold(draft.fontStyle) !== isBold(was.fontStyle)) font.bold = isBold(draft.fontStyle) || null
  if (isItalic(draft.fontStyle) !== isItalic(was.fontStyle)) font.italic = isItalic(draft.fontStyle) || null
  if (draft.underline !== was.underline) font.underline = draft.underline === 'none' ? null : draft.underline
  if (draft.strike !== was.strike) font.strike = draft.strike || null
  if (draft.fontColour !== was.fontColour) font.color = draft.fontColour
  const alignment: Record<string, unknown> = {}
  if (draft.horizontal !== was.horizontal) alignment.horizontal = draft.horizontal === 'general' ? null : draft.horizontal
  if (draft.vertical !== was.vertical) alignment.vertical = draft.vertical === 'bottom' ? null : draft.vertical
  if (draft.wrap !== was.wrap) alignment.wrap = draft.wrap || null
  const indent = parseIndent(draft.indent)
  if (indent !== parseIndent(was.indent)) alignment.indent = indent || null
  const rotation = (d: FormatDraft) => (d.verticalText ? 'vertical' : parseDegrees(d.degrees))
  if (rotation(draft) !== rotation(was)) alignment.rotation = rotation(draft) || null
  const style: Record<string, unknown> = {}
  if (Object.keys(font).length) style.font = font
  if (Object.keys(alignment).length) style.alignment = alignment
  if (draft.fill !== was.fill) style.fill = draft.fill ? { color: draft.fill } : null
  // a cell is locked and not hidden unless its style says otherwise, so those defaults are removed (null)
  const protection: Record<string, unknown> = {}
  if (draft.locked !== was.locked) protection.locked = draft.locked ? null : false
  if (draft.hidden !== was.hidden) protection.hidden = draft.hidden || null
  if (Object.keys(protection).length) style.protection = protection
  const out: SheetFormatPatch[] = []
  const own: SheetFormatPatch = {}
  if (Object.keys(style).length) own.style = style
  if (draft.numberFormat !== null && draft.numberCode.trim() !== was.numberCode) own.numberFormat = draft.numberFormat
  if (own.style || own.numberFormat !== undefined) out.push(own)
  // only edges the user changed; an unknown edge counts if it was set at all
  const lines: EdgeLines = {}
  for (const e of BORDER_EDGES) {
    const now = draft.edges[e]
    if (now !== undefined && (start.edges[e] === undefined || !sameLine(now, start.edges[e]))) lines[e] = now
  }
  if (Object.keys(lines).length) for (const ref of start.areas ?? [start.ref]) out.push(...edgePatches(ref, lines))
  return out
}
