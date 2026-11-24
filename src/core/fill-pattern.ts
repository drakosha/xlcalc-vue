import type { FillPattern, FillStyle } from 'xlcalc/contract'
import type { Layer } from './conditional'

const ANGLES = {
  Horizontal: [0],
  Vertical: [90],
  Down: [45],
  Up: [135],
  Grid: [0, 90],
  Trellis: [45, 135],
} as const

const DOTS = {
  darkGray: [2, 2],
  mediumGray: [2, 4],
  lightGray: [3, 0],
  gray125: [4, 0],
  gray0625: [6, 0],
} satisfies Partial<Record<FillPattern, readonly [number, number]>>

/** Tile the foreground over the cell fill, below its selection tint, indicators and data bar. */
export function patternLayers(fill: FillStyle | undefined): Layer[] {
  const pattern = fill?.pattern
  if (!pattern) return []
  const color = fill.patternColor ?? '#000000'
  const dots = DOTS[pattern as keyof typeof DOTS]
  if (dots) {
    const [step, offset] = dots
    const ink = pattern === 'darkGray' ? fill.color : color
    const base = pattern === 'darkGray' ? color : 'transparent'
    const first = `radial-gradient(circle at 1px 1px, ${ink} 0.7px, ${base} 0.8px)`
    const second = `radial-gradient(circle at 2px 2px, ${ink} 0.7px, transparent 0.8px)`
    return (offset ? [second, first] : [first]).map((img) => ({
      img, size: `${step}px ${offset || step}px`, pos: '0 0', repeat: 'repeat',
    }))
  }
  const dark = pattern.startsWith('dark')
  const kind = pattern.slice(dark ? 4 : 5) as keyof typeof ANGLES
  const stroke = dark ? 2 : 1
  const period = dark ? 4 : 5
  return (ANGLES[kind] ?? []).map((angle) => ({
    img: `repeating-linear-gradient(${angle}deg, ${color} 0 ${stroke}px, transparent ${stroke}px ${period}px)`,
    pos: '0 0',
    size: '100% 100%',
  }))
}
