/**
 * The kinds of line Word draws (`ST_Border`, ECMA-376 17.18.2), in one table: what a line of each kind is made of, and
 * from it how thick it is as a whole. `w:sz` is the thickness of one line of it, not of all of it: a `triple` of 1 pt is
 * three lines of 1 pt and two gaps of 1 pt. The standard shows pictures and gives no sizes: the fixed parts below are
 * what Word prints (0.75 pt and 1.5 pt, as LibreOffice reads them too). Lengths are pt.
 *
 * A border of the model says its whole thickness (`w`) and its kind (`style`), so that layout needs no table; this is
 * for drawing it and for writing it back.
 */
import type { Seg } from '../draw/types'

/** a length that is so many times `w:sz`, plus so many points */
type Len = [times: number, plus: number]
const S: Len = [1, 0]
const HALF: Len = [0.5, 0]
const FINE: Len = [0, 0.75]
const WIDE: Len = [0, 1.5]

interface Kind {
  /** from the outer side of a box inward: a line, a gap, a line, … */
  parts: Len[]
  /** lengths of a dash and a gap, by turns, in widths of the line */
  dash?: number[]
  /** how far a wavy line goes to and fro */
  wave?: number
  /** its dashes lean: how far their one end is past the other, in widths of the line */
  slant?: number
  /** the style of CSS that draws the same; none: drawn here */
  css?: string
  /** the nearest style of CSS, where one is needed all the same (the clipboard, other formats) */
  near?: string
}

const solid: Kind = { parts: [S], css: 'solid' }
const lines = (...parts: Len[]): Kind => ({ parts, near: 'double' })

// by the name the model says: a style of CSS where CSS has the kind, else that of Word
const KINDS: Record<string, Kind> = Object.assign(Object.create(null) as Record<string, Kind>, {
  solid,
  thick: solid,
  dotted: { parts: [S], dash: [1, 1.5], css: 'dotted' },
  dashed: { parts: [S], dash: [4, 2], css: 'dashed' },
  dashSmallGap: { parts: [S], dash: [4, 1], css: 'dashed' },
  dotDash: { parts: [S], dash: [4, 2, 1, 2], near: 'dashed' },
  dotDotDash: { parts: [S], dash: [4, 2, 1, 2, 1, 2], near: 'dotted' },
  dashDotStroked: { parts: [S], dash: [3, 1, 1, 1], slant: 1, near: 'dashed' },
  inset: { parts: [S], css: 'inset' },
  outset: { parts: [S], css: 'outset' },
  threeDEmboss: { parts: [S], css: 'ridge' },
  threeDEngrave: { parts: [S], css: 'groove' },
  // (three equal parts, which is what CSS draws)
  double: { parts: [S, S, S], css: 'double' },
  triple: lines(S, S, S, S, S),
  thinThickSmallGap: lines(FINE, FINE, S),
  thickThinSmallGap: lines(S, FINE, FINE),
  thinThickThinSmallGap: lines(FINE, FINE, S, FINE, FINE),
  thinThickMediumGap: lines(HALF, HALF, S),
  thickThinMediumGap: lines(S, HALF, HALF),
  thinThickThinMediumGap: lines(HALF, HALF, S, HALF, HALF),
  thinThickLargeGap: lines(FINE, S, WIDE),
  thickThinLargeGap: lines(WIDE, S, FINE),
  thinThickThinLargeGap: lines(FINE, S, WIDE, S, FINE),
  wave: { parts: [[1, 1.5]], wave: 1.5, near: 'solid' },
  doubleWave: { parts: [[2, 3]], wave: 1.5, near: 'double' },
})

const kindOf = (style: string): Kind => KINDS[style] ?? solid

/** the name the model has for a `w:val` (those of page art, which are pictures, are drawn as a single line) */
export const styleOf = (val: string): string => (val === 'single' ? 'solid' : KINDS[val] ? val : 'solid')

const len = ([times, plus]: Len, sz: number) => times * sz + plus
const round = (v: number) => Math.round(v * 1000) / 1000

/** the whole thickness of a line of this kind with a `w:sz` of `sz` pt */
export const thickness = (style: string, sz: number): number => round(kindOf(style).parts.reduce((a, p) => a + len(p, sz), 0))

/** the `w:sz`, in pt, of a line of this kind that is `w` pt thick as a whole */
export function sizeOf(style: string, w: number): number {
  const { parts } = kindOf(style)
  const [times, plus] = parts.reduce(([t, p], x) => [t + x[0], p + x[1]], [0, 0])
  return Math.max(0, (w - plus) / times)
}

/** how many lines it is made of: of two borders as thick, the one of more lines is the heavier */
export const lineCount = (style: string): number => (style === 'doubleWave' ? 2 : (kindOf(style).parts.length + 1) / 2)

/** the order of `ST_Border`, which decides between two borders as heavy (17.4.66) */
const ORDER = Object.keys(KINDS)
export const styleRank = (style: string): number => ORDER.indexOf(style)

/** the style of CSS that says the same; undefined: it is drawn */
export const cssSays = (style: string): string | undefined => (KINDS[style] ? KINDS[style].css : 'solid')
/** the style of CSS nearest to it */
export const cssNear = (style: string): string => kindOf(style).css ?? kindOf(style).near ?? 'solid'

/** one line of those a border is made of */
export interface Strip {
  /** where it begins, from the outer side */
  at: number
  w: number
  /** the lengths of dashes and gaps */
  dash?: number[]
  wave?: number
  slant?: number
}

/** the lines of a border that is `w` thick */
export function strips(style: string, w: number): Strip[] {
  const kind = kindOf(style)
  const sz = sizeOf(style, w)
  if (kind.wave) {
    const n = style === 'doubleWave' ? 2 : 1
    const own = w / n
    return Array.from({ length: n }, (_, i) => ({ at: i * own, w: Math.max(0.25, own - kind.wave!), wave: kind.wave }))
  }
  if (kind.parts.length === 1) return [{ at: 0, w, ...(kind.dash ? { dash: kind.dash.map((d) => d * w) } : {}), ...(kind.slant ? { slant: kind.slant * w } : {}) }]
  const out: Strip[] = []
  let at = 0
  kind.parts.forEach((p, i) => {
    const own = len(p, sz)
    if (i % 2 === 0) out.push({ at, w: own })
    at += own
  })
  return out
}

/** the length after which a wavy line is the same again */
export const WAVE = 6

/** a wavy line along `length`, about `mid` */
export function wavePath(length: number, mid: number, amp: number, step = WAVE): Seg[] {
  const d: Seg[] = [{ k: 'M', x: 0, y: mid }]
  const half = step / 2
  // (a control point at 4/3 of the height reaches it)
  const h = (amp / 2) * (4 / 3)
  for (let x = 0, up = 1; x < length - 0.01; x += half, up = -up)
    d.push({ k: 'C', x1: x + half / 3, y1: mid - up * h, x2: x + (2 * half) / 3, y2: mid - up * h, x: x + half, y: mid })
  return d
}

export type LineSide = 'top' | 'right' | 'bottom' | 'left'

const svgs = new Map<string, string>()

/**
 * The layer of a CSS background that draws the border `style`, `w` pt thick, along a side of a box: of an element with a
 * transparent border as thick, or of one that stands over it.
 */
export function lineLayer(style: string, w: number, color: string, side: LineSide): string {
  const key = `${style} ${w} ${color} ${side}`
  const have = svgs.get(key)
  if (have) return have
  const list = strips(style, w)
  const period = list[0]?.wave ? WAVE : (list[0]?.dash?.reduce((a, b) => a + b, 0) ?? 8)
  const n = (v: number) => round(v)
  let shapes = ''
  for (const s of list) {
    if (s.wave) {
      const d = wavePath(period, s.at + (s.w + s.wave) / 2, s.wave).map((g) => (g.k === 'M' ? `M${n(g.x)} ${n(g.y)}` : g.k === 'C' ? `C${n(g.x1)} ${n(g.y1)} ${n(g.x2)} ${n(g.y2)} ${n(g.x)} ${n(g.y)}` : '')).join('')
      shapes += `<path d='${d}' fill='none' stroke='${color}' stroke-width='${n(s.w)}'/>`
      continue
    }
    let x = 0
    const dash = s.dash ?? [period, 0]
    const lean = s.slant ?? 0
    for (let i = 0; i < dash.length; x += dash[i] + dash[i + 1], i += 2)
      shapes += `<path d='M${n(x + lean)} ${n(s.at)}h${n(dash[i])}l${n(-lean)} ${n(s.w)}h${n(-dash[i])}z' fill='${color}'/>`
  }
  const across = side === 'left' || side === 'right'
  const [bw, bh] = across ? [w, period] : [period, w]
  // the outer side of the tile is its top: turned to the side it stands on
  const turn = side === 'top' ? '' : side === 'bottom' ? `matrix(1 0 0 -1 0 ${n(w)})` : side === 'left' ? 'matrix(0 1 1 0 0 0)' : `matrix(0 1 -1 0 ${n(w)} 0)`
  const svg = `<svg xmlns='http://www.w3.org/2000/svg' width='${n(bw)}' height='${n(bh)}' viewBox='0 0 ${n(bw)} ${n(bh)}' preserveAspectRatio='none'><g${turn ? ` transform='${turn}'` : ''}>${shapes}</g></svg>`
  const out = `url("data:image/svg+xml,${encodeURIComponent(svg)}") ${side === 'right' ? 'right' : 'left'} ${side === 'bottom' ? 'bottom' : 'top'} / ${n(bw)}pt ${n(bh)}pt ${across ? 'repeat-y' : 'repeat-x'} border-box`
  if (svgs.size > 500) svgs.clear()
  svgs.set(key, out)
  return out
}

/** the CSS color of a line, kept to what may stand in a URL of a style */
const safe = (color: string) => (/^#[0-9a-fA-F]{3,8}$/.test(color) || /^[a-zA-Z]+$/.test(color) ? color : '#000000')

/**
 * A line of the model on screen: the `border` of CSS, and where CSS has no such kind, the layer of a background that
 * draws it under a transparent one as thick (`side`: of which side of the box).
 */
export function screenLine(b: { w: number; style: string; color: string }, side: LineSide): { border: string; layer?: string } {
  const css = cssSays(b.style)
  // (CSS shows the two lines of `double` from 3 px on)
  if (css) return { border: `${css === 'double' ? Math.max(b.w, 2.25) : b.w}pt ${css} ${b.color}` }
  return { border: `${b.w}pt solid transparent`, layer: lineLayer(b.style, b.w, safe(b.color), side) }
}

/** a line of the model as it says it: `0.5pt solid #000000`; undefined: none */
export function parseLine(css: string | undefined): { w: number; style: string; color: string } | undefined {
  const m = /^([\d.]+)pt\s+(\w+)\s+(\S+)/.exec(css ?? '')
  return m ? { w: Number(m[1]), style: m[2], color: m[3] } : undefined
}

/** a line of the model as other programs take it: the nearest style of CSS */
export function plainLine(css: string): string {
  const b = parseLine(css)
  return b ? `${b.w}pt ${cssNear(b.style)} ${b.color}` : css
}
