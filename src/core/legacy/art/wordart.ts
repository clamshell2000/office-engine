import { P, type Props } from './props'

/**
 * WordArt of a binary file (shape types 136–175, `msosptText…`) as DrawingML: the warp that bends its text, and a text
 * size at which the unbent text stays inside its frame (a view that does not bend text shows it so).
 */

/** the warp (`a:prstTxWarp`) of each shape type, in the order of the types */
const WARPS = [
  'textPlain', 'textStop', 'textTriangle', 'textTriangleInverted', 'textChevron', 'textChevronInverted', 'textRingInside', 'textRingOutside',
  'textArchUp', 'textArchDown', 'textCircle', 'textButton', 'textArchUpPour', 'textArchDownPour', 'textCirclePour', 'textButtonPour',
  'textCurveUp', 'textCurveDown', 'textCascadeUp', 'textCascadeDown', 'textWave1', 'textWave2', 'textDoubleWave1', 'textWave4',
  'textInflate', 'textDeflate', 'textInflateBottom', 'textDeflateBottom', 'textInflateTop', 'textDeflateTop', 'textDeflateInflate', 'textDeflateInflateDeflate',
  'textFadeRight', 'textFadeLeft', 'textFadeUp', 'textFadeDown', 'textSlantUp', 'textSlantDown', 'textCanUp', 'textCanDown',
]
const FIRST = 136

type Value = (i: number, def: number) => number
/** a position in the shape's 21600 × 21600 space as a part of that side */
const of = (units: number) => (units / 21600) * 100000
/** an angle of the file (degrees, 16.16) as DrawingML's 60000ths of a degree in one turn */
const angle = (fixed: number) => ((((fixed / 65536) % 360) + 360) % 360) * 60000
const side = (def: number) => (v: Value) => [of(v(0, def))]
const wave = (v: Value) => [of(v(0, 1400)), of(v(1, 10800) - 10800)]
const arch = (def: number) => (v: Value) => [angle(v(0, def * 65536))]
/** an arch or ring with a width: its angle, and its inner radius as a part of the outer one */
const pour = (def: number) => (v: Value) => [angle(v(0, def * 65536)), (v(1, 5400) / 10800) * 100000]
/** a depth that the warp measures by the frame's shorter side, the file by its height */
const depth = (def: number) => (v: Value, w: number, h: number) => [(of(v(0, def)) * h) / Math.max(1, Math.min(w, h))]

/** the warp's guide values from the file's adjust values (each in the warp's own unit), for the types in `WARPS`' order */
const GUIDES: ((v: Value, w: number, h: number) => number[])[] = [
  side(10800), side(2700), side(10800), side(10800), side(5400), side(16200), side(13500), side(13500),
  arch(180), arch(0), arch(-179), arch(180), pour(180), pour(0), pour(-179), pour(180),
  side(9900), side(9900), side(9600), side(9600), wave, wave, wave, wave,
  side(2950), depth(8100), side(14700), depth(11500), side(6900), side(10100), side(6500), side(6050),
  side(7200), side(7200), side(7200), side(7200), side(12000), side(12000), side(18500), side(3100),
]

export const isTextShape = (spt: number) => spt >= FIRST && spt < FIRST + WARPS.length

/** `<a:prstTxWarp>` of a WordArt shape in a frame `w` × `h` (any unit) */
export function warpXml(spt: number, props: Props, w: number, h: number): string {
  if (!isTextShape(spt)) return ''
  const values = GUIDES[spt - FIRST]((i, def) => (props.get(P.adjustValue + i) ?? def) | 0, w, h)
  const gds = values.map((v, i) => `<a:gd name="${values.length === 1 ? 'adj' : `adj${i + 1}`}" fmla="val ${Math.round(Math.max(-2147483647, Math.min(2147483647, v))) || 0}"/>`)
  return `<a:prstTxWarp prst="${WARPS[spt - FIRST]}"><a:avLst>${gds.join('')}</a:avLst></a:prstTxWarp>`
}

/** about how wide a character is, in ems: WordArt is converted where no font can be measured */
function ems(ch: string): number {
  if (/[ .,:;'!|iIjl]/.test(ch)) return 0.3
  if (/[frt()[\]{}-]/.test(ch)) return 0.4
  if (/[mwMW@%]/.test(ch)) return 0.9
  // (CJK and other full-width characters)
  if (/[\u1100-\u115f\u2e80-\ua4cf\uac00-\ud7a3\uf900-\ufaff\ufe30-\ufe4f\uff00-\uff60\uffe0-\uffe6\u{1f300}-\u{1faff}\u{20000}-\u{3fffd}]/u.test(ch)) return 1
  return /\p{Lu}/u.test(ch) ? 0.72 : 0.56
}

/** the lines of a WordArt text */
export const artLines = (text: string) => text.replace(/[\r\n]+$/, '').split(/\r\n|\r|\n|\u000b/).slice(0, 100)

/** the text size (points) at which every line of `lines` stays inside a frame `w` × `h` points */
export function artSize(lines: string[], w: number, h: number, font = '', bold = false): number {
  const wide = (/black|impact|heavy|ultra/i.test(font) ? 1.2 : 1) * (bold ? 1.08 : 1)
  let longest = 0
  for (const line of lines) {
    let n = 0
    // (a text is measured as far as it can matter: one this long is at the smallest size already)
    for (const ch of line.slice(0, 10000)) n += ems(ch)
    longest = Math.max(longest, n)
  }
  // (a line takes 1.25 times its size)
  const tall = h / Math.max(1, lines.length) / 1.25
  return Math.min(tall, longest ? w / (longest * wide) : tall)
}
