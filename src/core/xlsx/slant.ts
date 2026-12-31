/**
 * Cells whose borders and fill lean with their text, for the grid (`XlsxView`), the web page (`print.tsx`) and the
 * printed pages (`draw.ts`) alike.
 *
 * Excel slants the box of a cell that has tilted text and a border: the bottom edge stays on the column, the top one is
 * moved along the text. Seen in Excel's own pictures for angles over 0. For those under 0 nothing was found but the rule
 * LibreOffice imports such a file by, which is the same: the bottom edge stays, the top one goes the other way.
 * A cell that is empty, without a border, stacked, turned by 90°, or merged stays upright.
 */
import { lineOf, type Side } from './borders'
import type { CellCss } from './types'

const SIDES: Side[] = ['borderTop', 'borderBottom', 'borderLeft', 'borderRight']
const LEANS = new WeakMap<CellCss, number>()

/** the degrees of a text that is tilted, not stacked and not turned by a right angle; else 0 */
export function tiltOf(css: CellCss | undefined): number {
  const rot = Number(css?.textRotate ?? 0)
  return Math.abs(rot) < 90 ? rot : 0
}

/** the degrees the box of a cell with a text leans by in this format, 0 where it is upright */
export function leanOf(css: CellCss | undefined): number {
  if (css?.textRotate === undefined) return 0
  let rot = LEANS.get(css)
  // (a checkbox is a box, not a text)
  if (rot === undefined) LEANS.set(css, (rot = !css.checkbox && SIDES.some((side) => lineOf(css, side)) ? tiltOf(css) : 0))
  return rot
}

/** how far the top edge of a leaning box `h` px high is right of its bottom one (under 0: left) */
export const leanBy = (rot: number, h: number): number => h / Math.tan((rot * Math.PI) / 180)

/**
 * The middle of a text of `width` × `line` px in a leaning box: `x` from the left end of the box's bottom edge, `up` px
 * above that edge. The box is `w` px wide and `h` high; the text is aligned along the bottom edge and along the slant.
 */
export function leanText(rot: number, w: number, h: number, width: number, line: number, align: 'left' | 'center' | 'right', valign: 'top' | 'center' | 'bottom', padL: number, padR: number): { x: number; up: number } {
  const a = (Math.abs(rot) * Math.PI) / 180
  // (the room of the turned text: its height, and what its line takes of the bottom edge)
  const high = width * Math.sin(a) + line * Math.cos(a)
  const across = line / Math.sin(a)
  const up = valign === 'top' ? h - high / 2 : valign === 'center' ? h / 2 : high / 2 + 1
  const foot = align === 'left' ? padL + across / 2 : align === 'right' ? w - padR - across / 2 : w / 2
  return { x: foot + up / Math.tan((rot * Math.PI) / 180), up }
}
