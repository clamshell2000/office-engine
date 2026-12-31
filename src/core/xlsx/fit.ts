/**
 * How a number is shown in its cell, for the grid, the printed table and the PDF alike.
 *
 * As in Excel, a General number gives up decimals to fit the column, then goes scientific when its integer part does not
 * fit, and shows ### only when not even that fits. A number with a format of its own (1,234.50, 12%, 0.00) cannot
 * change: ###.
 *
 * Whether it fits is asked in the unit of the file: a column says how many digits of the workbook's font it holds, a
 * digit being a whole number of pixels (`digits.ts`), 7 in Calibri 11. Drawn, such a digit has 7.43 of them, and more in
 * the font that stands in for one that is missing. A number that fits the column its author gave it is shown, a little narrower
 * (`squeeze`) where the font in use needs more room than there is.
 */
import { columnPad, DIGIT_PX } from './digits'
import { formatGeneral } from './numfmt'
import { leanOf } from './slant'

/** px at the sides of a cell that a number leaves free on the page: it may use one of the three of each side */
export const NUMBER_PAD = 4
/** px a side of a cell keeps free by itself */
const SIDE_PAD = 3

/**
 * The width in px of a column of an imported text file whose longest text is `textPx` wide in the font drawn with: the
 * import's guess `w` where the text and the cell's padding (6 px) fit it, else wide enough (`ColInfo.fit`).
 */
export const widenedColumn = (textPx: number, w: number): number => (textPx + 6 > w ? textPx + 12 : w)

/** a number as the General format writes it: plain digits, a decimal sign (a point here), an exponent */
const PLAIN = /^-?(?:\d+\.?\d*|\.\d+)(?:E[+-]?\d+)?$/i

/**
 * Whether a number of this format is written as General writes it, in as many digits as there is room for. In a format of
 * several sections all those for numbers have to say so (which of them wrote the text is not known here).
 */
export function isGeneral(format: string | undefined): boolean {
  if (!format || format === 'General' || format === '@') return true
  if (!/general/i.test(format)) return false
  const sections = format.replace(/"[^"]*"|\\./g, '').split(';').slice(0, 3)
  return sections.every((s) => !s.trim() || /general/i.test(s)) && sections.some((s) => /general/i.test(s))
}

/**
 * The room along the text of a number in a cell of `w` × `h` px, turned by `rot` degrees (255: stacked), `line` px high.
 * `out`: it is not held by the cell's width (see `tiltsOut`). `digit`: px of a digit of the workbook's font.
 */
export function numberRoom(w: number, h: number, rot: number, line: number, out = false, digit = DIGIT_PX): number {
  if (!rot) return w - columnPad(digit)
  if (rot === 255) return h - 1
  const a = (Math.min(90, Math.abs(rot)) * Math.PI) / 180
  const [sin, cos] = [Math.sin(a), Math.cos(a)]
  const up = (h - 1 - line * cos) / sin
  return out || Math.abs(rot) >= 90 ? up : Math.min(up, (w - columnPad(digit) - line * sin) / cos)
}

/** whether a cell's tilted number goes out over the cells beside it, as its text does: one that starts at the left, on one line, or in a box that leans with it. The others are cut at the cell's edges. */
export const tiltsOut = (css: Record<string, string | number>): boolean => ((css.textAlign === 'left' || css.textAlign === 'justify') && !css.whiteSpace) || leanOf(css) !== 0

/** px an indented text has less than the width of its cell */
export function indentOf(css: Record<string, string | number>): number {
  const more = (v: string | number | undefined) => (v === undefined ? 0 : Math.max(0, parseFloat(String(v)) - SIDE_PAD))
  return more(css.paddingLeft) + more(css.paddingRight)
}

export interface Fitted {
  text: string
  /** drawn this many times as wide, to be whole in its cell */
  squeeze?: number
}

/**
 * `room`: see `numberRoom`; `box`: px the text may take on the page. `size`: the width of a text as drawn. `digit`: that
 * of a digit in the workbook's font, where `room` is a column's (a turned number has the height of its row, which is
 * in px of the page). `counts`: px such a digit counts for in the width of a column.
 */
export function fitNumber(text: string, room: number, box: number, size: (s: string) => number, general: boolean, digit = DIGIT_PX, decimal = '.', counts = DIGIT_PX): Fitted {
  const unit = Math.min(1, counts / digit)
  const fits = (s: string) => size(s) * unit <= room + 1e-6
  const shown = (s: string): Fitted => {
    const w = size(s)
    return w > box + 1e-6 && box > 0 ? { text: s, squeeze: box / w } : { text: s }
  }
  if (fits(text)) return shown(text)
  // fewer characters until it fits: the decimals go first, then the plain form for the scientific one
  const plain = text.replace(decimal, '.')
  if (general && PLAIN.test(plain)) {
    const v = Number(plain)
    for (let n = Math.min(text.length - 1, 21); n >= 1; n--) {
      const s = formatGeneral(v, n, decimal)
      if (s[0] === '#') break
      if (fits(s)) return shown(s)
    }
  }
  return { text: '#'.repeat(Math.max(1, Math.floor(box / Math.max(0.1, size('#')) + 1e-9))) }
}
