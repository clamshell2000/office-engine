/**
 * Where a cell's text goes beyond its own cell, for the grid (`XlsxView`) and the printed pages (`draw.ts`) alike:
 * a line of text wider than its cell runs over the empty cells beside it, to the side its alignment leaves it on, as
 * far as the next cell that holds a value or a formula, or a merged cell; "center across selection" centres it over its cell and
 * the empty ones after it that are set the same way. A "Fill" text is repeated over its cell, and over the empty ones
 * after it that are set to Fill too. The gridlines a text runs over are not drawn. Each of the views measures the text
 * its own way.
 */
import { RTL } from '../bidi'
import { parseBorder } from './borders'
import { MAX_COL } from './limits'
import type { CellCss, CellOut, Merge } from './types'

/** whether a cell stops the text of its neighbours: it shows something, or holds a value or a formula though it shows nothing */
export const occupied = (cell: CellOut): boolean => cell[1] !== '' || !!cell[6]

/** the first index of `list` (in order) whose column is `c` or more */
export function firstFrom<T>(list: T[], c: number, col: (x: T) => number): number {
  let lo = 0
  let hi = list.length
  while (lo < hi) {
    const mid = (lo + hi) >> 1
    if (col(list[mid]) < c) lo = mid + 1
    else hi = mid
  }
  return lo
}

/** the columns of the cells that stop text, in order; `after`: only those past it */
export const stopsOf = (cells: CellOut[], after = -1): number[] => cells.filter((c) => c[0] > after && occupied(c)).map((c) => c[0]).sort((a, b) => a - b)

/** columns [c0, c1] of a row that are merged cells' */
export type Span = Pick<Merge, 'c0' | 'c1'>

/** the merged cells of a row as `textRoom` takes them: in order, those that overlap joined. Found once a row. */
export function mergedSpans(merges: Merge[]): Span[] {
  const out: Span[] = []
  for (const { c0, c1 } of [...merges].sort((a, b) => a.c0 - b.c0)) {
    const last = out[out.length - 1]
    if (last && c0 <= last.c1) last.c1 = Math.max(last.c1, c1)
    else out.push({ c0, c1 })
  }
  return out
}

/**
 * The columns a text of column `c` may run over: from the one after the nearest cell before it that stops text (`stops`,
 * see `stopsOf`) or merged cell of its row (`merged`, see `mergedSpans`), to the one before the next. Undefined under a
 * merged cell. Both lists are searched, not walked: it is asked of every cell of a row.
 */
export function textRoom(c: number, stops: number[], merged: Span[]): { left: number; right: number } | undefined {
  const k = firstFrom(stops, c, (x) => x)
  let left = k > 0 ? stops[k - 1] + 1 : 0
  let right = (stops[stops[k] === c ? k + 1 : k] ?? MAX_COL) - 1
  const next = firstFrom(merged, c + 1, (m) => m.c0)
  const before = merged[next - 1]
  if (before) {
    if (before.c1 >= c) return undefined
    left = Math.max(left, before.c1 + 1)
  }
  if (merged[next]) right = Math.min(right, merged[next].c0 - 1)
  return { left, right }
}

/**
 * Whether a cell reads right to left: as its format says (`readingOrder`), else, for a text, when its first character
 * that is not white space is a right-to-left one (ECMA-376 Part 1, §18.8.1). The grid and the PDF both go by it.
 */
export function readsRtl(css: CellCss | undefined, kind: number, text: string): boolean {
  if (css?.direction) return css.direction === 'rtl'
  if (kind !== 0) return false
  const first = text.search(/\S/)
  return first >= 0 && RTL.test(String.fromCodePoint(text.codePointAt(first)!))
}

/** the side a cell's text is at: its format's, else numbers right, logical values and errors centred, a text where it begins */
export const cellAlign = (css: CellCss | undefined, kind: number, text: string): string =>
  (css?.textAlign as string | undefined) ?? (kind === 1 ? 'right' : kind === 2 ? 'center' : readsRtl(css, kind, text) ? 'right' : 'left')

/**
 * Where a line of text `text` px wide starts, from the left of a box `w` px wide: a text stays anchored to the side of
 * its alignment when it does not fit (a right-aligned one shows its end). Centred across a selection, `w` is all of it.
 */
export const textStart = (align: string, w: number, text: number, padL: number, padR: number): number => (align === 'right' ? w - padR - text : align === 'center' ? (w - text) / 2 : padL)

/** whether a cell's text may go over the cells beside it: one line, not turned nor shrunk, and no number (###) */
export const mayRunOver = (css: CellCss | undefined, kind: number): boolean => kind !== 1 && !css?.textRotate && css?.whiteSpace !== 'pre-wrap' && !css?.shrinkToFit

/** whether a cell's text is centred across the selection */
export const centersAcross = (css: CellCss | undefined, kind: number): boolean => !!css?.centerAcross && mayRunOver(css, kind)

/** whether a cell's text is repeated to fill the room it has ("Fill") */
export const fills = (css: CellCss | undefined): boolean => !!css?.fillText && !css.textRotate && css.whiteSpace !== 'pre-wrap' && !css.shrinkToFit

/** how often a text is repeated at most: a narrow letter in a very wide cell */
const MAX_REPEAT = 1000

/** how often a "Fill" text `text` px wide is written in `room` px: whole copies only, and once at least */
export const fillTimes = (text: number, room: number): number => (text > 0 ? Math.max(1, Math.min(MAX_REPEAT, Math.floor((room + 0.5) / text))) : 1)

/**
 * Vertical Justify and Distributed: the px from the top of one line to the top of the next that puts the first of
 * `lines` lines of `line` px at the top of `room` px and the last at its bottom; undefined: one line, or no room to spread
 */
export const spreadPitch = (room: number, line: number, lines: number): number | undefined => (lines > 1 && room > lines * line ? (room - line) / (lines - 1) : undefined)

/** how many columns a "center across selection" is followed over (a whole row may be formatted so) */
const MAX_ACROSS = 1024

/**
 * The last column a text centred across the selection from column `c` is centred over (`set`: `fillText`, the last one
 * a "Fill" text is repeated over): those after it, up to `last` (the column before the next cell that holds something,
 * or before a merged cell), that are set the same way.
 */
export function acrossEnd(c: number, last: number, style: (c: number) => CellCss | undefined, set: 'centerAcross' | 'fillText' = 'centerAcross'): number {
  let end = c
  while (end < last && end - c < MAX_ACROSS && style(end + 1)?.[set]) end++
  return end
}

/** where a cell's line of text is seen (`textPlace`) */
export interface TextPlace {
  /** the first and the last column it may be seen over */
  left: number
  right: number
  /** it is centred across, or repeated over ("Fill"), its cell and those up to column `end` */
  end: number
  across?: 'centerAcross' | 'fillText'
}

/**
 * The one rule of the grid, the PDF and the web page for the columns the text of column `c` is seen over. `room`: the
 * columns it may run over (`textRoom`; undefined: a merged cell, or one with an icon, whose text stays in its cell).
 * `style`: the format of another column of the row. A number, a wrapped, turned or shrunk text stays in its cell too.
 */
export function textPlace(c: number, css: CellCss | undefined, kind: number, room: { left: number; right: number } | undefined, style: (c: number) => CellCss | undefined): TextPlace {
  if (!room || !mayRunOver(css, kind)) return { left: c, right: c, end: c }
  const across = css?.centerAcross ? 'centerAcross' : fills(css) ? 'fillText' : undefined
  const end = across ? acrossEnd(c, room.right, style, across) : c
  // (the copies of a "Fill" are never past the cells set to it)
  return across === 'fillText' ? { left: c, right: end, end, across } : { left: room.left, right: room.right, end, across }
}

/** how much smaller a text `text` px wide is set to fit `room` px ("Shrink to fit"); 1: as it is */
export const shrinkBy = (text: number, room: number): number => (text > room && room > 0 ? Math.max(0.2, room / text) : 1)

/**
 * The px a cell's box keeps free of its text at each side: the padding (more of it is an indent) and the width of the
 * cell's own borders. The grid draws a cell's text and measures it for its row's height in the same box.
 */
export function cellPads(css: CellCss | undefined): CellPads {
  // (found once a format: a sheet may hold a hundred thousand wrapped cells of one)
  let out = css && PADS.get(css)
  if (out) return out
  const side = (pad: 'paddingTop' | 'paddingRight' | 'paddingBottom' | 'paddingLeft', border: 'borderTop' | 'borderRight' | 'borderBottom' | 'borderLeft', own: number) =>
    parseFloat(String(css?.[pad] ?? own)) + (parseBorder(css?.[border])?.w ?? 0)
  out = { top: side('paddingTop', 'borderTop', 0), right: side('paddingRight', 'borderRight', 3), bottom: side('paddingBottom', 'borderBottom', 1), left: side('paddingLeft', 'borderLeft', 3) }
  if (css) PADS.set(css, out)
  return out
}
export type CellPads = Readonly<{ top: number; right: number; bottom: number; left: number }>
const PADS = new WeakMap<CellCss, CellPads>()

/**
 * The height a row needs for a cell whose text takes `text` px under the bottom padding of a cell without borders (as
 * the views measure wrapped and turned text): the borders and more padding above and below come on top.
 */
export const boxedHeight = (text: number, pads: CellPads): number => text + pads.top + pads.bottom - 1

/**
 * The columns after `left`, up to `right`, whose left gridline a text from `x0` to `x1` px runs over (`pos`: where a
 * column starts, in the same px).
 */
export function crossedColumns(left: number, right: number, x0: number, x1: number, pos: (c: number) => number): number[] {
  const out: number[] = []
  for (let c = left + 1; c <= right; c++) {
    const x = pos(c)
    if (x >= x1 - 0.5) break
    if (x > x0 + 0.5) out.push(c)
  }
  return out
}

/**
 * Whether a cell is drawn as a checkbox, and ticked: of a checkbox's format, holding TRUE or FALSE, or nothing (not a
 * formula that gives an empty text: `held`). Any other value is shown as it is. `kind` and `held` are those of `CellOut`.
 */
export function boxState(css: CellCss | undefined, kind: number, value: string, held?: unknown): boolean | undefined {
  if (!css?.checkbox) return undefined
  if (kind === 2 && (value === 'TRUE' || value === 'FALSE')) return value === 'TRUE'
  return value === '' && !held ? false : undefined
}
