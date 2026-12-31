import type { Paragraph } from './types'

/**
 * The decimal tab stop that a paragraph of a table cell stands at without a tab character: Word sets a column of numbers
 * by it. It is the first stop of a paragraph that begins at its left and has no tab of its own (pt from the text margin). Not in a
 * list item, whose number stands first, nor in a right-to-left paragraph.
 */
export function cellDecimal(p: Paragraph): number | undefined {
  const { ps } = p
  const stop = ps.tabs?.find((t) => t.a !== 'clear')
  if (stop?.a !== 'decimal' || p.marker || p.code !== undefined || ps.bidi || ps.cap || (ps.align && ps.align !== 'left' && ps.align !== 'justify')) return undefined
  return p.runs.some((x) => (x.t === 'text' || x.t === 'ref') && (x.text.includes('\t') || (x.t === 'ref' && !!x.ptab))) ? undefined : stop.pos
}
