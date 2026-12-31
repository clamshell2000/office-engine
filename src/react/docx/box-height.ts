/**
 * How high the text boxes that fit their text are, as the browser lays them out. A box in a table cell takes room of the
 * cell's text, which has to be known before that is laid out: the box, wherever it is drawn (while measuring first),
 * says it here, and the paragraph it stands in asks here. Kept by what the box holds, which typing beside it leaves as it
 * is: a box is laid out once for it, not once for each letter.
 */
import type { Block, Inline } from '../../core/docx/types'

type Box = Extract<Inline, { t: 'box' }>

/** by the box's text, for each width it stands in */
const known = new WeakMap<Block[], Map<number, number>>()
const asking = new WeakMap<Block[], Set<() => void>>()

/** its height (px); undefined: it has not been laid out */
export const boxHeight = (x: Box): number | undefined => known.get(x.blocks)?.get(x.w)

/**
 * A box says how high it is. `measured`: while measuring, which the pages are cut by; one on a page is heard only where
 * nothing is known (its page number may make it another height than the pages count on).
 */
export function sayHeight(x: Box, h: number, measured: boolean): void {
  const was = boxHeight(x)
  if (!h || (was !== undefined && (!measured || Math.abs(was - h) < 0.05))) return
  if (!known.has(x.blocks)) known.set(x.blocks, new Map())
  known.get(x.blocks)!.set(x.w, h)
  for (const heard of [...(asking.get(x.blocks) ?? [])]) heard()
}

/** `heard` is called when the box is another height than it was */
export function onHeight(x: Box, heard: () => void): () => void {
  let all = asking.get(x.blocks)
  if (!all) asking.set(x.blocks, (all = new Set()))
  all.add(heard)
  return () => void all.delete(heard)
}
