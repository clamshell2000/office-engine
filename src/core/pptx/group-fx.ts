/**
 * The effects of a group (`grpSpPr/effectLst`) fall on what it shows as one picture: its elements stand one after
 * another in the slide's list, each saying which groups with effects hold it, and screen and PDF draw them together.
 */
import type { Box, GroupFx, SlideEl } from './types'

/** `els` as runs: those of one group at `depth` together, the others alone */
export function groupRuns(els: SlideEl[], depth: number): { fx?: GroupFx; from: number; to: number }[] {
  const out: { fx?: GroupFx; from: number; to: number }[] = []
  for (let from = 0, to = 1; from < els.length; from = to, to = from + 1) {
    const fx = els[from].grpFx?.[depth]
    while (fx && els[to]?.grpFx?.[depth]?.key === fx.key) to++
    out.push({ fx, from, to })
  }
  return out
}

/** the box around what `els` show, turned ones as they stand */
export function boundsOf(els: SlideEl[]): Box {
  let [x0, y0, x1, y1] = [Infinity, Infinity, -Infinity, -Infinity]
  for (const e of els) {
    if (e.t === 'shape' && e.unseen) continue
    const { x, y, w, h, rot = 0 } = e.box
    const r = (rot * Math.PI) / 180
    const [cos, sin] = [Math.abs(Math.cos(r)), Math.abs(Math.sin(r))]
    const [hw, hh] = [(w * cos + h * sin) / 2, (w * sin + h * cos) / 2]
    x0 = Math.min(x0, x + w / 2 - hw)
    y0 = Math.min(y0, y + h / 2 - hh)
    x1 = Math.max(x1, x + w / 2 + hw)
    y1 = Math.max(y1, y + h / 2 + hh)
  }
  return x1 >= x0 ? { x: x0, y: y0, w: x1 - x0, h: y1 - y0 } : { x: 0, y: 0, w: 0, h: 0 }
}
