/**
 * How high the rows of a table are, on screen and in a PDF alike. The file says the least each may be; the rest comes
 * from the text, and a program works it out as it opens the file, from the rows alone: the height of the frame is not asked.
 */
import type { CellSpan } from './table-edges'

/**
 * The heights of `rows` (`h`: what the file says), given how high the cell at a row and a column needs to be (`need`:
 * its text and its margins; not asked of a cell that is covered). A row is as high as the cells that are its own need.
 * What a cell merged over several rows needs beyond them goes to the last of those, as in PowerPoint, whichever of them
 * is the highest, and once the rows above it are settled: so the cells that end first come first.
 */
export function rowHeights(rows: readonly { h: number; cells: readonly CellSpan[] }[], need: (ri: number, ci: number) => number): number[] {
  const out = rows.map((r) => r.h)
  const merged: { from: number; to: number; need: number }[] = []
  rows.forEach((r, from) =>
    r.cells.forEach((c, ci) => {
      if (c.hidden) return
      const to = Math.min(rows.length, from + c.rowSpan) - 1
      if (to > from) merged.push({ from, to, need: need(from, ci) })
      else out[from] = Math.max(out[from], need(from, ci))
    }),
  )
  merged.sort((a, b) => a.to - b.to)
  for (const { from, to, need } of merged) {
    let above = 0
    for (let i = from; i < to; i++) above += out[i]
    out[to] = Math.max(out[to], need - above)
  }
  return out
}
