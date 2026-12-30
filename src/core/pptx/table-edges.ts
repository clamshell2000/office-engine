/**
 * The lines of a table's cells: one for each edge of the grid, so that the two cells beside it say the same, on screen
 * and in a PDF alike.
 */
import type { Stroke } from './types'

/** a part of the table style, and the rows and columns it covers: its sides are around those, `insideH`/`insideV` in them */
export interface StylePart {
  /** later in the order Office gives the parts is higher */
  rank: number
  rows: [number, number]
  cols: [number, number]
  /** by the element's name (`top`, `insideH`…): the line, or undefined where it says there is none */
  sides: Map<string, Stroke | undefined>
}

export interface EdgeCell {
  parts: StylePart[]
  /** what the cell itself says (`lnL`…): the key is there where it says something, a line or none */
  own: { left?: Stroke | undefined; right?: Stroke | undefined; top?: Stroke | undefined; bottom?: Stroke | undefined }
  colSpan: number
  rowSpan: number
  hidden: boolean
}

type Side = 'left' | 'right' | 'top' | 'bottom'
interface Said {
  rank: number
  line?: Stroke
}
/** above every part of a style */
const OWN = 1000

/** what cell `(ri, ci)` of the grid says of its side; the cell that covers it, if it is merged, says what is its own */
function say(cell: EdgeCell, origin: EdgeCell, ri: number, ci: number, side: Side): Said | undefined {
  if (side in origin.own) return { rank: OWN, line: origin.own[side] }
  if (side in cell.own) return { rank: OWN, line: cell.own[side] }
  let out: Said | undefined
  for (const p of cell.parts) {
    const at = side === 'top' ? ri === p.rows[0] : side === 'bottom' ? ri === p.rows[1] : side === 'left' ? ci === p.cols[0] : ci === p.cols[1]
    const name = at ? side : side === 'top' || side === 'bottom' ? 'insideH' : 'insideV'
    if (p.sides.has(name) && (!out || p.rank >= out.rank)) out = { rank: p.rank, line: p.sides.get(name) }
  }
  return out
}

/** of the two cells beside an edge: the higher part; among equals a line before none, then the wider, then the first */
function one(a: Said | undefined, b: Said | undefined): Stroke | undefined {
  if (!a || !b) return (a ?? b)?.line
  if (a.rank !== b.rank) return (a.rank > b.rank ? a : b).line
  if (!a.line || !b.line) return a.line ?? b.line
  return b.line.w > a.line.w ? b.line : a.line
}

/** the four lines of every cell (in the order of the file: `left` is the side of the column before) */
export function tableEdges(grid: EdgeCell[][]): Record<Side, Stroke | undefined>[][] {
  const nRows = grid.length
  // the cell each place of the grid is shown by
  const origin: EdgeCell[][] = grid.map((r) => [...r])
  // a span goes no further than the cells that say they are covered: a file may claim any number
  const spans = grid.map((row, ri) =>
    row.map((c, ci) => {
      let [rows, cols] = [1, 1]
      while (rows < c.rowSpan && grid[ri + rows]?.[ci]?.hidden) rows++
      while (cols < c.colSpan && row[ci + cols]?.hidden) cols++
      return [rows, cols]
    }),
  )
  for (let ri = 0; ri < nRows; ri++) {
    for (let ci = 0; ci < grid[ri].length; ci++) {
      const c = grid[ri][ci]
      if (c.hidden) continue
      const [rows, cols] = spans[ri][ci]
      for (let y = ri; y < ri + rows; y++) for (let x = ci; x < Math.min(grid[y].length, ci + cols); x++) origin[y][x] = c
    }
  }
  const at = (ri: number, ci: number, side: Side) => (grid[ri]?.[ci] ? say(grid[ri][ci], origin[ri][ci], ri, ci, side) : undefined)
  /** the line between rows `y - 1` and `y`, in column `x` */
  const across = (y: number, x: number) => one(at(y - 1, x, 'bottom'), at(y, x, 'top'))
  /** the line between columns `x - 1` and `x`, in row `y` */
  const down = (y: number, x: number) => one(at(y, x - 1, 'right'), at(y, x, 'left'))
  return grid.map((row, ri) =>
    row.map((_, ci) => {
      const [rows, cols] = spans[ri][ci]
      // A merged cell has one line a side. Where the places along it differ and each cell beyond draws its own, it has
      // none of its own to hide them with.
      const side = (n: number, line: (i: number) => Stroke | undefined, beyond: (i: number) => EdgeCell | undefined, span: 'colSpan' | 'rowSpan') => {
        const all = Array.from({ length: n }, (_, i) => line(i))
        const first = JSON.stringify(all[0])
        if (all.every((s) => JSON.stringify(s) === first)) return all[0]
        const drawn = all.every((_, i) => {
          const b = beyond(i)
          return !!b && !b.hidden && b[span] <= 1
        })
        return drawn ? undefined : all.find((s) => s)
      }
      return {
        top: side(cols, (i) => across(ri, ci + i), (i) => grid[ri - 1]?.[ci + i], 'colSpan'),
        bottom: side(cols, (i) => across(ri + rows, ci + i), (i) => grid[ri + rows]?.[ci + i], 'colSpan'),
        left: side(rows, (i) => down(ri + i, ci), (i) => grid[ri + i]?.[ci - 1], 'rowSpan'),
        right: side(rows, (i) => down(ri + i, ci + cols), (i) => grid[ri + i]?.[ci + cols], 'rowSpan'),
      }
    }),
  )
}
