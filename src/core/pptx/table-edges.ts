/**
 * The lines of a table's cells: one for each edge of the grid, so that the two cells beside it say the same, on screen
 * and in a PDF alike.
 */
import type { Stroke, TCell } from './types'

/** a part of the table style: every cell in it has the same one */
export interface StylePart {
  name: string
  /** later in the order Office gives the parts is higher */
  rank: number
  /** by the element's name (`top`, `insideH`…): the line, or undefined where it says there is none */
  sides: Map<string, Stroke | undefined>
}

/** what a cell says of the places it covers */
export interface CellSpan {
  colSpan: number
  rowSpan: number
  hidden: boolean
}

export interface EdgeCell {
  /** the parts it is in, all of it: a merged one where it reaches them */
  parts: StylePart[]
  /** what the cell itself says (`lnL`…): the key is there where it says something, a line or none */
  own: { left?: Stroke | undefined; right?: Stroke | undefined; top?: Stroke | undefined; bottom?: Stroke | undefined }
}

type Side = 'left' | 'right' | 'top' | 'bottom'
export interface CellEdges extends Record<Side, Stroke | undefined> {
  /** of a merged cell's side with more than one line along it: which one at which of the places it covers */
  pieces: { side: Side; at: number; stroke: Stroke }[]
}

/** the side of a part that faces the rest of the table: its line there is also the one where a merged cell reaches out of it */
const FACING: Record<string, Side | undefined> = { firstRow: 'bottom', lastRow: 'top', firstCol: 'right', lastCol: 'left' }

/** how many rows and columns each cell covers: no more than the cells that say they are covered, a file may claim any number */
export function spansOf(grid: CellSpan[][]): [rows: number, cols: number][][] {
  return grid.map((row, ri) =>
    row.map((c, ci) => {
      let [rows, cols] = [1, 1]
      while (rows < c.rowSpan && grid[ri + rows]?.[ci]?.hidden) rows++
      while (cols < c.colSpan && row[ci + cols]?.hidden) cols++
      return [rows, cols]
    }),
  )
}

/** a cell, and where it starts */
interface Place {
  cell: EdgeCell
  r: number
  c: number
}

/**
 * The line between two cells that touch along one column (or, `upright`, one row), `a` above `b` (in the column before
 * it); undefined: outside the table. As PowerPoint has it, one of the two says it and the other is not asked: the one
 * that starts later along the edge, `a` when they start together. Where that one says nothing the style does: the
 * highest part with a line, or none, for it. A part has its inner line between two of its cells and its side at its end.
 */
function between(a: Place | undefined, b: Place | undefined, upright: boolean): Stroke | undefined {
  const [before, after, inner] = upright ? (['right', 'left', 'insideV'] as const) : (['bottom', 'top', 'insideH'] as const)
  const second = !a || (b && (upright ? b.r > a.r : b.c > a.c))
  const own = (second ? b : a)?.cell.own ?? {}
  const side = second ? after : before
  if (side in own) return own[side]
  const [ofA, ofB] = [a?.cell.parts ?? [], b?.cell.parts ?? []]
  let out: { rank: number; line?: Stroke } | undefined
  for (const p of [...ofA, ...ofB]) {
    const [inA, inB] = [ofA.includes(p), ofB.includes(p)]
    const name = inA && inB ? inner : (a && b && FACING[p.name]) || (inA ? before : after)
    if (p.sides.has(name) && (!out || p.rank > out.rank)) out = { rank: p.rank, line: p.sides.get(name) }
  }
  return out?.line
}

/** the four lines of every cell (in the order of the file: `left` is the side of the column before) */
export function tableEdges(grid: EdgeCell[][], spans: [rows: number, cols: number][][]): CellEdges[][] {
  // the cell each place of the grid is shown by
  const origin: Place[][] = grid.map((row, r) => row.map((cell, c) => ({ cell, r, c })))
  spans.forEach((row, r) =>
    row.forEach(([rows, cols], c) => {
      const from = origin[r][c]
      if (from.r !== r || from.c !== c) return
      for (let y = r; y < r + rows; y++) for (let x = c; x < Math.min(grid[y].length, c + cols); x++) origin[y][x] = from
    }),
  )
  /** the line between rows `y - 1` and `y`, in column `x` */
  const across = (y: number, x: number) => between(origin[y - 1]?.[x], origin[y]?.[x], false)
  /** the line between columns `x - 1` and `x`, in row `y` */
  const down = (y: number, x: number) => between(origin[y]?.[x - 1], origin[y]?.[x], true)
  return grid.map((row, ri) =>
    row.map((_, ci) => {
      const [rows, cols] = spans[ri][ci]
      const pieces: CellEdges['pieces'] = []
      const side = (name: Side, n: number, line: (i: number) => Stroke | undefined) => {
        const all = Array.from({ length: n }, (_, i) => line(i))
        const first = JSON.stringify(all[0])
        if (all.every((s) => JSON.stringify(s) === first)) return all[0]
        all.forEach((stroke, at) => stroke && pieces.push({ side: name, at, stroke }))
        return undefined
      }
      return {
        top: side('top', cols, (i) => across(ri, ci + i)),
        bottom: side('bottom', cols, (i) => across(ri + rows, ci + i)),
        left: side('left', rows, (i) => down(ri + i, ci)),
        right: side('right', rows, (i) => down(ri + i, ci + cols)),
        pieces,
      }
    }),
  )
}

/** a line of a table from one line of its grid to another: `upright`, before column `line`, from row `from` to `to`; else above row `line` */
export interface GridLine {
  upright: boolean
  line: number
  from: number
  to: number
  stroke: Stroke
}

/**
 * The rows of a table for a view that gives a cell one line a side: where a merged cell has several along one, no cell
 * has any along that line of the grid, and the lines there are said apart, to be drawn over the table.
 */
export function loosened<R extends { cells: TCell[] }>(rows: R[], rtl?: boolean): { rows: R[]; lines: GridLine[] } {
  if (!rows.some((r) => r.cells.some((c) => c.pieces))) return { rows, lines: [] }
  const spans = spansOf(rows.map((r) => r.cells))
  const SIDES = ['bt', 'bb', 'bl', 'br'] as const
  /** the line of the grid a side is on, and the places along it */
  const on = (ri: number, ci: number, side: (typeof SIDES)[number]) => {
    const [h, w] = spans[ri][ci]
    if (side === 'bt' || side === 'bb') return { key: `h${side === 'bt' ? ri : ri + h}`, from: ci, n: w }
    return { key: `v${(side === 'bl') === !rtl ? ci : ci + w}`, from: ri, n: h }
  }
  const loose = new Map<string, (Stroke | undefined)[]>()
  rows.forEach((r, ri) => r.cells.forEach((c, ci) => c.pieces?.forEach((p) => loose.set(on(ri, ci, p.side).key, []))))
  const bare = rows.map((r, ri) => ({
    ...r,
    cells: r.cells.map((c, ci) => {
      if (c.hidden) return c
      const out = { ...c }
      for (const side of SIDES) {
        const { key, from, n } = on(ri, ci, side)
        const along = loose.get(key)
        if (!along) continue
        for (let i = 0; i < n; i++) along[from + i] ??= c[side] ?? c.pieces?.find((p) => p.side === side && p.at === i)?.stroke
        out[side] = undefined
      }
      return out
    }),
  }))
  const lines: GridLine[] = []
  for (const [key, along] of loose) {
    let last: GridLine | undefined
    along.forEach((stroke, i) => {
      if (stroke && last?.to === i && JSON.stringify(last.stroke) === JSON.stringify(stroke)) last.to++
      else if (stroke) lines.push((last = { upright: key[0] === 'v', line: Number(key.slice(1)), from: i, to: i + 1, stroke }))
    })
  }
  return { rows: bare, lines }
}
