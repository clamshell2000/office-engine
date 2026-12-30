/**
 * Changes of one table made at the same time: a row put in by one, a column by another, cells merged, a fill set.
 *
 * A change of a table holds the table as it left it (`next`), and what of it it found (`was`, a `Shape`). What differs
 * between the two is the change, and `mergeTable` makes it on the table as it is by now (`cur`): the same on every copy,
 * as each has the same table when the change is made there. Undo goes the same way, from the table a step left to the one
 * it found. Rows and columns are known by their names (`named` of tables.ts), cells by where they stand in those, and what
 * a cell holds goes with the cell. The rules:
 *   - a row or column put in stands after the one it was put after; one taken out is gone, with what anybody put in it;
 *   - where a new row crosses somebody else's new column stands an empty cell;
 *   - a merged cell goes on through the rows and columns put in inside it. Cells are not merged where one of them was
 *     merged with others meanwhile, and a merged cell that was is not split: the first change counts;
 *   - of the look of a cell, a row or the table, what a change says of it counts, each side of its border on its own;
 *   - a table keeps a row and a column: taking out the last one that is left does nothing.
 */
import { columnsOf, isHidden, placeCells } from '../../core/docx/table-look'
import type { Block, Paragraph, Table, TableCell, TableRow } from '../../core/docx/types'
import { runsText, type RRun } from '../edit/rich'
import type { Into } from './cells'
import { blankPara, colIds, rowIds, scaleCols } from './tables'

/** a paragraph in a cell, by its id, or a table in it, by the paragraphs that one holds */
type Held = number | number[]
interface ShapeCell extends Omit<TableCell, 'blocks'> {
  has: Held[]
}
interface ShapeRow extends Omit<TableRow, 'cells'> {
  cells: ShapeCell[]
}
/** a table without what its cells hold: what of it a change found */
export interface Shape extends Omit<Table, 't' | 'rows' | 'look'> {
  rows: ShapeRow[]
}
/** as it is sent, with the table as the change left it: a row that is the same there by its place in that one */
export interface SentShape extends Omit<Shape, 'rows'> {
  rows: (number | ShapeRow)[]
}
/** what a change says of the paragraphs in the cells: see `set`, `put` and `into` of `DocxOp` */
export interface CellsTold {
  set: ReadonlySet<number>
  put: ReadonlySet<number>
  into: ReadonlyMap<number, Into>
}

/** the paragraphs in table `t`, those of the tables in its cells too */
const inside = (t: Table): number[] => t.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.flatMap((b) => (b.t === 'p' ? (b.pid === undefined ? [] : [b.pid]) : b.t === 'tbl' ? inside(b) : []))))
const held = (blocks: Block[]): Held[] => blocks.flatMap((b): Held[] => (b.t === 'p' ? (b.pid === undefined ? [] : [b.pid]) : b.t === 'tbl' ? [inside(b)] : []))

const shapeRow = ({ cells, ...row }: TableRow): ShapeRow => ({ ...row, cells: cells.map(({ blocks, ...c }) => ({ ...c, has: held(blocks) })) })
export function tableShape({ t: _, look: __, rows, ...t }: Table): Shape {
  return { ...t, rows: rows.map(shapeRow) }
}

/** the shape of `t` to be sent with `next`, what a change made of it */
export function sentShape({ t: _, look: __, ...t }: Table, next: Table): SentShape {
  const at = new Map(rowIds(next).map((id, i) => [id, i]))
  const ids = rowIds(t)
  const same = (a: TableRow, b: TableRow) =>
    a.cells.length === b.cells.length && a.cells.every((c, k) => c === b.cells[k]) && [...Object.keys(a), ...Object.keys(b)].every((k) => k === 'cells' || k === 'id' || a[k as keyof TableRow] === b[k as keyof TableRow])
  return {
    ...t,
    rows: t.rows.map((r, i) => {
      const k = at.get(ids[i])
      return k !== undefined && same(r, next.rows[k]) ? k : shapeRow(r)
    }),
  }
}

const isObj = (x: unknown): x is Record<string, unknown> => typeof x === 'object' && x !== null && !Array.isArray(x)

/** the shape as it was; undefined: it makes no sense */
export function readShape(sent: SentShape, next: Table): Shape | undefined {
  if (!isObj(sent) || !Array.isArray(sent.rows) || !Array.isArray(sent.cols)) return undefined
  const ids = rowIds(next)
  const rows: ShapeRow[] = []
  for (const r of sent.rows) {
    if (typeof r === 'number') {
      if (!next.rows[r]) return undefined
      rows.push({ ...shapeRow(next.rows[r]), id: ids[r] })
    } else if (isObj(r) && Array.isArray(r.cells) && r.cells.every((c) => isObj(c) && Array.isArray(c.has) && Number.isFinite(c.colSpan) && Number.isFinite(c.rowSpan))) rows.push(r)
    else return undefined
  }
  return { ...sent, rows }
}

/** what is said of the shape of a table, for telling two apart: with a look, not what comes of that and the place of a cell */
function frame(t: Shape | Table, look: boolean): string {
  const cell = (c: TableCell | ShapeCell) => [c.colSpan, c.rowSpan, c.own, c.set, c.tc, c.turn, c.cross, look && !c.set?.shd ? 0 : c.shd, look && !c.set?.vAlign ? 0 : c.vAlign, look ? 0 : c.borders]
  const ids = rowIds(t)
  return JSON.stringify([colIds(t), t.cols, t.fit, t.align, t.indL, t.w, t.rows.map((r, i) => [ids[i], r.before ?? 0, r.h, r.exact, r.header, r.hidden ?? false, r.cantSplit, r.tc, (r.cells as (TableCell | ShapeCell)[]).map(cell)])])
}

/** whether each cell of `cur`, framed as `was`, is still the one there was: a cell is known by its paragraphs */
const sameCells = (was: Shape, cur: Table): boolean =>
  was.rows.every((r, ri) =>
    r.cells.every((c, ci) => {
      const now = new Set(held(cur.rows[ri].cells[ci].blocks).flat())
      return !c.has.length || c.has.flat().some((pid) => now.has(pid))
    }),
  )

/** where a cell is in its table: its first row, its place there, its first column, and how many of both it covers */
interface Spot {
  ri: number
  ci: number
  g: number
  down: number
  span: number
}
interface Grid {
  rows: number[]
  cols: number[]
  rowAt: Map<number, number>
  colAt: Map<number, number>
  cells: Spot[]
  /** row × columns + column → the cell there, or -1 */
  at: Int32Array
}
/** the places a table may have here (Word's have 63 columns at most): more, and the change is not put together with others */
const MOST_PLACES = 1_000_000
/** how far a cell is looked for that one to be made is like */
const NEAR = 64

/** undefined: rows or columns of one name, cells one over the other, too many */
function gridOf(t: Shape | Table): Grid | undefined {
  const all = t.rows as { cells: (TableCell | ShapeCell)[]; before?: number }[]
  const width = columnsOf(t.cols.length, all)
  if (width * all.length > MOST_PLACES) return undefined
  const [rows, cols] = [rowIds(t), colIds(t, width)]
  const [rowAt, colAt] = [rows, cols].map((ids) => new Map(ids.map((id, i) => [id, i])))
  if (rowAt.size < rows.length || colAt.size < width) return undefined
  const at = new Int32Array(rows.length * width).fill(-1)
  const cells: Spot[] = []
  let ok = true
  placeCells(all, (c, ri, ci, g) => {
    const spot = { ri, ci, g, down: Math.max(1, Math.min(c.rowSpan, rows.length - ri)), span: Math.max(1, Math.min(c.colSpan, width - g)) }
    for (let r = ri; r < ri + spot.down; r++)
      for (let k = g; k < g + spot.span; k++) {
        ok &&= at[r * width + k] < 0
        at[r * width + k] = cells.length
      }
    cells.push(spot)
  })
  return ok ? { rows, cols, rowAt, colAt, cells, at } : undefined
}

/** the rows (or columns) `now` with those taken out that are in `was` and not in `next`, but for `stay`, and those put in that are new in `next` */
function lines(was: number[], next: number[], now: number[], stay?: Set<number>): number[] {
  const [had, has] = [new Set(was), new Set(next)]
  const kept = now.filter((id) => has.has(id) || !had.has(id) || stay?.has(id))
  const [at, there] = [new Map(kept.map((id, i) => [id, i])), new Set(now)]
  /** by a place in `kept`, those put in before the one there */
  const put = new Map<number, number[]>()
  const fill = (made: number[], from: number | undefined, to: number) => {
    const lo = from === undefined ? 0 : from + 1
    // (they stand after the line they were put after; where nothing before them is left, before the one that follows)
    let place = from === undefined ? to : lo
    // (between the two may stand some this change knows nothing of: those that were in the table from the start, as when
    // two people bring back a row each, stand as they did there, see `named`)
    const old = made.some((id) => id < 0) ? kept.slice(lo, to).flatMap((id, i) => (id < 0 ? [[id, lo + i]] : [])) : []
    let [k, first] = [0, true]
    for (const id of made) {
      if (id < 0 && old.length) {
        while (k < old.length && old[k][0] > id) k++
        const here = k < old.length ? old[k][1] : old[old.length - 1][1] + 1
        place = first ? here : Math.max(place, here)
      }
      first = false
      const list = put.get(place)
      if (list) list.push(id)
      else put.set(place, [id])
    }
  }
  let from: number | undefined
  let made: number[] = []
  for (const id of next) {
    const i = at.get(id)
    if (i === undefined) {
      if (!had.has(id) && !there.has(id)) made.push(id)
      continue
    }
    if (made.length) fill(made, from, Math.max(i, (from ?? -1) + 1))
    ;[from, made] = [i, []]
  }
  if (made.length) fill(made, from, kept.length)
  return [...kept.flatMap((id, i) => [...(put.get(i) ?? []), id]), ...(put.get(kept.length) ?? [])]
}

interface Rect {
  r0: number
  r1: number
  g0: number
  g1: number
}
/** what a cell of the result is made of: a cell of `cur` (`u`) or a new one of `next` (`n`), at a place, with blocks */
interface Part {
  r: number
  g: number
  u?: number
  blocks: Block[]
}
interface Region extends Rect {
  parts: Part[]
  /** the cell of `next` whose change of look it takes; none: that of the first place it has there */
  n?: number
  gone?: true
}

const CELL = ['own', 'src', 'w', 'shd', 'vAlign', 'turn', 'cross', 'borders', 'pad', 'set', 'made', 'tc'] as const
const ROW = ['src', 'made', 'h', 'exact', 'header', 'tc', 'hidden', 'cantSplit'] as const
const TABLE = ['alt', 'fit', 'align', 'indL', 'bidi', 'w'] as const
/** what is made of parts that are each said on their own: the sides of a border, what of a cell is set */
const OF_PARTS = new Set<string>(['own', 'borders', 'mar', 'set'])

/** `now` with what differs between `was` and `next` of `keys` */
function changed<T extends object>(was: object, next: object, now: T, keys: readonly string[]): T {
  const of = (x: object, k: string) => (Object.hasOwn(x, k) ? (x as Record<string, unknown>)[k] : undefined)
  let out = now
  for (const k of keys) {
    const [a, b] = [of(was, k), of(next, k)]
    if (a === b || JSON.stringify(a) === JSON.stringify(b)) continue
    const parts = OF_PARTS.has(k) && isObj(b)
    const v = parts ? changed(isObj(a) ? a : {}, b, (isObj(of(now, k)) ? of(now, k) : {}) as object, [...new Set([...Object.keys(isObj(a) ? a : {}), ...Object.keys(b)])].filter((x) => x !== '__proto__')) : b
    if (out === now) out = { ...now }
    if (v === undefined) delete (out as Record<string, unknown>)[k]
    else (out as Record<string, unknown>)[k] = v
  }
  return out
}

/** an id for the paragraph of a cell that every copy makes for itself: the same on each, above those that are given (see `setSite`) */
function idFor(...of: (number | undefined)[]): number {
  let [a, b] = [0xdeadbeef, 0x41c6ce57]
  for (const ch of of.join(':')) {
    const c = ch.charCodeAt(0)
    a = Math.imul(a ^ c, 2654435761)
    b = Math.imul(b ^ c, 1597334677)
  }
  const x = Math.imul(a ^ (a >>> 16), 2246822507) ^ Math.imul(b ^ (b >>> 13), 3266489909)
  const y = Math.imul(b ^ (b >>> 16), 2246822507) ^ Math.imul(a ^ (a >>> 13), 3266489909)
  return 2 ** 52 + (y & 0xfffff) * 2 ** 32 + (x >>> 0)
}

/** an empty paragraph for a cell beside one that holds `like`, as a command makes it (see `DocxEditor.cellPara`) */
const blankLike = (p: Paragraph | undefined, pid: number): Paragraph => ({
  t: 'p', ps: p?.ps ?? {}, runs: [], markSz: p?.markSz, markFont: p?.markFont, pid, from: p && (p.from ?? p.pid), orig: [], edited: true, pd: { ...p?.pd, pageBreak: false }, sid: p?.sid,
})

/**
 * `cur` with the change that made `next` of `was`. Undefined: the table is still as the change found it, `next` is what
 * it is to be (but for what the cells hold: see `keepCells`); or it cannot be said (what a peer sent makes no sense, a table of millions of cells).
 */
export function mergeTable(was: Shape, next: Table, cur: Table, told: CellsTold): Table | undefined {
  // (a grid of placeholders: a change starts from the widths the table has on the page, the same on every copy)
  if (cur.fit && !was.fit && cur.cols.length === was.cols.length) cur = { ...cur, cols: was.cols, fit: undefined }
  if (frame(was, !!cur.look) === frame(cur, !!cur.look) && sameCells(was, cur)) return undefined
  const [W, N, C] = [was, next, cur].map(gridOf)
  if (!W || !N || !C) return undefined

  // ------------------------------------------------ rows and columns
  const colsGone = new Set(W.cols.filter((id) => !N.colAt.has(id)))
  /** the cells that start in each row of `was` */
  const starts = W.rows.map((): Spot[] => [])
  for (const s of W.cells) starts[s.ri].push(s)
  // (a row with no cell left once its column was taken out went with it: it stays where somebody gave it another)
  const emptied = new Set(!colsGone.size ? [] : W.rows.filter((id, ri) => !N.rowAt.has(id) && starts[ri].every((s) => W.cols.slice(s.g, s.g + s.span).every((g) => colsGone.has(g)))))
  const rows = lines(W.rows, N.rows, C.rows, emptied)
  const cols = lines(W.cols, N.cols, C.cols)
  if (!rows.length || !cols.length) return cur
  const width = cols.length
  if (width * rows.length > MOST_PLACES) return undefined
  const [rowTo, colTo] = [rows, cols].map((ids) => new Map(ids.map((id, i) => [id, i])))
  const maps = (g: Grid) => [g.rows.map((id) => rowTo.get(id) ?? -1), g.cols.map((id) => colTo.get(id) ?? -1)] as const
  const [toC, toN] = [maps(C), maps(N)]
  /** where a cell stands in the result; undefined: nowhere, all its rows or all its columns are gone */
  const rectOf = ([rowsTo, colsTo]: readonly [number[], number[]], s: Spot): Rect | undefined => {
    const [r, g] = [rowsTo.slice(s.ri, s.ri + s.down), colsTo.slice(s.g, s.g + s.span)].map((x) => x.filter((i) => i >= 0))
    return r.length && g.length ? { r0: Math.min(...r), r1: Math.max(...r), g0: Math.min(...g), g1: Math.max(...g) } : undefined
  }
  /** the cells of `b` at the places of cell `s` of `a` that `b` has; -1: a place without a cell */
  const seenIn = (a: Grid, s: Spot, b: Grid): Set<number> => {
    const out = new Set<number>()
    for (let r = s.ri; r < s.ri + s.down; r++) {
      const ri = b.rowAt.get(a.rows[r])
      if (ri === undefined) continue
      for (let k = s.g; k < s.g + s.span; k++) {
        const g = b.colAt.get(a.cols[k])
        if (g !== undefined) out.add(b.at[ri * b.cols.length + g])
      }
    }
    return out
  }
  const cellIn = (t: Table, s: Spot) => t.rows[s.ri].cells[s.ci]

  // ------------------------------------------------ which places are one cell
  const regions: Region[] = []
  const owner = new Int32Array(rows.length * width).fill(-1)
  const placesOf = (x: Rect): number[] => {
    const out: number[] = []
    for (let r = x.r0; r <= x.r1; r++) for (let g = x.g0; g <= x.g1; g++) out.push(r * width + g)
    return out
  }
  const paint = (k: number) => placesOf(regions[k]).forEach((i) => (owner[i] = k))
  const owners = (x: Rect) => new Set(placesOf(x).flatMap((i) => (owner[i] < 0 ? [] : [owner[i]])))
  const add = (x: Region) => (regions.push(x), paint(regions.length - 1))

  // the cells there are, over the rows and columns put in between theirs
  const regionOf = C.cells.map((s, u) => {
    const x = rectOf(toC, s)
    return x ? regions.push({ ...x, parts: [{ r: x.r0, g: x.g0, u, blocks: cellIn(cur, s).blocks }] }) - 1 : -1
  })
  /** places of cells the change took out alone, their row and their column staying */
  const bare = new Set<number>()
  const homes = new Map<number, number>()
  N.cells.forEach((s, n) => held(cellIn(next, s).blocks).flat().forEach((pid) => homes.has(pid) || homes.set(pid, n)))
  W.cells.forEach((s, w) => {
    if (s.down * s.span < 2 && N.at[(N.rowAt.get(W.rows[s.ri]) ?? NaN) * N.cols.length + (N.colAt.get(W.cols[s.g]) ?? NaN)] !== -1) return
    const to = seenIn(W, s, N)
    if (to.size < 2 && !to.has(-1)) return
    to.delete(-1)
    // (by row of the result, those in it: two people may have split one cell into thousands each)
    const inRow = new Map<number, { n: number; y: Rect; nth: number }[]>()
    let nth = 0
    for (const n of to) {
      const y = rectOf(toN, N.cells[n])
      if (!y) continue
      const piece = { n, y, nth: nth++ }
      for (let r = y.r0; r <= y.r1; r++) inRow.get(r)?.push(piece) ?? inRow.set(r, [piece])
    }
    for (const u of seenIn(W, s, C)) {
      const x = regions[u < 0 ? -1 : regionOf[u]]
      // (merged with others by somebody meanwhile: that stays)
      if (!x || [...seenIn(C, C.cells[u], W)].some((k) => k !== w)) continue
      const near = new Set<{ n: number; y: Rect; nth: number }>()
      for (let r = x.r0; r <= x.r1; r++) for (const p of inRow.get(r) ?? []) if (p.y.g0 <= x.g1 && p.y.g1 >= x.g0) near.add(p)
      const pieces = [...near].sort((a, b) => a.nth - b.nth).map(({ n, y }) => {
        const at = { r0: Math.max(x.r0, y.r0), r1: Math.min(x.r1, y.r1), g0: Math.max(x.g0, y.g0), g1: Math.min(x.g1, y.g1) }
        return { n, x: { ...at, n, parts: [{ r: at.r0, g: at.g0, u, blocks: [] as Block[] }] } }
      })
      if (pieces.length === 1 && placesOf(pieces[0].x).length === placesOf(x).length) continue
      x.gone = true
      if (!pieces.length) {
        placesOf(x).forEach((i) => bare.add(i))
        continue
      }
      // what the cell holds goes where the change has it; what is new since, with what it stands after
      let last = pieces[0]
      let found = false
      const ahead: Block[] = []
      for (const b of x.parts[0].blocks) {
        const home = held([b]).flat().map((pid) => homes.get(pid)).find((n) => n !== undefined)
        const piece = pieces.find((p) => p.n === home)
        if (piece) last = piece
        if (piece && !found) piece.x.parts[0].blocks.push(...ahead.splice(0))
        found ||= !!piece
        ;(found ? last.x.parts[0].blocks : ahead).push(b)
      }
      if (ahead.length) last.x.parts[0].blocks.push(...ahead)
      for (const p of pieces) regions.push(p.x)
    }
  })
  regions.forEach((x, k) => x.gone || paint(k))

  const inNow = new Set(C.cells.flatMap((s) => held(cellIn(cur, s).blocks).flat()))
  /** what a cell new in `next` holds, but what is in the table already */
  const brought = (s: Spot) => cellIn(next, s).blocks.filter((b) => !held([b]).flat().some((pid) => inNow.has(pid)))
  const sources = N.cells.map((s) => new Set([...seenIn(N, s, W)].filter((x) => x >= 0)))
  /** cells of `next` whose merge is not made */
  const left = new Set<number>()
  N.cells.forEach((s, n) => {
    if (sources[n].size < 2) return
    const x = rectOf(toN, s)
    if (!x) return
    const all = [...owners(x)]
    if (all.some((k) => regions[k].r0 < x.r0 || regions[k].r1 > x.r1 || regions[k].g0 < x.g0 || regions[k].g1 > x.g1)) return void left.add(n)
    for (const k of all) regions[k].gone = true
    add({ ...x, n, parts: all.flatMap((k) => regions[k].parts) })
  })
  N.cells.forEach((s, n) => {
    if (sources[n].size > 1) return
    const x = rectOf(toN, s)
    if (!x) return
    const at = placesOf(x)
    const free = at.filter((i) => owner[i] < 0)
    if (!free.length && sources[n].size) return
    const part = (r: number, g: number): Part => ({ r, g, blocks: brought(s) })
    const there = [...owners(x)]
    if (sources[n].size) {
      // a cell there was, now over a row or a column that is new
      if (there.length !== 1) return
      const k = there[0]
      const y = regions[k]
      const both = { r0: Math.min(x.r0, y.r0), r1: Math.max(x.r1, y.r1), g0: Math.min(x.g0, y.g0), g1: Math.max(x.g1, y.g1) }
      if ([...owners(both)].some((o) => o !== k)) return
      Object.assign(y, both)
      return paint(k)
    }
    // a new one: where a merged cell goes over all of it, what it holds goes there
    if (!free.length) {
      const p = part(x.r0, x.g0)
      if (p.blocks.length) regions[owner[at[0]]].parts.push(p)
      return
    }
    const [r0, g0] = [Math.floor(free[0] / width), free[0] % width]
    let [r1, g1] = [r0, g0]
    while (g1 < x.g1 && owner[r0 * width + g1 + 1] < 0) g1++
    const open = (r: number) => placesOf({ r0: r, r1: r, g0, g1 }).every((i) => owner[i] < 0)
    while (r1 < x.r1 && open(r1 + 1)) r1++
    add({ r0, r1, g0, g1, n, parts: [part(r0, g0)] })
  })

  // ------------------------------------------------ what a row leaves out, and the cells nobody has
  const [ofC, ofN] = [C, N].map((g) => [rows.map((id) => g.rowAt.get(id)), cols.map((id) => g.colAt.get(id))] as const)
  const has = (g: Grid, [rs, cs]: typeof ofC, r: number, k: number) => (rs[r] === undefined || cs[k] === undefined ? undefined : g.at[rs[r]! * g.cols.length + cs[k]!] >= 0)
  const own: Region[][] = rows.map(() => [])
  for (const x of regions) if (!x.gone) own[x.r0].push(x)
  const blanks = new Set<number>()
  const before: (number | undefined)[] = rows.map((_, r) => {
    const line = cols.map((_, g): boolean | undefined => {
      const i = r * width + g
      return owner[i] >= 0 || (bare.has(i) ? false : (has(C, ofC, r, g) ?? has(N, ofN, r, g)))
    })
    // (a place of both a new row and somebody's new column: none where the row leaves out all it has to one side)
    const [from, to] = [line.indexOf(true), line.lastIndexOf(true)]
    const [out, outTo] = [line.indexOf(false), line.lastIndexOf(false)]
    const full = line.map((x, g) => x ?? !((out >= 0 && out < g && !(from >= 0 && from < g)) || (outTo > g && !(to > g))))
    for (let g = 0; g < width; g++) if (full[g] && owner[r * width + g] < 0) blanks.add(r * width + g)
    // (only what is before the first place that has a cell can be left out, and what is after the last: the places a merged
    // cell goes over from above are not left out, the file has a cell at each)
    const first = full.indexOf(true)
    if (first < 0) return undefined
    for (let g = first; g < full.lastIndexOf(true); g++) if (!full[g]) blanks.add(r * width + g)
    return first
  })
  const blankIn = rows.map(() => 0)
  for (const i of blanks) blankIn[Math.floor(i / width)]++
  const stays = rows.map((id, r) => {
    if (own[r].length || blankIn[r]) return true
    // (one that is under merged cells alone)
    return !emptied.has(id) && placesOf({ r0: r, r1: r, g0: 0, g1: width - 1 }).some((i) => owner[i] >= 0)
  })
  if (!stays.includes(true)) return cur

  // ------------------------------------------------ what each cell holds
  const [inWas, tablesWas] = [new Set<number>(), new Set<number>()]
  for (const s of W.cells) for (const h of was.rows[s.ri].cells[s.ci].has) typeof h === 'number' ? inWas.add(h) : Array.isArray(h) && h.forEach((pid) => tablesWas.add(pid))
  const inNext = new Map<number, Paragraph[]>()
  const tablesNext = new Set<number>()
  for (const s of N.cells)
    for (const b of cellIn(next, s).blocks) {
      if (b.t === 'tbl') inside(b).forEach((pid) => tablesNext.add(pid))
      else if (b.t === 'p' && b.pid !== undefined) inNext.set(b.pid, [...(inNext.get(b.pid) ?? []), b])
    }
  const used = new Set([...inNow, ...homes.keys()])
  const newId = (r: number, g: number) => {
    for (let k = 0; ; k++) {
      const pid = idFor(cur.item ?? cur.tid, rows[r], cols[g], k)
      if (used.has(pid)) continue
      used.add(pid)
      return pid
    }
  }
  /** a paragraph the change left out of a merged cell as an empty one, or an Undo with the text it had, is written in by now */
  const writtenIn = (p: Paragraph) => {
    const into = told.into.get(p.pid!)
    return !!into && (into[2] ? runsText(p.runs as RRun[]) !== into[2] : !blankPara(p))
  }
  const contentOf = (x: Region): Block[] => {
    const parts = x.parts.sort((a, b) => a.r - b.r || a.g - b.g)
    const all = parts.length === 1 ? parts[0].blocks : parts.flatMap((p) => p.blocks)
    const done = new Set<number>()
    let out = all.flatMap((b): Block[] => {
      if (b.t === 'tbl') return inside(b).some((pid) => tablesWas.has(pid)) && !inside(b).some((pid) => tablesNext.has(pid)) ? [] : [b]
      if (b.t !== 'p' || b.pid === undefined) return [b]
      const now = inNext.get(b.pid)
      if (inWas.has(b.pid) && !now) return writtenIn(b) ? [b] : []
      if (!now || !told.set.has(b.pid)) return [b]
      if (done.has(b.pid)) return []
      done.add(b.pid)
      return now
    })
    // what the change put in the cells there were
    const from = new Set(x.n === undefined ? [] : [x.n])
    for (const i of placesOf(x)) {
      const [r, g] = [ofN[0][Math.floor(i / width)], ofN[1][i % width]]
      if (r !== undefined && g !== undefined && N.at[r * N.cols.length + g] >= 0) from.add(N.at[r * N.cols.length + g])
    }
    const key = (b: Block) => (b.t === 'p' && b.pid !== undefined ? b.pid : b)
    const there = new Set(out.map(key))
    /** what is put before a block that is there, after it, and at the end */
    const [ahead, behind, end] = [new Map<number | Block, Block[]>(), new Map<number | Block, Block[]>(), [] as Block[]]
    for (const n of from) {
      if (!sources[n].size) continue
      let host: number | Block | undefined
      let first: Block[] = []
      for (const b of cellIn(next, N.cells[n]).blocks) {
        const k = key(b)
        if (there.has(k)) {
          if (first.length) ahead.set(k, first)
          ;[host, first] = [k, []]
          continue
        }
        const ids = held([b]).flat()
        if (!ids.length || ids.some((pid) => inNow.has(pid) || inWas.has(pid) || tablesWas.has(pid)) || (b.t === 'p' && !told.put.has(b.pid!))) continue
        if (host === undefined) first.push(b)
        else if (behind.has(host)) behind.get(host)!.push(b)
        else behind.set(host, [b])
      }
      end.push(...first)
    }
    if (end.length || ahead.size || behind.size) {
      // (after the last part of a paragraph a page break cuts)
      const last = new Map(out.map((b, i) => [key(b), i]))
      const seen = new Set<number | Block>()
      const list = out.flatMap((b, i) => {
        const k = key(b)
        const before = seen.has(k) ? undefined : ahead.get(k)
        seen.add(k)
        const after = last.get(k) === i ? behind.get(k) : undefined
        return before || after ? [...(before ?? []), b, ...(after ?? [])] : [b]
      })
      out = list.concat(end)
    }
    if (out.length === all.length && out.every((b, i) => b === all[i]) && x.parts.length === 1 && out.length) return all
    // (a cell ends with a paragraph)
    if (out[out.length - 1]?.t !== 'p') out.push(blankLike([...out, ...all].find((b): b is Paragraph => b.t === 'p') ?? firstPara, newId(x.r0, x.g0)))
    return out
  }
  const firstPara = C.cells.flatMap((s) => cellIn(cur, s).blocks).find((b): b is Paragraph => b.t === 'p')

  // ------------------------------------------------ how it looks
  /** the first place of cell `s` of `cur` that `g` has: the cell there */
  const under = (s: Spot, g: Grid): number | undefined => [...seenIn(C, s, g)].find((x) => x >= 0)
  const cells = new Map<Region, TableCell>()
  for (const x of regions) {
    if (x.gone) continue
    const u = x.parts.find((p) => p.u !== undefined)?.u
    const blocks = contentOf(x)
    const n = x.n ?? (u === undefined ? undefined : under(C.cells[u], N))
    const w = u === undefined ? undefined : under(C.cells[u], W)
    const base = u === undefined ? cellIn(next, N.cells[n!]) : cellIn(cur, C.cells[u])
    const look = u === undefined || n === undefined || w === undefined || left.has(n) ? base : changed(was.rows[W.cells[w].ri].cells[W.cells[w].ci], cellIn(next, N.cells[n]), base, CELL)
    const size = { colSpan: x.g1 - x.g0 + 1, rowSpan: stays.slice(x.r0, x.r1 + 1).filter(Boolean).length }
    cells.set(x, look === base && base.blocks === blocks && base.colSpan === size.colSpan && base.rowSpan === size.rowSpan ? base : { ...look, ...size, blocks })
  }
  /** a tracked change that is of all of column `g` is of a new cell in it too */
  const columnMark: { tc?: TableCell['tc'] }[] = []
  const ofColumn = (g: number) => {
    if (columnMark[g]) return columnMark[g]
    const marks = rows.flatMap((_, r) => {
      const x = regions[owner[r * width + g]]
      return x && x.g0 === g && x.g1 === g ? [cells.get(x)!.tc] : []
    })
    return (columnMark[g] = marks[0] && marks.every((tc) => tc?.k === marks[0]!.k) ? { tc: marks[0] } : {})
  }
  const anyCell = [...cells.values()][0]
  const blankAt = (i: number): TableCell => {
    const [r, g] = [Math.floor(i / width), i % width]
    let k = -1
    for (let d = 1; d < NEAR && k < 0; d++)
      for (const [y, x] of [[r, g - d], [r, g + d], [r - d, g], [r + d, g]]) if (k < 0 && x >= 0 && x < width && y >= 0 && y < rows.length) k = owner[y * width + x]
    const like = cells.get(regions[k]) ?? anyCell
    const { tc: _, ...rest } = like
    return { ...rest, blocks: [blankLike(like.blocks.find((b): b is Paragraph => b.t === 'p') ?? firstPara, newId(r, g))], colSpan: 1, rowSpan: 1, made: true, ...ofColumn(g) }
  }

  const made = rows.flatMap((id, r): TableRow[] => {
    if (!stays[r]) return []
    const [w, n, c] = [W, N, C].map((g) => g.rowAt.get(id))
    const from = c === undefined ? next.rows[n!] : cur.rows[c]
    const list = [...own[r].map((x) => [x.g0, cells.get(x)!] as const), ...(blankIn[r] ? cols.flatMap((_, g) => (blanks.has(r * width + g) ? [[g, blankAt(r * width + g)] as const] : [])) : [])].sort((a, b) => a[0] - b[0]).map((x) => x[1])
    const left = before[r] ?? from.before
    const row: TableRow = { ...(c !== undefined && w !== undefined && n !== undefined ? changed(was.rows[w], next.rows[n], from, ROW) : from), id, cells: list }
    if (left || row.before !== undefined) row.before = left
    // (one that was shown for a merged cell stays shown: see `keepShown`)
    if (isHidden(row) && !isHidden(from)) row.hidden = false
    return [row]
  })

  // ------------------------------------------------ the widths of its columns
  const sum = (t: { cols: number[] }) => t.cols.reduce((a, b) => a + b, 0)
  const [before0, after, now] = [was, next, cur].map(sum)
  const resized = !colsGone.size && N.cols.every((id) => W.colAt.has(id))
  let scaled = cols.length !== C.cols.length || cols.some((id, i) => id !== C.cols[i])
  const wide = cols.map((id) => {
    const [w, n, c] = [[W, was], [N, next], [C, cur]].map(([g, t]) => (t as Table).cols[(g as Grid).colAt.get(id) ?? -1])
    if (!C.colAt.has(id)) return ((n ?? 72) * now) / (after || 1)
    if (!resized || w === undefined || n === undefined || Math.abs(w - n) < 0.01) return c
    scaled = true
    return n
  })
  const total = now + after - before0
  return {
    ...changed(was, next, cur, TABLE),
    ...(next.tid === undefined ? {} : { tid: next.tid }),
    cols: !scaled || !cur.cols.length ? cur.cols : total > 0 ? scaleCols(wide.map((x) => x ?? 0), total) : wide.map((x) => x ?? 0),
    ids: cols,
    rows: made,
  }
}
