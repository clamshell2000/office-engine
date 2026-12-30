/**
 * The cells a protected sheet lets one type in: those whose format is not locked, and those of the ranges it lets
 * everyone edit (`EditRanges`). A form is filled in with Tab, from one of them to the next, so a view needs to know them
 * all, also in rows it has not read.
 */
import { shiftSqref, type Shift } from './follow'
import { MAX_COL, MAX_ROWS } from './limits'
import type { Range, UnlockedRows } from './types'
import { parseSqref } from './validation'
import { defaultStyle } from './structure'
import type { XfInfo } from './styles'
import type { SheetData } from './workbook'

type Cols = [number, number][]

const adjoin = (cols: Cols, a: number, b: number) => {
  const last = cols[cols.length - 1]
  if (last && last[1] === a - 1) last[1] = b
  else cols.push([a, b])
}

const same = (a: Cols, b: Cols) => a === b || (a.length === b.length && a.every(([x, y], i) => x === b[i][0] && y === b[i][1]))

/** stretches of columns as one list in order, those that touch joined */
const joined = (cols: Cols): Cols => {
  const out: Cols = []
  for (const [a, b] of [...cols].sort((x, y) => x[0] - y[0])) {
    const last = out[out.length - 1]
    if (last && a <= last[1] + 1) last[1] = Math.max(last[1], b)
    else out.push([a, b])
  }
  return out
}

/** the ranges of a sheet that are read as `EditRanges`, at most (those past them stay locked) */
const MAX_RANGES = 5000

/**
 * The ranges a protected sheet lets everyone edit (Excel's *Allow Edit Ranges*): `<protectedRange>`s without a password
 * and without a list of the people who may. `sqrefs`: as the file has them; `shifts`: the rows and columns of the sheet
 * inserted and deleted since, which they follow as in the saved file.
 */
export class EditRanges {
  private list: Range[]
  /** the first rows of the bands of rows that lie in the same ranges, in order, and the columns of each (when asked for) */
  private starts: number[]
  private cols: (Cols | undefined)[] = []

  constructor(sqrefs: readonly string[], shifts: Shift[]) {
    // (a range that says it goes on past the last row goes to it, as it does once rows are inserted: see `shiftSqref`)
    this.list = sqrefs
      .flatMap((x) => parseSqref(shiftSqref(x, shifts) ?? '', Infinity))
      .flatMap((g) => (g.r0 < MAX_ROWS ? [{ ...g, r1: Math.min(g.r1, MAX_ROWS - 1) }] : []))
      .slice(0, MAX_RANGES)
    this.starts = [...new Set([0, ...this.list.flatMap((g) => [g.r0, g.r1 + 1])])].sort((a, b) => a - b)
  }

  /** the rows `r0` to `r1` in bands, each with the columns that may be edited in it */
  bands(r0: number, r1: number): UnlockedRows[] {
    let [lo, hi] = [0, this.starts.length - 1]
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1
      if (this.starts[mid] <= r0) lo = mid
      else hi = mid - 1
    }
    const out: UnlockedRows[] = []
    for (let i = lo; i < this.starts.length && this.starts[i] <= r1; i++) {
      const at = this.starts[i]
      const cols = (this.cols[i] ??= joined(this.list.filter((g) => g.r0 <= at && at <= g.r1).map((g) => [g.c0, g.c1])))
      out.push({ r0: Math.max(r0, at), r1: Math.min(r1, (this.starts[i + 1] ?? Infinity) - 1), cols })
    }
    return out
  }

  /** what of `range` is in none of them */
  rest(range: Range): Range[] {
    return this.bands(range.r0, range.r1).flatMap(({ r0, r1, cols }) => {
      const out: Range[] = []
      let from = range.c0
      for (const [a, b] of cols) {
        if (b < from) continue
        if (a > range.c1) break
        if (a > from) out.push({ r0, c0: from, r1, c1: a - 1 })
        from = b + 1
      }
      if (from <= range.c1) out.push({ r0, c0: from, r1, c1: range.c1 })
      return out
    })
  }
}

/** the unlocked cells of a sheet: runs of rows that have the same ones, in order; a row in none has none */
export function unlockedCells(d: SheetData, xfs: readonly XfInfo[], ranges?: EditRanges): UnlockedRows[] {
  const locked = (style: number) => xfs[style]?.locked ?? true
  const out: UnlockedRows[] = []
  const put = (r0: number, r1: number, cols: Cols) => {
    const last = out[out.length - 1]
    if (!cols.length || r1 < r0) return
    if (last && last.r1 === r0 - 1 && same(last.cols, cols)) last.r1 = r1
    else out.push({ r0, r1, cols })
  }
  const add = (r0: number, r1: number, cols: Cols) => {
    if (!ranges || r1 < r0) return put(r0, r1, cols)
    for (const b of ranges.bands(r0, r1)) put(b.r0, b.r1, b.cols.length ? joined([...cols, ...b.cols]) : cols)
  }
  // the cells that are not there have the format of their column
  const plain: Cols = []
  let at = 0
  for (const ci of [...d.colInfo].sort((x, y) => x.min - y.min)) {
    const [a, b] = [Math.max(at, ci.min), Math.min(ci.max, MAX_COL - 1)]
    if (b < a) continue
    if (a > at && !locked(0)) adjoin(plain, at, a - 1)
    if (!locked(defaultStyle(d, -1, ci.x?.style))) adjoin(plain, a, b)
    at = b + 1
  }
  if (at < MAX_COL && !locked(0)) adjoin(plain, at, MAX_COL - 1)
  const all: Cols = [[0, MAX_COL - 1]]
  const none: Cols = []
  /** what row `r` has where no cell is there: its own format comes before the columns' */
  const blanks = (r: number): Cols => {
    const x = d.rowAttrs.size ? d.rowAttrs.get(r)?.x : undefined
    return x && (x.customFormat === '1' || x.customFormat === 'true') ? (locked(defaultStyle(d, r, undefined)) ? none : all) : plain
  }
  const rowOf = (r: number, row: unknown[]): Cols => {
    const rest = blanks(r)
    const cols: Cols = []
    let i = 0
    let from = 0
    /** the blank cells before column `to` */
    const upTo = (to: number) => {
      for (; i < rest.length && rest[i][0] < to; i++) {
        const [a, b] = [Math.max(rest[i][0], from), Math.min(rest[i][1], to - 1)]
        if (a <= b) adjoin(cols, a, b)
        if (rest[i][1] >= to) break
      }
    }
    for (let k = 0; k < row.length; k += 4) {
      const c = row[k] as number
      if (c > from && i < rest.length) upTo(c)
      if (!locked(row[k + 3] as number)) adjoin(cols, c, c)
      from = c + 1
    }
    if (from < MAX_COL) upTo(MAX_COL)
    return cols
  }
  let r = 0
  for (; r < d.rows.length; r++) add(r, r, d.rows[r] ? rowOf(r, d.rows[r]!) : blanks(r))
  // (rows past the last cell: those with a format of their own, and the others between and after them)
  for (const own of [...d.rowAttrs.keys()].filter((k) => k >= r).sort((a, b) => a - b)) {
    add(r, own - 1, plain)
    add(own, own, blanks(own))
    r = own + 1
  }
  add(r, MAX_ROWS - 1, plain)
  return out
}
