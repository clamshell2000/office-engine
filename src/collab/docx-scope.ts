/**
 * The tracked changes present in the editable model when Accept all / Reject all was pressed, carried on a `review`
 * op by their places so that `scopePast` moves them past intervening ops (just as a selection is moved). Anything
 * typed, deleted or inserted after the press lands outside these ranges and stays as a suggestion, even when it
 * continues an existing mark under the same author and timestamp.
 */
import type { Block, Paragraph, TrackMark } from '../core/docx/types'
import { paraEdit } from '../react/docx/merge'
import { verdictOf, type Verdict } from '../react/docx/track'
import { parasOf } from '../react/docx/whole'
import { runsText, textDiff, type RRun } from '../react/edit/rich'
import type { DocxOp } from './docx'
import { toldBy } from './docx-blocks'
import { cutsIn } from './docx-caret'

/** which mark layer(s) were present at a place when the command was pressed */
export type ChangeKind = 'ins' | 'del' | 'both'

export interface ReviewRange {
  /** start offset (inclusive) within the paragraph part */
  a: number
  /** end offset (exclusive) within the paragraph part */
  b: number
  /** mark kind(s) present at the press */
  k: ChangeKind
  /** original change id at the press (kept across splits so `done` counts the change once) */
  id: number
  /** true when this range belonged to a tracked move (counted via moves, not non-move body ids) */
  mv?: true
  /** how many XML marks the change held at the press (2 for a nested del+ins, 1 otherwise) */
  w?: 2
}

export interface ReviewMark {
  k: ChangeKind
  id: number
  mv?: true
  w?: 2
}

export interface ReviewPara {
  pid: number
  /** page-break part index within `pid` */
  k: number
  /** plain text of this paragraph part as of the op's base */
  text: string
  /** offset of this part within the whole paragraph (sum of prior parts + 1 each) */
  from: number
  ranges: ReviewRange[]
  end?: ReviewMark
  br?: ReviewMark
}

export interface ReviewTableMark {
  /** paragraph ids inside the row or cell at the press */
  pids: number[]
  k: ChangeKind
  id: number
  w?: 2
}

export interface ReviewScope {
  paras: ReviewPara[]
  rows?: ReviewTableMark[]
  cells?: ReviewTableMark[]
}

const isObj = (x: unknown): x is Record<string, unknown> => typeof x === 'object' && x !== null && !Array.isArray(x)
const isKind = (x: unknown): x is ChangeKind => x === 'ins' || x === 'del' || x === 'both'
const nonNegInt = (x: unknown): x is number => typeof x === 'number' && Number.isSafeInteger(x) && x >= 0
const isMark = (x: unknown): x is ReviewMark =>
  isObj(x) && isKind(x.k) && nonNegInt(x.id) && (x.mv === undefined || x.mv === true) && (x.w === undefined || x.w === 2)

export function checkScope(x: unknown): x is ReviewScope {
  if (!isObj(x) || !Array.isArray(x.paras) || x.paras.length > 100_000) return false
  for (const p of x.paras) {
    if (
      !isObj(p) ||
      typeof p.pid !== 'number' ||
      !Number.isSafeInteger(p.pid) ||
      !nonNegInt(p.k) ||
      typeof p.text !== 'string' ||
      !nonNegInt(p.from) ||
      !Array.isArray(p.ranges) ||
      p.ranges.length > 100_000 ||
      (p.end !== undefined && !isMark(p.end)) ||
      (p.br !== undefined && !isMark(p.br))
    )
      return false
    for (const r of p.ranges) {
      if (
        !isObj(r) ||
        !nonNegInt(r.a) ||
        !nonNegInt(r.b) ||
        r.a >= r.b ||
        !isKind(r.k) ||
        !nonNegInt(r.id) ||
        (r.mv !== undefined && r.mv !== true) ||
        (r.w !== undefined && r.w !== 2)
      )
        return false
    }
  }
  for (const key of ['rows', 'cells'] as const) {
    const list = x[key]
    if (list === undefined) continue
    if (!Array.isArray(list) || list.length > 100_000) return false
    for (const m of list) {
      if (
        !isObj(m) ||
        !Array.isArray(m.pids) ||
        m.pids.length > 100_000 ||
        !m.pids.every((id) => typeof id === 'number' && Number.isSafeInteger(id)) ||
        !isKind(m.k) ||
        !nonNegInt(m.id) ||
        (m.w !== undefined && m.w !== 2)
      )
        return false
    }
  }
  return true
}

export const hasScopeChanges = (scope: ReviewScope): boolean =>
  scope.paras.length > 0 || !!scope.rows?.length || !!scope.cells?.length

/**
 * Verdict for `accept` restricted to the mark kind(s) `k` that were present at the press:
 * - `'both'`: outer deletion and inner insertion were both present -> decide normally
 * - `'ins'`: only insertion was present -> decide plain insertion, or the inner insertion of a later deletion
 * - `'del'`: only deletion was present -> decide plain deletion, or the outer deletion leaving an inner insertion
 */
export const kindVerdict =
  (accept: boolean, k: ChangeKind): Verdict =>
  (tc: TrackMark) => {
    if (k === 'both') return verdictOf(accept)(tc)
    if (!tc.ins) return tc.k === k ? verdictOf(accept)(tc) : tc
    if (k === 'del') return accept ? null : tc.ins
    if (!accept) return null
    const { ins: _, ...left } = tc
    return left
  }

const textOf = (p: Paragraph) => runsText(p.runs as RRun[])

function startsOf(texts: readonly string[]): number[] {
  let o = 0
  return texts.map((t) => {
    const at = o
    o += t.length + 1
    return at
  })
}

function mergeRanges(ranges: readonly ReviewRange[]): ReviewRange[] {
  if (!ranges.length) return []
  const sorted = ranges.length > 1 ? [...ranges].sort((x, y) => x.a - y.a || x.b - y.b) : ranges
  const out: ReviewRange[] = []
  for (const r of sorted) {
    if (r.a >= r.b) continue
    const last = out[out.length - 1]
    if (last && last.b === r.a && last.k === r.k && last.id === r.id && !!last.mv === !!r.mv && last.w === r.w) last.b = r.b
    else out.push({ ...r })
  }
  return out
}

/**
 * Moves sorted/unsorted ranges past ordered non-overlapping cuts `[at, del, ins]` (expressed in pre-cut coordinates).
 * Any inserted text at the boundary or strictly inside a range stays outside the resulting ranges (splitting a range
 * when insertion lands strictly inside it, while keeping the original `id`).
 */
function moveRangesPastCuts(ranges: readonly ReviewRange[], cuts: readonly [at: number, del: number, ins: number][]): ReviewRange[] {
  if (!ranges.length || !cuts.length) return mergeRanges(ranges)
  let cur = ranges
  let shift = 0
  for (const [rawAt, del, ins] of cuts) {
    if (!cur.length) break
    const c0 = rawAt + shift
    const c1 = c0 + del
    const delta = ins - del
    const next: ReviewRange[] = []
    for (const r of cur) {
      if (r.b <= c0) next.push(r)
      else if (r.a >= c1) next.push({ ...r, a: r.a + delta, b: r.b + delta })
      else if (r.a < c0 && c1 < r.b) {
        if (ins === 0) next.push({ ...r, b: r.b + delta })
        else {
          next.push({ ...r, b: c0 })
          next.push({ ...r, a: c0 + ins, b: r.b + delta })
        }
      } else if (c0 <= r.a && r.b <= c1) {
        // range was completely deleted or replaced
      } else if (r.a < c0) next.push({ ...r, b: c0 })
      else next.push({ ...r, a: c0 + ins, b: r.b + delta })
    }
    cur = next
    shift += delta
  }
  return mergeRanges(cur)
}

/** moves a 1-character separator (paragraph end mark or page break at global offset `sep`) past `cuts`; -1 if removed */
function moveSepPastCuts(sep: number, cuts: readonly [at: number, del: number, ins: number][]): number {
  let at = sep
  let shift = 0
  for (const [rawAt, del, ins] of cuts) {
    const c0 = rawAt + shift
    const c1 = c0 + del
    const delta = ins - del
    if (at + 1 <= c0) {
      // before cut
    } else if (at >= c1) at += delta
    else return -1
    shift += delta
  }
  return at
}

function applyTextCuts(text: string, cuts: readonly { at: number; was: string; put: string }[]): string {
  let out = ''
  let from = 0
  for (const { at, was, put } of cuts) {
    out += text.slice(from, at) + put
    from = at + was.length
  }
  return out + text.slice(from)
}

function rowOf(op: Extract<DocxOp, { t: 'paras' }>, rp: ReviewPara): number {
  const first = op.before.indexOf(rp.pid)
  if (first < 0) return -1
  return op.before[first + rp.k] === rp.pid ? first + rp.k : -1
}

function partInfo(next: readonly Paragraph[]): { k: number; from: number; text: string }[] {
  const out: { k: number; from: number; text: string }[] = []
  for (let i = 0; i < next.length; i++) {
    const text = textOf(next[i])
    if (i > 0 && next[i].pid === next[i - 1].pid) {
      const prev = out[i - 1]
      out.push({ k: prev.k + 1, from: prev.from + prev.text.length + 1, text })
    } else {
      out.push({ k: 0, from: 0, text })
    }
  }
  return out
}

function byPid(paras: readonly Paragraph[]): Map<number, Paragraph[]> {
  const map = new Map<number, Paragraph[]>()
  for (const p of paras) {
    if (p.pid === undefined) continue
    const list = map.get(p.pid)
    if (list) list.push(p)
    else map.set(p.pid, [p])
  }
  return map
}

function filterTableMarks(marks: readonly ReviewTableMark[] | undefined, removed: ReadonlySet<number>): ReviewTableMark[] | undefined {
  if (!marks?.length || !removed.size) return marks as ReviewTableMark[] | undefined
  let changed = false
  const out: ReviewTableMark[] = []
  for (const m of marks) {
    const pids = m.pids.filter((pid) => !removed.has(pid))
    if (pids.length !== m.pids.length) changed = true
    if (pids.length) out.push(pids.length === m.pids.length ? m : { ...m, pids })
  }
  return changed ? (out.length ? out : undefined) : (marks as ReviewTableMark[])
}

/** moves `scope` past a single prior operation `op` sequenced before the review */
export function scopePast(scope: ReviewScope, op: DocxOp): ReviewScope {
  if (op.t === 'review') {
    const rec = Array.isArray(op.rec) ? op.rec : []
    return rec.reduce(scopePast, scope)
  }
  if (op.t === 'text') {
    if (!scope.paras.some((rp) => rp.pid === op.pid)) return scope
    let changed = false
    const paras: ReviewPara[] = []
    for (const rp of scope.paras) {
      if (rp.pid !== op.pid) {
        paras.push(rp)
        continue
      }
      const cuts = cutsIn(op, rp.text)
      if (!cuts.length) {
        paras.push(rp)
        continue
      }
      changed = true
      const text = applyTextCuts(rp.text, cuts)
      const ranges = moveRangesPastCuts(
        rp.ranges,
        cuts.map((c) => [c.at, c.was.length, c.put.length] as [number, number, number]),
      )
      if (ranges.length || rp.end || rp.br) paras.push({ ...rp, text, ranges })
    }
    return changed ? { ...scope, paras } : scope
  }
  if (op.t === 'paras') {
    if (!scope.paras.some((rp) => op.before.includes(rp.pid))) return scope
    const e = paraEdit(op.before, op.base, op.next, op.cuts)
    if (!e) {
      // older op without `base`: keep paragraphs that still exist, clamped
      const nextByPid = byPid(op.next)
      const paras: ReviewPara[] = []
      for (const rp of scope.paras) {
        if (!op.before.includes(rp.pid)) {
          paras.push(rp)
          continue
        }
        const parts = nextByPid.get(rp.pid)
        const p = parts?.[rp.k] ?? parts?.[0]
        if (!p) continue
        const t = textOf(p)
        const ranges = mergeRanges(rp.ranges.map((r) => ({ ...r, a: Math.min(r.a, t.length), b: Math.min(r.b, t.length) })))
        if (ranges.length || rp.end || rp.br) paras.push({ ...rp, text: t, ranges })
      }
      return { ...scope, paras }
    }
    const starts = startsOf(e.base)
    const info = partInfo(e.next)
    const now = startsOf(info.map((x) => x.text))
    const untouched: ReviewPara[] = []
    const built = new Map<number, ReviewPara>()
    const slot = (j: number): ReviewPara => {
      let rp = built.get(j)
      if (!rp) {
        rp = { pid: e.next[j].pid!, k: info[j].k, text: info[j].text, from: info[j].from, ranges: [] }
        built.set(j, rp)
      }
      return rp
    }
    for (const rp of scope.paras) {
      const row = rowOf(op, rp)
      if (row < 0) {
        untouched.push(rp)
        continue
      }
      const baseAt = starts[row]
      const moved = moveRangesPastCuts(
        rp.ranges.map((r) => ({ ...r, a: baseAt + r.a, b: baseAt + r.b })),
        e.cuts,
      )
      for (const r of moved) {
        for (let j = 0; j < e.next.length; j++) {
          const rowStart = now[j]
          const rowEnd = rowStart + info[j].text.length
          if (rowEnd <= r.a) continue
          if (rowStart >= r.b) break
          const a = Math.max(0, r.a - rowStart)
          const b = Math.min(info[j].text.length, r.b - rowStart)
          if (a < b) slot(j).ranges.push({ ...r, a, b })
        }
      }
      if (rp.end) {
        if (row === e.before.length - 1) {
          if (e.next.length) slot(e.next.length - 1).end = rp.end
        } else {
          const sep = moveSepPastCuts(baseAt + e.base[row].length, e.cuts)
          if (sep >= 0) {
            const j = now.findIndex((s, idx) => s + info[idx].text.length === sep)
            if (j >= 0 && e.next[j + 1]?.pid !== e.next[j].pid) slot(j).end = rp.end
          }
        }
      }
      if (rp.br) {
        if (row === 0) {
          if (e.next[0]?.pid === rp.pid) slot(0).br = rp.br
        } else {
          const sep = moveSepPastCuts(baseAt - 1, e.cuts)
          if (sep >= 0) {
            const j = now.findIndex((s) => s - 1 === sep)
            if (j > 0 && e.next[j - 1]?.pid === e.next[j].pid) slot(j).br = rp.br
          }
        }
      }
    }
    const added: ReviewPara[] = []
    for (const j of [...built.keys()].sort((x, y) => x - y)) {
      const rp = built.get(j)!
      rp.ranges = mergeRanges(rp.ranges)
      if (rp.ranges.length || rp.end || rp.br) added.push(rp)
    }
    const nextPids = new Set(e.next.map((p) => p.pid!))
    const gone = new Set(e.before.filter((pid) => !nextPids.has(pid)))
    return {
      paras: [...untouched, ...added],
      ...(scope.rows ? { rows: filterTableMarks(scope.rows, gone) } : {}),
      ...(scope.cells ? { cells: filterTableMarks(scope.cells, gone) } : {}),
    }
  }
  if (op.t === 'blocks') {
    const { moved, gone, into, set } = toldBy(op)
    const beforePids = new Set(op.before.flatMap((k) => ('p' in k ? [k.p] : [])))
    const nextParas = byPid(parasOf(op.next as Block[]))
    const removed = new Set<number>(gone)
    for (const pid of beforePids) if (!nextParas.has(pid)) removed.add(pid)
    for (const pid of into.keys()) removed.add(pid)

    const untouched: ReviewPara[] = []
    const built = new Map<string, ReviewPara>()
    const putIn = (pid: number, partIdx: number, parts: Paragraph[], r?: ReviewRange, end?: ReviewMark, br?: ReviewMark) => {
      const info = partInfo(parts)
      const idx = Math.min(partIdx, parts.length - 1)
      const key = `${pid}:${idx}`
      let rp = built.get(key)
      if (!rp) {
        rp = { pid, k: idx, text: info[idx].text, from: info[idx].from, ranges: [] }
        built.set(key, rp)
      }
      if (r) rp.ranges.push(r)
      if (end) rp.end = end
      if (br) rp.br = br
    }

    for (const rp of scope.paras) {
      const spans = moved.filter(([from]) => from === rp.pid)
      if (spans.length) {
        for (const r of rp.ranges) {
          const ga = rp.from + r.a
          const gb = rp.from + r.b
          for (const [, sa, sb, toPid, g] of spans) {
            const lo = Math.max(ga, sa)
            const hi = Math.min(gb, sb)
            if (lo >= hi) continue
            const parts = nextParas.get(toPid)
            if (!parts?.length) continue
            const info = partInfo(parts)
            const destA = g + (lo - sa)
            const destB = g + (hi - sa)
            for (let idx = 0; idx < parts.length; idx++) {
              const pStart = info[idx].from
              const pEnd = pStart + info[idx].text.length
              if (pEnd <= destA) continue
              if (pStart >= destB) break
              const a = Math.max(0, destA - pStart)
              const b = Math.min(info[idx].text.length, destB - pStart)
              if (a < b) putIn(toPid, idx, parts, { ...r, a, b })
            }
          }
        }
        if (rp.end) {
          const endPos = rp.from + rp.text.length
          const hit = spans.find(([, sa, sb]) => sa <= endPos && endPos <= sb)
          const parts = hit ? nextParas.get(hit[3]) : undefined
          if (parts?.length) putIn(hit![3], parts.length - 1, parts, undefined, rp.end)
        }
        continue
      }
      if (removed.has(rp.pid)) continue
      if (set.has(rp.pid) && nextParas.has(rp.pid)) {
        const parts = nextParas.get(rp.pid)!
        const p = parts[rp.k] ?? parts[parts.length - 1]
        const nowText = textOf(p)
        const d = textDiff(rp.text, nowText)
        const ranges = d ? moveRangesPastCuts(rp.ranges, [[d.at, d.del, d.ins]]) : rp.ranges
        if (ranges.length || rp.end || rp.br) {
          const info = partInfo(parts)
          const idx = Math.min(rp.k, parts.length - 1)
          const key = `${rp.pid}:${idx}`
          const existing = built.get(key)
          if (existing) {
            existing.ranges.push(...ranges)
            if (rp.end) existing.end = rp.end
            if (rp.br) existing.br = rp.br
          } else {
            built.set(key, { pid: rp.pid, k: idx, text: nowText, from: info[idx].from, ranges: [...ranges], ...(rp.end ? { end: rp.end } : {}), ...(rp.br ? { br: rp.br } : {}) })
          }
        }
        continue
      }
      untouched.push(rp)
    }
    const added: ReviewPara[] = []
    for (const rp of built.values()) {
      rp.ranges = mergeRanges(rp.ranges)
      if (rp.ranges.length || rp.end || rp.br) added.push(rp)
    }
    return {
      paras: [...untouched, ...added],
      ...(scope.rows ? { rows: filterTableMarks(scope.rows, removed) } : {}),
      ...(scope.cells ? { cells: filterTableMarks(scope.cells, removed) } : {}),
    }
  }
  return scope
}
