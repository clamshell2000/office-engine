/**
 * How a line of a slide (`a:ln`) is drawn: its dashes, caps and corners, its ends, which it stops short under, and
 * compound lines (`cmpd`): the lines of one outline side by side. The screen and the PDF draw from what is said here.
 */
import type { Seg } from '../draw/types'
import { subpaths } from './geometry'
import type { EndSize, Stroke } from './types'

/** for each line of a kind: its width and how far off the outline it runs, as parts of the line's whole width */
const COMPOUND: Record<string, [w: number, off: number][]> = Object.assign(Object.create(null), {
  dbl: [[1 / 3, 1 / 3], [1 / 3, -1 / 3]],
  thickThin: [[3 / 5, 1 / 5], [1 / 5, -2 / 5]],
  thinThick: [[1 / 5, 2 / 5], [3 / 5, -1 / 5]],
  tri: [[1 / 6, 5 / 12], [1 / 3, 0], [1 / 6, -5 / 12]],
})

/**
 * What the gradient of the line `s` of a `w` × `h` box spans: the box with the line on it, which reaches `out` past its
 * sides (half of the line on an outline)
 */
export const lineArea = (s: Stroke, w: number, h: number, out = s.w / 2) => ({ x: -out, y: -out, w: w + 2 * out, h: h + 2 * out })

export const isCompound = (cmpd: string | undefined): boolean => !!cmpd && cmpd in COMPOUND

type Pt = { x: number; y: number }

/** an outline as polylines: curves in 16 steps */
function flatten(d: Seg[]): { pts: Pt[]; closed: boolean }[] {
  const out: { pts: Pt[]; closed: boolean }[] = []
  let cur: { pts: Pt[]; closed: boolean } | undefined
  const add = (p: Pt) => {
    const last = cur!.pts[cur!.pts.length - 1]
    if (!last || Math.hypot(p.x - last.x, p.y - last.y) > 1e-6) cur!.pts.push(p)
  }
  for (const s of d) {
    if (s.k === 'M') out.push((cur = { pts: [{ x: s.x, y: s.y }], closed: false }))
    else if (!cur) continue
    else if (s.k === 'L') add({ x: s.x, y: s.y })
    else if (s.k === 'C') {
      const a = cur.pts[cur.pts.length - 1]
      for (let i = 1; i <= 16; i++) {
        const t = i / 16
        const u = 1 - t
        add({ x: u * u * u * a.x + 3 * u * u * t * s.x1 + 3 * u * t * t * s.x2 + t * t * t * s.x, y: u * u * u * a.y + 3 * u * u * t * s.y1 + 3 * u * t * t * s.y2 + t * t * t * s.y })
      }
    } else cur.closed = true
  }
  for (const c of out) {
    const a = c.pts[0]
    const b = c.pts[c.pts.length - 1]
    if (c.pts.length > 2 && Math.hypot(a.x - b.x, a.y - b.y) < 1e-3) c.pts.pop(), (c.closed = true)
  }
  return out.filter((c) => c.pts.length > 1)
}

/** a polyline moved `off` px to the left of the way it runs, its corners mitred (a sharp one at most four times `off`) */
function moved({ pts, closed }: { pts: Pt[]; closed: boolean }, off: number): Seg[] {
  const n = pts.length
  const normal = (i: number): Pt | undefined => {
    if (!closed && (i < 0 || i >= n - 1)) return undefined
    const a = pts[(i + n) % n]
    const b = pts[(i + 1 + n) % n]
    const len = Math.hypot(b.x - a.x, b.y - a.y) || 1
    return { x: (b.y - a.y) / len, y: -(b.x - a.x) / len }
  }
  const out: Seg[] = pts.map((p, i) => {
    const a = normal(i - 1) ?? normal(i)!
    const b = normal(i) ?? a
    const k = off / Math.max(1 + a.x * b.x + a.y * b.y, 0.125)
    return { k: i ? 'L' : 'M', x: p.x + (a.x + b.x) * k, y: p.y + (a.y + b.y) * k }
  })
  if (closed) out.push({ k: 'Z' })
  return out
}

/** the lines a compound line of width `w` along `d` is drawn as */
export function compoundLines(d: Seg[], w: number, cmpd: string): { d: Seg[]; w: number }[] {
  const parts = flatten(d)
  return (COMPOUND[cmpd] ?? []).map(([k, off]) => ({ d: parts.flatMap((p) => moved(p, off * w)), w: k * w }))
}

export const pathData = (d: Seg[]): string =>
  d.map((s) => (s.k === 'Z' ? 'Z' : s.k === 'C' ? `C${[s.x1, s.y1, s.x2, s.y2, s.x, s.y].map((v) => +v.toFixed(2)).join(' ')}` : `${s.k}${+s.x.toFixed(2)} ${+s.y.toFixed(2)}`)).join(' ')

export interface LineStyle {
  dash?: number[]
  cap: 'butt' | 'round' | 'square'
  join: 'miter' | 'round' | 'bevel'
  /** how far a pointed corner may reach, in line widths (`a:miter lim`) */
  miter?: number
}

/**
 * The dashes of a line drawn `width` wide. PowerPoint's dash is as long as the file says with its caps in it, while
 * SVG and PDF add a round or square cap at both ends: the dash is made a width shorter and the gap as much longer (a
 * dash no longer than the line is wide is a dot, or a square).
 */
export function dashArray(s: Stroke, width = s.w): number[] | undefined {
  const d = s.dash?.split(/[\s,]+/).map(Number).filter((v) => Number.isFinite(v) && v >= 0)
  if (!d || d.length < 2 || !d.some((v) => v > 0)) return undefined
  if (!s.cap) return d
  // (not zero: a square cap on no length has no direction to be square to)
  return d.map((v, i) => +(i % 2 ? v + width : Math.max(v - width, 0.01)).toFixed(2))
}

/** how a line is stroked; `join`: what corners are where the file says nothing */
export function lineStyle(s: Stroke, width = s.w, join: 'miter' | 'round' = 'round'): LineStyle {
  const dash = dashArray(s, width)
  return { ...(dash ? { dash } : {}), cap: s.cap ?? 'butt', join: s.join ?? join, ...(s.miter !== undefined ? { miter: s.miter } : {}) }
}

const END_SIZE: Record<EndSize, number> = { sm: 2, med: 3, lg: 5 }

/**
 * A line end at (x, y) pointing along (ux, uy), sized as PowerPoint sizes them (2, 3 or 5 times the line's width, a
 * width under 2 pt counted as 2 pt): its outline, whether it is stroked (an open arrow), how far the line stops short
 * of its end under it, and how long it is behind that end
 */
export function lineEnd(kind: string, x: number, y: number, ux: number, uy: number, lineW: number, w?: EndSize, len?: EndSize): { d: Seg[]; open?: boolean; inset: number; length: number } | null {
  const base = Math.max(lineW, 8 / 3)
  const hw = (base * END_SIZE[w ?? 'med']) / 2
  const l = base * END_SIZE[len ?? 'med']
  // along the line (a) and across it (b) from the end
  const p = (a: number, b: number) => ({ x: x + ux * a - uy * b, y: y + uy * a + ux * b })
  const poly = (...q: { x: number; y: number }[]): Seg[] => [{ k: 'M', ...q[0] }, ...q.slice(1).map((v) => ({ k: 'L' as const, ...v })), { k: 'Z' }]
  switch (kind) {
    case 'triangle':
      return { d: poly(p(0, 0), p(-l, hw), p(-l, -hw)), inset: l * 0.9, length: l }
    case 'stealth':
      return { d: poly(p(0, 0), p(-l, hw), p(-l * 0.6, 0), p(-l, -hw)), inset: l * 0.55, length: l * 0.6 }
    case 'diamond':
      return { d: poly(p(l / 2, 0), p(0, hw), p(-l / 2, 0), p(0, -hw)), inset: 0, length: l / 2 }
    case 'oval': {
      // an ellipse about the end, turned along the line
      const k = 0.5523
      const a = l / 2
      const pt = [p(a, 0), p(a, k * hw), p(k * a, hw), p(0, hw), p(-k * a, hw), p(-a, k * hw), p(-a, 0), p(-a, -k * hw), p(-k * a, -hw), p(0, -hw), p(k * a, -hw), p(a, -k * hw)]
      const d: Seg[] = [{ k: 'M', ...pt[0] }]
      for (let i = 0; i < 4; i++) {
        const [c1, c2, e] = [pt[i * 3 + 1], pt[i * 3 + 2], pt[(i * 3 + 3) % 12]]
        d.push({ k: 'C', x1: c1.x, y1: c1.y, x2: c2.x, y2: c2.y, x: e.x, y: e.y })
      }
      d.push({ k: 'Z' })
      return { d, inset: 0, length: a }
    }
    case 'arrow':
      return { d: [{ k: 'M', ...p(-l, hw) }, { k: 'L', ...p(0, 0) }, { k: 'L', ...p(-l, -hw) }], open: true, inset: lineW / 2, length: l }
    default:
      return null
  }
}

type Drawn = Exclude<Seg, { k: 'Z' }>

/** an open subpath run the other way */
function reversed(segs: Drawn[]): Drawn[] {
  const last = segs[segs.length - 1]
  const out: Drawn[] = [{ k: 'M', x: last.x, y: last.y }]
  for (let i = segs.length - 1; i > 0; i--) {
    const s = segs[i]
    const { x, y } = segs[i - 1]
    out.push(s.k === 'C' ? { k: 'C', x1: s.x2, y1: s.y2, x2: s.x1, y2: s.y1, x, y } : { k: 'L', x, y })
  }
  return out
}

/** the part of `s`, from `a`, up to `t` of it */
function upTo(a: Pt, s: Drawn, t: number): Drawn {
  const mix = (p: Pt, q: Pt) => ({ x: p.x + (q.x - p.x) * t, y: p.y + (q.y - p.y) * t })
  if (s.k !== 'C') return { k: 'L', ...mix(a, s) }
  const p1 = { x: s.x1, y: s.y1 }
  const p2 = { x: s.x2, y: s.y2 }
  const q = mix(a, p1)
  const r = mix(p1, p2)
  const c2 = mix(q, r)
  const end = mix(c2, mix(r, mix(p2, s)))
  return { k: 'C', x1: q.x, y1: q.y, x2: c2.x, y2: c2.y, x: end.x, y: end.y }
}

/** the point at `t` of `s`, from `a` */
function pointAt(a: Pt, s: Drawn, t: number): Pt {
  const e = upTo(a, s, t)
  return { x: e.x, y: e.y }
}

/** whether the way from `p` over `a` to `b` turns at `a` (a curve before `a` comes from its last control point) */
function turns(before: Drawn, a: Drawn, b: Pt): boolean {
  const p = a.k === 'C' ? { x: a.x2, y: a.y2 } : before
  const [ux, uy, vx, vy] = [a.x - p.x, a.y - p.y, b.x - a.x, b.y - a.y]
  return Math.abs(ux * vy - uy * vx) > 0.2 * Math.hypot(ux, uy) * Math.hypot(vx, vy)
}

/** an open subpath stopped where it is `dist` from its end, measured straight: what is nearer is under the head */
function stopShort(segs: Drawn[], dist: number): Drawn[] {
  const tip = segs[segs.length - 1]
  const far = (p: Pt) => Math.hypot(p.x - tip.x, p.y - tip.y) > dist
  for (let i = segs.length - 1; i > 0; i--) {
    const a = segs[i - 1]
    if (!far(a)) {
      // (a last straight leg shorter than the cut goes, up to its corner: cut into the leg before the corner, the line
      // would end away from its head)
      if (i > 1 && segs[i].k === 'L' && turns(segs[i - 2], a, segs[i])) return segs.slice(0, i)
      continue
    }
    // (a straight last part needs no search, and most arrows are on one)
    if (i === segs.length - 1 && segs[i].k === 'L') return [...segs.slice(0, i), upTo(a, segs[i], 1 - dist / Math.hypot(a.x - tip.x, a.y - tip.y))]
    // where this segment comes within `dist` of the tip, by halving
    let lo = 0
    let hi = 1
    for (let k = 0; k < 24; k++) {
      const mid = (lo + hi) / 2
      if (far(pointAt(a, segs[i], mid))) lo = mid
      else hi = mid
    }
    return [...segs.slice(0, i), upTo(a, segs[i], lo)]
  }
  return segs
}

/** where the line comes from as it reaches its end: the last point before the end that is not the end */
function comingFrom(segs: Drawn[]): Pt | undefined {
  const tip = segs[segs.length - 1]
  const apart = (p: Pt) => Math.hypot(p.x - tip.x, p.y - tip.y) > 1e-6
  for (let i = segs.length - 1; i > 0; i--) {
    const s = segs[i]
    if (s.k === 'C') {
      if (apart({ x: s.x2, y: s.y2 })) return { x: s.x2, y: s.y2 }
      if (apart({ x: s.x1, y: s.y1 })) return { x: s.x1, y: s.y1 }
    }
    if (apart(segs[i - 1])) return segs[i - 1]
  }
  return undefined
}

export interface LineEnds {
  /** the outline, stopped short under its heads */
  line: Seg[]
  heads: { d: Seg[]; open?: boolean }[]
}

/**
 * A path with the ends of line `s` on it: the head on the start of its first subpath, the tail on the end of its last,
 * where they are open. The line stops short under a head, so that a thick one does not run past the head's point.
 */
export function withEnds(d: Seg[], s: Stroke): LineEnds {
  const subs = subpaths(d).map((x) => ({ closed: x.closed, segs: x.segs }))
  const heads: LineEnds['heads'] = []
  const end = (segs: Drawn[], kind: string, w: EndSize | undefined, len: EndSize | undefined): Drawn[] => {
    const tip = segs[segs.length - 1]
    const from = comingFrom(segs)
    if (!from) return segs
    const size = Math.hypot(tip.x - from.x, tip.y - from.y)
    const shape = lineEnd(kind, tip.x, tip.y, (tip.x - from.x) / size, (tip.y - from.y) / size, s.w, w, len)
    if (!shape) return segs
    heads.push({ d: shape.d, ...(shape.open ? { open: true } : {}) })
    // (a round or square cap reaches half a width past where the line stops)
    const inset = s.cap ? Math.min(shape.length, shape.inset + s.w / 2) : shape.inset
    // no further than half of the line: of the straight way between its points
    let long = 0
    for (let i = 1; i < segs.length; i++) long += Math.hypot(segs[i].x - segs[i - 1].x, segs[i].y - segs[i - 1].y)
    const cut = Math.min(inset, long / 2)
    return cut > 0 ? stopShort(segs, cut) : segs
  }
  const last = subs[subs.length - 1]
  if (s.tail && last && !last.closed) last.segs = end(last.segs as Drawn[], s.tail, s.tailW, s.tailLen)
  const first = subs[0]
  if (s.head && first && !first.closed) first.segs = reversed(end(reversed(first.segs as Drawn[]), s.head, s.headW, s.headLen))
  return { line: subs.flatMap((x) => x.segs), heads }
}
