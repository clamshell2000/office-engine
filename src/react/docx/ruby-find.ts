/**
 * Find over text with a phonetic guide (a ruby). To the editor it is one object, so a search reads its base as the text
 * around it, and its guide by itself: a match says where in the object it is.
 */
import type { Inline } from '../../core/docx/types'
import { rlen, type RRun } from '../edit/rich'

export interface RubyMatch {
  /** it is in a guide, which is a text of its own: `a` and `b` are around its object */
  guide?: boolean
  /** of the base: how far into the object at `a` the match begins, and into the one before `b` it ends */
  from?: number
  to?: number
}

export interface TextMatch {
  a: number
  b: number
  /** present where the match takes in a ruby, or part of one */
  ruby?: RubyMatch
}

/** `scan` finds in runs, `search` in a text; at most `max` matches, in the order of the text */
export function findRuby(runs: Inline[], q: string, max: number, scan: (runs: Inline[]) => [number, number][], search: (text: string, q: string, max: number) => [number, number][]): TextMatch[] {
  if (!runs.some((r) => r.t === 'ref' && r.ruby)) return scan(runs).map(([a, b]) => ({ a, b }))
  // the runs with each base as text of its own, and where each ruby stands in both
  const rubies: { o: number; at: number; n: number }[] = []
  const guides: TextMatch[] = []
  let [o, at] = [0, 0]
  const open = runs.map((r): Inline => {
    const n = rlen(r as RRun)
    if (r.t !== 'ref' || !r.ruby) {
      o += n
      at += n
      return r
    }
    rubies.push({ o, at, n: r.text.length })
    if (r.tc?.k !== 'del' && search(r.ruby.text, q, 1).length) guides.push({ a: o, b: o + 1, ruby: { guide: true } })
    o++
    at += r.text.length
    return { t: 'text', text: r.text, s: r.s, ...(r.tc ? { tc: r.tc } : {}) }
  })
  // (a place of `open` behind the bases before it is that much further on than the paragraph's own)
  const back = (x: number) => x - rubies.reduce((n, r) => (r.at + r.n <= x ? n + r.n - 1 : n), 0)
  const out = scan(open).map(([a, b]): TextMatch => {
    let [start, end] = [-1, -1]
    let ruby: RubyMatch | undefined
    for (const r of rubies) {
      if (r.at + r.n <= a || r.at >= b) continue
      ruby ??= {}
      if (a >= r.at) [start, ruby.from] = [r.o, a - r.at]
      if (b <= r.at + r.n) [end, ruby.to] = [r.o + 1, b - r.at]
    }
    return { a: start < 0 ? back(a) : start, b: end < 0 ? back(b) : end, ...(ruby ? { ruby } : {}) }
  })
  return [...out, ...guides].sort((x, y) => x.a - y.a || x.b - y.b).slice(0, max)
}

/** the element of the ruby that is the object at `o` of a paragraph drawn as `parts` */
function rubyAt(parts: Iterable<Element>, o: number): Element | undefined {
  for (const p of parts) for (const el of p.querySelectorAll(`[data-obj][data-o="${o}"] ruby`)) if (el.closest('[data-pa], [data-at]') === p) return el
  return undefined
}

/** the place `n` letters into the base of the ruby `el` */
function inBase(el: Element, n: number): [Node, number] | undefined {
  const walk = el.ownerDocument.createTreeWalker(el, NodeFilter.SHOW_TEXT)
  for (let node = walk.nextNode(); node; node = walk.nextNode()) {
    const len = node.textContent!.length
    if (n <= len) return [node, n]
    n -= len
  }
  return undefined
}

/** narrows the ranges of a match (one a part of its paragraph) to the letters of a base it begins or ends in */
export function intoRuby(ranges: Range[], parts: Iterable<Element>, m: TextMatch): Range[] {
  if (!m.ruby || m.ruby.guide || !ranges.length) return ranges
  const list = [...parts]
  // (a header drawn on several pages has a range and a ruby on each: each is narrowed by its own)
  for (const range of ranges) {
    const own = list.filter((p) => range.intersectsNode(p))
    const ends = [
      [m.ruby.from, m.a, 'setStart'],
      [m.ruby.to, m.b - 1, 'setEnd'],
    ] as const
    for (const [n, o, set] of ends) {
      const el = n === undefined ? undefined : rubyAt(own, o)
      const place = el && inBase(el, n!)
      if (place) range[set](...place)
    }
  }
  return ranges
}

/** marks the guides found (the style sheet draws them, so that no range can take them in); `current` is the one gone to */
export function markGuides(root: Element, found: { parts: Iterable<Element>; o: number; current: boolean }[]) {
  for (const rt of root.querySelectorAll('rt[data-found]')) rt.removeAttribute('data-found')
  for (const { parts, o, current } of found) rubyAt(parts, o)?.querySelector('rt')?.setAttribute('data-found', current ? 'current' : '')
}
