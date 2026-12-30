/**
 * Two changes of the text of one box of a slide, put together. An edit says what the paragraphs were and what they are
 * now (`a:p` elements); a copy whose text another has changed meanwhile puts the difference into the text it has. The
 * paragraphs are merged as those of a document are (`mergeParas`): here they are only given that shape, and taken back.
 */
import { paraKey, rawItems } from '../core/pptx/paras'
import { clone, escText, isNode, kidOf, local, parseRaw, prefixOf, serialize, textContent, type RNode } from '../core/raw'
import type { Inline, Paragraph } from '../core/docx/types'
import { mergeParas, paraEdit, relooked, type Cut } from '../react/docx/merge'
import { namesOf } from '../react/docx/given'
import { normalize, textDiffs, type RRun } from '../react/edit/rich'

/** stands between two paragraphs in the text of all of them; not a character XML can hold */
const SEP = '\uFFFF'

/**
 * The properties of a run or a paragraph by name, so that bold given by one and italic by the other are both there: an
 * attribute as it is written (with its quotes), a child element as XML. Children of which an element has one only (a
 * fill, a bullet) share a name.
 */
type Props = Record<string, string>

const ONE_OF: [string, RegExp][] = [
  ['fill', /^(noFill|solidFill|gradFill|blipFill|pattFill|grpFill)$/],
  ['effects', /^effect(Lst|Dag)$/],
  ['underLine', /^uLn(Tx)?$/],
  ['underFill', /^uFill(Tx)?$/],
  ['buColor', /^buClr(Tx)?$/],
  ['buSize', /^buSz(Tx|Pct|Pts)$/],
  ['buFace', /^buFont(Tx)?$/],
  ['buMark', /^bu(None|AutoNum|Char|Blip)$/],
]
/** the order the schema has them in (`a:rPr`, and `a:pPr`) */
const ORDER = ['ln', 'fill', 'effects', 'highlight', 'underLine', 'underFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'lnSpc', 'spcBef', 'spcAft', 'buColor', 'buSize', 'buFace', 'buMark', 'tabLst', 'defRPr', 'extLst']
const nameOf = (tag: string) => ONE_OF.find(([, re]) => re.test(tag))?.[0] ?? tag
const rank = (name: string) => (ORDER.indexOf(name) + 1 || ORDER.length)

function propsOf(n: RNode | undefined, before = ''): Props {
  const out: Props = {}
  if (!n) return out
  // (none is called as something every object has, `constructor` say: those who do not have it would seem to)
  const put = (name: string, value: string) => {
    if (!(name in Object.prototype)) out[name] = value
  }
  for (const [, name, value] of n.a.matchAll(/([\w.:-]+)\s*=\s*("[^"]*"|'[^']*')/g)) put(before + name, value)
  for (const c of n.c) if (isNode(c)) put(before + nameOf(local(c.q)), serialize(c))
  return out
}

/** the element of properties `p` (those under `before`), or none when nothing is said */
function element(q: string, p: Props, before = ''): RNode | undefined {
  let a = ''
  const kids: [number, RNode][] = []
  for (const [key, value] of Object.entries(p)) {
    if (before ? !key.startsWith(before) : key.startsWith('E')) continue
    const name = key.slice(before.length)
    if (value.startsWith('<')) kids.push([rank(name), parseRaw(value)[0] as RNode])
    else a += ` ${name}=${value}`
  }
  if (!a && !kids.length) return undefined
  return { q, a, self: !kids.length, c: kids.sort((x, y) => x[0] - y[0]).map(([, k]) => k) }
}

/** a paragraph in the shape of one of a document: a field and an equation are one character each */
type Para = Paragraph & { node: RNode }

function paraOf(node: RNode, pid: number): Para {
  const runs: RRun[] = rawItems(node).map((c): RRun => {
    const kind = local(c.q)
    if (kind === 'r') return { t: 'text', text: textContent(kidOf(c, 't') ?? { q: 't', a: '', c: [], self: true }), s: propsOf(kidOf(c, 'rPr')) }
    if (kind === 'br') return { t: 'text', text: '\n', s: propsOf(kidOf(c, 'rPr')) }
    return { t: kind === 'fld' ? 'fld' : 'eq', src: serialize(c) }
  })
  const ps = { ...propsOf(kidOf(node, 'pPr')), ...propsOf(kidOf(node, 'endParaRPr'), 'E') }
  return { t: 'p', pid, node, ps: ps as Paragraph['ps'], runs: normalize(runs) as Inline[] }
}

/** `p` as an `a:p`; `A`: the prefix of its names */
function nodeOf(p: Paragraph, A: string): RNode {
  const ps = p.ps as Props
  const c: RNode[] = []
  const ppr = element(A + 'pPr', ps)
  if (ppr) c.push(ppr)
  for (const r of p.runs as unknown as (RRun & { src?: string })[]) {
    if (r.t !== 'text') {
      c.push(parseRaw(r.src as string)[0] as RNode)
      continue
    }
    const rPr = element(A + 'rPr', (r.s ?? {}) as Props)
    r.text!.split('\n').forEach((text, i) => {
      if (i) c.push({ q: A + 'br', a: '', self: !rPr, c: rPr ? [clone(rPr)] : [] })
      if (text) c.push({ q: A + 'r', a: '', self: false, c: [...(rPr ? [clone(rPr)] : []), { q: A + 't', a: '', self: false, c: [escText(text)] }] })
    })
  }
  const end = element(A + 'endParaRPr', ps, 'E')
  if (end) c.push(end)
  return { q: A + 'p', a: '', self: !c.length, c }
}

const textOf = (p: Paragraph) => (p.runs as unknown as RRun[]).map((r) => (r.t === 'text' ? r.text : '\uFFFC')).join('')

/**
 * What the change of the paragraphs `was` to `now` replaced, and which of `now` each of `was` still is: a paragraph is
 * there as long as its start is. Those of `now` that are new get numbers from `fresh`.
 */
function changed(was: Para[], now: Para[], fresh: number): Cut[] {
  const a = was.map(textOf).join(SEP)
  const b = now.map(textOf).join(SEP)
  const cuts: Cut[] = []
  let shift = 0
  // (two places of one word changed between two writes are two places: what others put between them stays there)
  // (by characters: words that an Enter cut in two are not the ones that were there, and their letters are)
  for (const { at, del, ins } of textDiffs(a, b, /[^]/gu)) {
    let [from, to] = [at, at + shift]
    // Among equal characters it is not told which were put in (or taken out): whole paragraphs are, from the break
    // before them, so that the one in front keeps its start
    if (!del || !ins) {
      const [text, start, n] = del ? [a, from, del] : [b, to, ins]
      const least = cuts.length ? cuts[cuts.length - 1][0] + cuts[cuts.length - 1][1] : 0
      let best = 0
      for (let back = 1; from - back >= least && text[start - back] === text[start - back + n]; back++) if (text[start - back] === SEP) best = back
      ;[from, to] = [from - best, to - best]
    }
    cuts.push([from, del, ins])
    shift += ins - del
  }
  // the breaks that were kept, and the paragraphs that start at them
  const breaks = (text: string) => [...text.matchAll(/\uFFFF/g)].map((m) => m.index)
  const [as, bs] = [breaks(a), breaks(b)]
  const kept = new Map<number, number>()
  let [i, j] = [0, 0]
  for (const [at, del, ins] of [...cuts, [a.length, 0, 0] as Cut]) {
    for (let k = 0; k < as.length; k++) if (as[k] >= i && as[k] < at) kept.set(j + as[k] - i, k + 1)
    j += at - i + ins
    i = at + del
  }
  now.forEach((p, n) => {
    const k = n ? kept.get(bs[n - 1]) : 0
    p.pid = k === undefined ? fresh + n : was[k].pid
  })
  return cuts
}

function editOf(was: Para[], now: Para[], fresh: number) {
  const cuts = changed(was, now, fresh)
  const before = was.map((p) => p.pid!)
  const base = was.map(textOf)
  const names = new Set<string>()
  const look = relooked(was, now, cuts, names)
  return paraEdit(before, base, now, cuts, look, namesOf(names))
}

export interface MergedText {
  paras: RNode[]
  /** by the number of each paragraph there was, its number now (-1: gone) */
  to: number[]
}

/**
 * The change of the paragraphs `was` to `mine`, made in `cur`, which is `was` with what others changed. Where both gave
 * the same thing another look, that of `mine` stays: it comes later. Undefined: nothing of `cur` differs from `was`, or
 * the two cannot be told apart, and `mine` is written as it is. `apart`: a change taken back or made again, which is
 * not done where they have written over what it would replace (undefined too): the old text would come beside theirs.
 * `back`: the change is an Undo. What it brings back and they have brought back too (both deleted the same word) is
 * there once.
 */
export function mergeText(was: RNode[], mine: RNode[], cur: RNode[], { apart = false, back = false } = {}): MergedText | undefined {
  if (!was.length || !mine.length || !cur.length) return undefined
  const [w, m, c] = [was, mine, cur].map((list) => list.map(paraKey))
  const same = (x: string[], y: string[]) => x.length === y.length && x.every((k, i) => k === y[i])
  if (same(w, c)) return undefined
  const base = was.map((p, i) => paraOf(p, i + 1))
  const ours = mine.map((p) => paraOf(p, 0))
  const theirs = cur.map((p) => paraOf(p, 0))
  const b = editOf(base, theirs, 2_000_000)
  const a = editOf(base, ours, 1_000_000)
  if (!a || !b) return undefined
  const over = ([at, del, ins]: Cut) => !!del && !!ins && b.cuts.some(([from, n]) => from < at + del && at < from + n)
  if (apart && a.cuts.some(over)) return undefined
  const change = mergeParas(a, b, false, back)
  if (change === undefined) return undefined
  let out: Paragraph[] = theirs
  if (change) {
    const at = theirs.findIndex((p) => p.pid === change.before[0])
    if (at < 0) return undefined
    out = [...theirs.slice(0, at), ...change.next, ...theirs.slice(at + change.before.length)]
  }
  // (a paragraph that says what one of the three says is that one, with all its bytes)
  const known = new Map<string, RNode>()
  for (const [list, keys] of [[mine, m], [was, w], [cur, c]] as const) keys.forEach((k, i) => known.set(k, list[i]))
  const A = prefixOf(cur[0].q)
  const paras = out.map((p) => {
    const made = nodeOf(p, A)
    return clone(known.get(paraKey(made)) ?? made)
  })
  const now = new Map(out.map((p, i) => [p.pid, i]))
  return { paras, to: theirs.map((p) => now.get(p.pid) ?? -1) }
}
