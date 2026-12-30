/**
 * The animations of a slide (`p:timing`) as what belongs to shapes: the part of it that goes with shapes that are
 * copied, how it is put on the slide they are pasted or duplicated on, and the numbers of the paragraphs it names,
 * which follow the paragraphs of a text that is edited.
 *
 *   tnLst > par > cTn (root) > childTnLst > seq (main: on clicks) | seq (on a click of a shape) | video | audio
 *   seq > cTn > childTnLst > par (a click) > cTn > childTnLst > par (starts together) > cTn > childTnLst > par (effect)
 *
 * (`bldLst` says of each animated shape how its text is built up.)
 */
import { clone, el, getAttr, isNode, kidOf, kidsOf, local, prefixOf, rootEl, serialize, setAttr, type RChild, type RNode } from '../raw'
import { aimedAt, builds, each, keepSequences, pruneTiming } from './prune'
import type { IdMap } from './joins'

const elements = (n: RNode | undefined): RNode[] => (n ? n.c.filter(isNode) : [])

/** `n`, or for an `mc:AlternateContent` what its choice holds */
function chosen(n: RNode): RNode {
  return local(n.q) === 'AlternateContent' ? (elements(kidOf(n, 'Choice'))[0] ?? n) : n
}

/** the `p:timing` of a slide (also one written for newer readers only) */
export function timingOf(nodes: RChild[]): RNode | undefined {
  for (const c of elements(rootEl(nodes))) if (local(chosen(c).q) === 'timing') return chosen(c)
  return undefined
}

/** the shapes `x` and what is below it aim at */
export function aims(x: RNode | undefined, out = new Set<number>()): Set<number> {
  if (x) each(x, (n) => getAttr(n, 'spid') !== undefined && out.add(Number(getAttr(n, 'spid'))))
  return out
}

const childList = (par: RNode | undefined) => kidOf(kidOf(par, 'cTn'), 'childTnLst')
/** the list the sequences and media of a slide are in */
const rootList = (timing: RNode) => childList(kidOf(kidOf(timing, 'tnLst'), 'par'))
const nodeType = (n: RNode | undefined) => getAttr(kidOf(n, 'cTn') ?? { q: '', a: '', c: [], self: true }, 'nodeType')
const isMain = (n: RNode) => local(chosen(n).q) === 'seq' && nodeType(chosen(n)) === 'mainSeq'

const interactive = (n: RNode) => local(chosen(n).q) === 'seq' && nodeType(chosen(n)) === 'interactiveSeq'
/** the shapes a click on which starts the sequence `seq` */
const triggersOf = (seq: RNode) => aims(kidOf(kidOf(chosen(seq), 'cTn'), 'stCondLst'))

/**
 * What of `timing` is wholly of the shapes `ids`: their effects with the clicks they come on, what a click on one of
 * them (or on one of the shapes `there`, which stay where the copy goes) starts among them, the playing of their media
 * and their build entries. `left`: how many effects of theirs also need another shape, and are not in it; `lost`: how
 * many of those are on one of them.
 */
export function animationsOf(timing: RNode | undefined, ids: ReadonlySet<number>, there: ReadonlySet<number> = new Set()): { timing?: RNode; left: number; lost: number } {
  if (!timing) return { left: 0, lost: 0 }
  const copy = clone(timing)
  const settle = keepSequences(copy)
  let left = 0
  let lost = 0
  const all = (s: Set<number>) => s.size > 0 && [...s].every((i) => ids.has(i))
  const some = (s: Set<number>) => [...s].some((i) => ids.has(i))
  const effects = (x: RNode) => {
    const found: RNode[] = []
    each(x, (c) => void (getAttr(c, 'presetID') !== undefined && found.push(c)))
    return found.length ? found : [x]
  }
  const whole = (x: RNode) => {
    const at = aims(x)
    if (all(at)) return true
    if (some(at)) {
      left += effects(x).length
      lost += effects(x).filter((e) => some(aims(e))).length
    }
    return false
  }
  // the steps of the main sequence: a click, what starts together in it, an effect
  const filter = (list: RNode, depth: number): boolean => {
    list.c = list.c.filter((c) => {
      if (!isNode(c)) return true
      if (depth < 2 && local(c.q) === 'par' && childList(c)) return filter(childList(c)!, depth + 1)
      return whole(c)
    })
    return list.c.some(isNode)
  }
  const top = rootList(copy)
  if (top) {
    top.c = top.c.filter((c) => {
      if (!isNode(c)) return true
      const steps = childList(chosen(c))
      if (isMain(c)) return !!steps && filter(steps, 0)
      // (what a click on a shape starts: as the main sequence's, where the shape to click comes along or is there)
      if (interactive(c) && steps && [...triggersOf(c)].every((i) => ids.has(i) || there.has(i))) return filter(steps, 0)
      return whole(c)
    })
  }
  settle()
  const built = builds(copy)
  const bld = kidOf(copy, 'bldLst')
  if (bld) bld.c = bld.c.filter((c) => isNode(c) && ids.has(Number(getAttr(c, 'spid'))) && built.has(`${getAttr(c, 'spid')}:${getAttr(c, 'grpId')}`))
  copy.c = copy.c.filter((c) => !isNode(c) || local(c.q) === 'tnLst' || (c === bld && bld.c.length > 0))
  return { ...(elements(top).length ? { timing: copy } : {}), left, lost }
}

/** takes out of the slide's animations all that aims at the shapes `ids` */
export function removeAnimations(nodes: RChild[], ids: Set<number>) {
  const timing = timingOf(nodes)
  if (timing && pruneTiming(timing, aimedAt(ids), ids)) dropTiming(nodes, timing)
}

/** the shapes a click on which starts something, in `timing` */
export function triggers(timing: RNode | undefined): Set<number> {
  const out = new Set<number>()
  for (const c of elements(rootList(timing!))) if (interactive(c)) for (const i of triggersOf(c)) out.add(i)
  return out
}

/** all that `timing` says of the shapes `ids`, as text: to tell whether it says it still */
export function saidOf(timing: RNode | undefined, ids: ReadonlySet<number>): string {
  if (!timing) return ''
  const out: string[] = []
  const has = (x: RNode) => [...aims(x)].some((i) => ids.has(i))
  const look = (list: RNode | undefined, depth: number) => {
    for (const c of elements(list)) {
      if (depth < 2 && local(c.q) === 'par' && childList(c)) look(childList(c), depth + 1)
      else if (has(c)) out.push(serialize([c]))
    }
  }
  for (const c of elements(rootList(timing))) {
    // (of what a click on a shape starts, its steps one by one: more may be added for other shapes)
    if (isMain(c)) look(childList(chosen(c)), 0)
    else if (interactive(c)) {
      const had = out.length
      look(childList(chosen(c)), 0)
      const trigger = kidOf(kidOf(chosen(c), 'cTn'), 'stCondLst')
      if (trigger && (out.length > had || has(trigger))) out.push(serialize([trigger]))
    } else if (has(c)) out.push(serialize([c]))
  }
  for (const c of elements(kidOf(timing, 'bldLst'))) if (ids.has(Number(getAttr(c, 'spid')))) out.push(serialize([c]))
  return out.join('')
}

/** every reference of `timing` to a shape of `now`, to the shape's new id */
export function retarget(timing: RNode, now: IdMap) {
  each(timing, (n) => {
    const to = getAttr(n, 'spid') === undefined ? undefined : now.get(Number(getAttr(n, 'spid')))
    if (to !== undefined) setAttr(n, 'spid', String(to))
  })
}

/** puts `timing` on a slide that has none, after what comes before it in the schema */
export function placeTiming(nodes: RChild[], timing: RNode) {
  const root = rootEl(nodes)!
  const ext = root.c.findIndex((c) => isNode(c) && local(c.q) === 'extLst')
  root.c.splice(ext < 0 ? root.c.length : ext, 0, timing)
  root.self = false
}

/** the slide's `p:timing`, made where it has none */
function ensureTiming(nodes: RChild[]): RNode {
  const found = timingOf(nodes)
  if (found) return found
  const timing = el(prefixOf(rootEl(nodes)!.q) + 'timing')
  placeTiming(nodes, timing)
  return timing
}

/** the child `name` of `n`, made at the end of it (or at its start) where there is none */
function ensure(n: RNode, name: string, attrs: Record<string, string> = {}, first = false): RNode {
  let c = kidOf(n, name)
  if (!c) {
    c = el(prefixOf(n.q) + name, attrs)
    if (first) n.c.unshift(c)
    else n.c.push(c)
    n.self = false
  }
  return c
}

const add = (n: RNode, ...c: RNode[]) => {
  n.c.push(...c)
  n.self = false
}

/**
 * Puts `carried` (see `animationsOf`), with its references to shapes already to the shapes there, at the end of the
 * slide's animations: its clicks after the slide's, and what starts on the click of a shape and the media beside them.
 */
export function addAnimations(nodes: RChild[], carried: RNode) {
  const timing = ensureTiming(nodes)
  const P = prefixOf(timing.q)
  const tnLst = ensure(timing, 'tnLst', {}, true)
  const rootPar = ensure(tnLst, 'par')
  const rootTn = ensure(rootPar, 'cTn', { id: '1', dur: 'indefinite', restart: 'never', nodeType: 'tmRoot' })
  const top = ensure(rootTn, 'childTnLst')

  let max = 1
  each(timing, (n) => void (local(n.q) === 'cTn' && (max = Math.max(max, Number(getAttr(n, 'id')) || 0))))
  // the time nodes that come get numbers of their own, by which one of them may name another
  const renamed = new Map<string, string>()
  const number = (x: RNode) =>
    each(x, (n) => {
      if (local(n.q) !== 'cTn') return
      const was = getAttr(n, 'id')
      setAttr(n, 'id', String(++max))
      if (was !== undefined) renamed.set(was, String(max))
    })
  const came: RNode[] = []

  /** what starts it, for a sequence of a click on a shape */
  const starts = (seq: RNode) => (interactive(seq) ? [...triggersOf(seq)].sort().join() : '')
  for (const c of elements(rootList(carried))) {
    const same = starts(c) ? elements(top).find((x) => starts(x) === starts(c)) : undefined
    if (same) {
      // (the slide has something start on a click of that shape: these come on further clicks of it)
      const list = ensure(ensure(chosen(same), 'cTn'), 'childTnLst')
      for (const step of elements(childList(chosen(c)))) {
        number(step)
        onClick(step)
        for (const cond of elements(kidOf(kidOf(chosen(step), 'cTn'), 'stCondLst'))) if (getAttr(cond, 'evt') === undefined) setAttr(cond, 'delay', 'indefinite')
        came.push(step)
        add(list, step)
      }
      continue
    }
    if (!isMain(c)) {
      number(c)
      came.push(c)
      add(top, c)
      continue
    }
    const from = chosen(c)
    let main = elements(top).find(isMain)
    const fresh = !main || !elements(childList(chosen(main))).length
    if (!main) {
      main = el(P + 'seq', { concurrent: '1', nextAc: 'seek' })
      const slide = (name: string, evt: string) => el(P + name, {}, [el(P + 'cond', { evt, delay: '0' }, [el(P + 'tgtEl', {}, [el(P + 'sldTgt')])])])
      add(main, el(P + 'cTn', { id: String(++max), dur: 'indefinite', nodeType: 'mainSeq' }), slide('prevCondLst', 'onPrev'), slide('nextCondLst', 'onNext'))
      top.c.unshift(main)
      top.self = false
    }
    const mainTn = ensure(chosen(main), 'cTn', { dur: 'indefinite', nodeType: 'mainSeq' })
    // (a step that starts by itself names the sequence it starts with)
    const was = getAttr(kidOf(from, 'cTn')!, 'id')
    if (was !== undefined) renamed.set(was, getAttr(mainTn, 'id') ?? was)
    const steps = elements(childList(from))
    steps.forEach((step, i) => {
      number(step)
      // after other clicks there is no start of the slide to begin on: it comes on a click
      if (i === 0 && !fresh) onClick(step)
      came.push(step)
    })
    add(ensure(mainTn, 'childTnLst'), ...steps)
  }
  for (const x of came) {
    each(x, (n) => {
      const to = local(n.q) === 'tn' ? renamed.get(getAttr(n, 'val') ?? '') : undefined
      if (to !== undefined) setAttr(n, 'val', to)
    })
  }
  const bld = elements(kidOf(carried, 'bldLst'))
  if (bld.length) {
    let list = kidOf(timing, 'bldLst')
    if (!list) {
      list = el(P + 'bldLst')
      timing.c.splice(timing.c.indexOf(tnLst) + 1, 0, list)
    }
    add(list, ...bld)
  }
}

/** makes the click step `step` one that waits for its click */
function onClick(step: RNode) {
  const par = chosen(step)
  const start = kidOf(kidOf(par, 'cTn'), 'stCondLst')
  if (start) start.c = start.c.filter((c) => !(isNode(c) && getAttr(c, 'evt') === 'onBegin'))
  let first: RNode | undefined
  each(par, (n) => void (!first && /^(clickEffect|withEffect|afterEffect)$/.test(getAttr(n, 'nodeType') ?? '') && (first = n)))
  if (first) setAttr(first, 'nodeType', 'clickEffect')
}

// ---------------------------------------------------------------- paragraphs

/** what a paragraph says */
export function paragraphText(p: RNode): string {
  let text = ''
  each(p, (n) => {
    if (local(n.q) === 't') text += n.c.filter((c) => typeof c === 'string').join('')
    else if (local(n.q) === 'br') text += '\n'
  })
  return text
}

/** what each paragraph of `shape` says, to tell which of them an edit left, added or took away */
export function paragraphsOf(shape: RNode): string[] {
  return kidsOf(kidOf(shape, 'txBody'), 'p').map(paragraphText)
}

/** a paragraph of a text: what it says, and, where the edit says it, the paragraph it was built from (`PParaSpec.k`) */
export interface Line { text: string; k?: number }

/** how much says that two paragraphs are one: the text before the source, which a line split off another has too */
const likeness = (a: Line, b: Line) => (a.text === b.text ? (a.k === b.k ? 3 : 2) : a.k !== undefined && a.k === b.k ? 1 : 0)

/**
 * By old paragraph number its new one (-1: it is gone), where `now` paragraphs took the place of `was`: those that are
 * alike the most, in order; between two of them, the others by position (one typed over is still that one).
 */
export function movedTo(was: Line[], now: Line[]): number[] {
  const to = was.map(() => -1)
  let lead = 0
  while (lead < was.length && lead < now.length && likeness(was[lead], now[lead]) === 3) (to[lead] = lead), lead++
  let tail = 0
  while (tail < was.length - lead && tail < now.length - lead && likeness(was[was.length - 1 - tail], now[now.length - 1 - tail]) === 3) {
    to[was.length - 1 - tail] = now.length - 1 - tail
    tail++
  }
  const n = was.length - lead - tail
  const m = now.length - lead - tail
  const anchors: [number, number][] = []
  // (two long texts with nothing in common at either end: by position alone)
  if (n * m <= 4_000_000) {
    const w = m + 1
    const best = new Int32Array((n + 1) * w)
    for (let i = n - 1; i >= 0; i--) {
      for (let j = m - 1; j >= 0; j--) {
        const like = likeness(was[lead + i], now[lead + j])
        best[i * w + j] = Math.max(best[(i + 1) * w + j], best[i * w + j + 1], like ? like + best[(i + 1) * w + j + 1] : 0)
      }
    }
    for (let i = 0, j = 0; i < n && j < m; ) {
      const like = likeness(was[lead + i], now[lead + j])
      if (like && best[i * w + j] === like + best[(i + 1) * w + j + 1]) anchors.push([i++, j++])
      else if (best[i * w + j] === best[i * w + j + 1]) j++
      else i++
    }
  }
  anchors.push([n, m])
  let i = 0
  let j = 0
  for (const [a, b] of anchors) {
    for (let k = 0; i + k < a && j + k < b; k++) to[lead + i + k] = lead + j + k
    if (a < n) to[lead + a] = lead + b
    i = a + 1
    j = b + 1
  }
  return to
}

/** the paragraphs an effect is of, when it is of paragraphs of the shape `sid` and of nothing else */
function rangesOf(effect: RNode, sid: number): RNode[] | undefined {
  const out: RNode[] = []
  let other = false
  each(effect, (n) => {
    if (local(n.q) !== 'spTgt') return
    const rg = kidOf(kidOf(n, 'txEl'), 'pRg')
    if (Number(getAttr(n, 'spid')) === sid && rg) out.push(rg)
    else other = true
  })
  return other || !out.length ? undefined : out
}

/**
 * The text of shape `sid` now has `count` paragraphs, the old ones at `to` (see `movedTo`): the effects on them
 * follow. Those of a paragraph that is gone go, with what is then left of nothing; a new one in a text that comes on
 * paragraph by paragraph gets those of the paragraph before it (at the start, of the one after it), as a step of its
 * own where that one is.
 */
export function retime(nodes: RChild[], sid: number, to: number[], count: number, copy = true) {
  const timing = timingOf(nodes)
  if (!timing || (to.length === count && to.every((x, i) => x === i))) return
  let named = false
  each(timing, (n) => void (named ||= local(n.q) === 'pRg'))
  if (!named) return
  // the effects by the paragraphs they are of, then their numbers as they are now
  const gone = new Set<RNode>()
  each(timing, (n) => {
    if (local(n.q) !== 'spTgt' || Number(getAttr(n, 'spid')) !== sid) return
    const rg = kidOf(kidOf(n, 'txEl'), 'pRg')
    if (!rg) return
    const st = Number(getAttr(rg, 'st'))
    const end = Number(getAttr(rg, 'end'))
    const kept = []
    for (let i = st; i <= end && i < to.length; i++) if (to[i] >= 0) kept.push(to[i])
    if (!kept.length) return void gone.add(rg)
    setAttr(rg, 'st', String(kept[0]))
    setAttr(rg, 'end', String(kept[kept.length - 1]))
  })
  // an effect of paragraphs that are all gone, or a behaviour of one that stands in no such effect
  const effectGoes = (n: RNode) => {
    const tn = kidOf(n, 'cTn')
    const effect = local(n.q) === 'par' && !!tn && (getAttr(tn, 'presetID') !== undefined || /^(click|with|after)Effect$/.test(getAttr(tn, 'nodeType') ?? ''))
    if (!effect && !kidOf(n, 'cBhvr')) return false
    const at = rangesOf(n, sid)
    return !!at && at.every((r) => gone.has(r))
  }
  if (gone.size && pruneTiming(timing, effectGoes)) return dropTiming(nodes, timing)

  const byPara = kidsOf(kidOf(timing, 'bldLst'), 'bldP').some((b) => Number(getAttr(b, 'spid')) === sid && getAttr(b, 'build') === 'p')
  if (byPara && copy) {
    const had = new Set(to)
    let max = 1
    each(timing, (n) => void (local(n.q) === 'cTn' && (max = Math.max(max, Number(getAttr(n, 'id')) || 0))))
    const fresh = (x: RNode) => {
      const copy = clone(x)
      each(copy, (n) => void (local(n.q) === 'cTn' && setAttr(n, 'id', String(++max))))
      return copy
    }
    for (const c of elements(rootList(timing))) {
      const steps = local(chosen(c).q) === 'seq' ? childList(chosen(c)) : undefined
      if (steps) copyFor(steps, sid, count, had, fresh)
    }
  }
}

/** by the id of each effect's time node, the paragraph of shape `sid` it is of */
export function effectParagraphs(timing: RNode | undefined, sid: number): Map<string, number> {
  const out = new Map<string, number>()
  if (timing) {
    each(timing, (n) => {
      const id = local(n.q) === 'cTn' && getAttr(n, 'presetID') !== undefined ? getAttr(n, 'id') : undefined
      const rg = id === undefined ? undefined : rangesOf(n, sid)?.[0]
      if (rg) out.set(id!, Number(getAttr(rg, 'st')))
    })
  }
  return out
}

/** takes the slide's `p:timing` away (with the `mc:AlternateContent` it is written in) */
function dropTiming(nodes: RChild[], timing: RNode) {
  const root = rootEl(nodes)!
  root.c = root.c.filter((c) => !(isNode(c) && chosen(c) === timing))
}

/** `par` (a click, or what starts together in it) holding `only` in place of all it holds */
function holding(par: RNode, only: RNode): RNode {
  const tn = kidOf(par, 'cTn')!
  const list = kidOf(tn, 'childTnLst')!
  const swap = (n: RNode, of: RNode, to: RNode) => ({ ...n, c: n.c.map((c) => (c === of ? to : c)) })
  return swap(par, tn, swap(tn, list, { ...list, c: [only] }))
}

/** a step like `click` with `effect` alone in a group like `group`, its time nodes numbered anew */
function stepOf(click: RNode, group: RNode, effect: RNode, fresh: (x: RNode) => RNode): { click: RNode; group: RNode } {
  const g = fresh(holding(group, el('held')))
  childList(g)!.c = [effect]
  const made = fresh(holding(click, el('held')))
  childList(made)!.c = [g]
  return { click: made, group: g }
}

/**
 * Gives each paragraph of shape `sid` that is new (none of `had`, of `count`) what the sequence steps `steps` give the
 * paragraph next to it.
 */
function copyFor(steps: RNode, sid: number, count: number, had: ReadonlySet<number>, fresh: (x: RNode) => RNode) {
  interface Found { click: RNode; group: RNode; effect: RNode }
  // the effects of one paragraph each, looked up once: a long list may get many new lines at a time
  const byPara = new Map<number, Found[]>()
  const found = (p: number, f: Found) => void (byPara.get(p)?.push(f) ?? byPara.set(p, [f]))
  for (const click of elements(steps)) {
    for (const group of elements(childList(click))) {
      for (const effect of elements(childList(group))) {
        const at = rangesOf(effect, sid)?.flatMap((r) => [Number(getAttr(r, 'st')), Number(getAttr(r, 'end'))])
        if (at && at.every((p) => p === at[0])) found(at[0], { click, group, effect })
      }
    }
  }
  for (let i = 0; i < count; i++) {
    if (had.has(i)) continue
    const before = i > 0 ? (byPara.get(i - 1) ?? []) : []
    const near = before.length ? before : (byPara.get(i + 1) ?? [])
    const after = before.length > 0
    // the click and the group made for this paragraph, by those they are copies of: what started with, or after, an
    // effect that is copied does so with its copy
    const clicks = new Map<RNode, RNode>()
    const groups = new Map<RNode, RNode>()
    const point = (x: RNode) => {
      each(x, (n) => {
        if (local(n.q) === 'pRg') (setAttr(n, 'st', String(i)), setAttr(n, 'end', String(i)))
      })
      return x
    }
    for (const f of near) {
      if (nodeType(f.effect) === 'clickEffect') {
        // a click of its own, with this effect alone
        const effect = point(fresh(f.effect))
        const made = stepOf(f.click, f.group, effect, fresh)
        // (the step of the slide's start is the first one's alone)
        if (after) onClick(made.click)
        steps.c.splice(steps.c.indexOf(f.click) + (after ? 1 : 0), 0, made.click)
        clicks.set(f.click, made.click)
        groups.set(f.group, made.group)
        found(i, { ...made, effect })
        continue
      }
      const effect = point(fresh(f.effect))
      const click = clicks.get(f.click)
      let group = groups.get(f.group)
      if (group) childList(group)!.c.push(effect)
      else if (click) {
        // (a group that follows the one of the click: one like it in the new click)
        group = fresh(holding(f.group, el('held')))
        childList(group)!.c = [effect]
        childList(click)!.c.push(group)
        groups.set(f.group, group)
      } else {
        // its click is not one of this paragraph's: beside the effect it is a copy of
        const list = childList(f.group)!
        list.c.splice(list.c.indexOf(f.effect) + (after ? 1 : 0), 0, effect)
      }
      found(i, { click: click ?? f.click, group: group ?? f.group, effect })
    }
  }
}
