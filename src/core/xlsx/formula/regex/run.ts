/**
 * Runs a regular expression as PCRE2 does: every way to match is tried in the order the expression gives, the last
 * choice first when it goes no further. Each step is counted, so an expression that would take hours is given up after a
 * moment; nothing can interrupt a RegExp of the engine once it runs.
 */
import { ANY, folded, NOT_LF, single, type CharSet } from './chars'
import type { How, Node, Place, Tree } from './read'

/** the steps a search may still take; shared by the searches of one call */
export interface Meter {
  left: number
}
export class TooCostly extends Error {}

/** what an instruction does */
const enum Do {
  match,
  fail,
  text,
  set,
  /** one character again and again; `give`: one fewer, `more`: one more, when what follows fails */
  loop,
  give,
  more,
  /** goes on, and to `other` when that fails */
  fork,
  /** the start of something repeated, and the end of one round of it */
  enter,
  round,
  open,
  close,
  /** the start and the end of what is decided once: an atomic group, a look around */
  hold,
  release,
  back,
  place,
  word,
  ref,
  call,
  leave,
  whether,
  within,
  keep,
  cut,
  /** on the stack only: a group had another place before, a verb was gone back over */
  undo,
  gaveUp,
  /** … and all that was left to try from a state on has failed */
  failed,
}

interface Step {
  do: Do
  next: Step
  other: Step
  set: CharSet
  text: string
  n: number
  min: number
  max: number
  how: How
  place: Place
  groups: number[]
  flag: boolean
  /**
   * Its number among the states that are remembered to fail (see `Failed`); -1: it is not. Of `give` and `more`: what
   * follows a character repeated without end has failed from here on, and from everywhere further on in that row.
   */
  state: number
  /** of a repetition: how many of its rounds make a difference, and how many states of its own that makes */
  rounds: number
  span: number
}

/** what is going on around a place: the round of a repetition, a group that is open, a call to come back from */
class Around {
  constructor(
    readonly out: Around | null,
    readonly at: number,
    readonly n: number,
    readonly step: Step,
    readonly held: Int32Array | null,
  ) {}
}

const NONE = {} as Step

/**
 * What is known to fail in a search that has become long. Where nothing asks what a group holds, all that can follow
 * depends on the step, the place in the text and the rounds made of the repetitions around: what has failed once from
 * there fails every time, however it was come to. With this an expression such as `(\w+\s?)+$`, which has as many ways
 * to fail as there are ways to cut a word up, takes no more steps than it has steps times the characters of the text.
 */
class Failed {
  private readonly bits: Uint32Array | undefined
  private readonly few: Set<number> | undefined
  /** by the state behind a character repeated without end: the row of them that was gone through last */
  readonly rows = new Map<number, Row>()

  constructor(states: number, private readonly size: number) {
    const all = states * (size + 1)
    if (all <= 1 << 27) this.bits = new Uint32Array((all >> 5) + 1)
    else this.few = new Set()
  }

  /** what it cost to begin, in steps */
  get cost(): number {
    return (this.bits?.length ?? 0) >> 3
  }

  key(state: number, p: number): number {
    return state * (this.size + 1) + p
  }

  has(key: number): boolean {
    return this.bits ? (this.bits[key >> 5] & (1 << (key & 31))) !== 0 : this.few!.has(key)
  }

  add(key: number): void {
    if (this.bits) this.bits[key >> 5] |= 1 << (key & 31)
    else if (this.few!.size < 1_000_000) this.few!.add(key)
  }
}

/** when a search begins to remember what failed: most are over long before. (0 in a test: from the start.) */
export const remembering = { after: 1 }

/** a row of characters of the set, up to `to`; from everywhere in it from `lo` on all has failed */
interface Row {
  from: number
  to: number
  lo: number
}

/**
 * The number of the state of a step: with the rounds made around it, as far as they make a difference, and whether one
 * of them has begun at `p` (ending there, it is an empty one).
 */
function stateOf(s: Step, around: Around | null, p: number): number {
  let n = 0
  for (let a = around; a && a.step.do !== Do.hold; a = a.out) {
    const { span, rounds } = a.step
    if (span) n = n * span + 2 * Math.min(a.n, rounds) + (a.at === p ? 1 : 0)
  }
  return s.state + n
}

export interface Found {
  start: number
  end: number
  /** where group n begins (2n) and ends (2n + 1); -1: it holds nothing */
  groups: Int32Array
}

/** what a match can begin with, and whether it can be nothing at all */
interface Begin {
  low: Uint8Array
  high: boolean
  empty: boolean
}

// the choices left while an expression runs: what to go on with, where, inside of what, and one number more
const steps: Step[] = []
const places: number[] = []
const arounds: (Around | null)[] = []
const more: number[] = []

export class Program {
  private readonly root: Step
  /** the expressions of the groups that are called */
  private readonly called = new Map<number, Step>()
  /** what a match begins with, when that is known */
  private readonly begins: Uint8Array | undefined
  private readonly beyond: boolean
  private readonly prefix: string
  /** a match begins where the text begins, or a line */
  private readonly anchor: 'start' | 'line' | undefined
  private readonly end: Step
  private readonly undo: Step
  private readonly failure: Step
  private readonly groups: Int32Array
  /** the states that can be remembered to fail: how many there are, and how many each step has where `compile` is */
  private states = 0
  private nest = 1
  private unknown: boolean
  private failed: Failed | undefined

  constructor(readonly tree: Tree) {
    this.unknown = !plainGroups(tree)
    this.end = this.step(Do.match, NONE)
    this.failure = this.step(Do.failed, NONE)
    this.undo = this.step(Do.undo, NONE)
    this.root = this.compile(tree.root, this.end)
    this.groups = new Int32Array(2 * tree.groups + 2)
    const b = begin(tree.root)
    this.begins = b.empty ? undefined : b.low
    this.beyond = b.high
    const first = tree.root.k === 'seq' ? tree.root.items[0] : tree.root
    this.prefix = this.root.do === Do.text && first?.k === 'text' ? this.root.text : ''
    this.anchor = anchor(tree.root, !!tree.bodies.length && !this.unknown)
  }

  private step(what: Do, next: Step, more: Partial<Step> = {}): Step {
    return { do: what, next, other: NONE, set: ANY, text: '', n: 0, min: 0, max: 0, how: 'greedy', place: 'start', groups: [], flag: false, state: -1, rounds: 0, span: 0, ...more }
  }

  /** `s`, remembered where it failed */
  private kept(s: Step): Step {
    if (this.unknown) return s
    s.state = this.states
    this.states += this.nest
    return s
  }

  /** compiles what is decided on its own, whatever is around it */
  private apart(compile: () => Step, unknown = false): Step {
    const was = [this.nest, this.unknown] as const
    this.nest = 1
    this.unknown ||= unknown
    const s = compile()
    ;[this.nest, this.unknown] = was
    return s
  }

  /** the steps of `node`, which go on with `next` */
  private compile(node: Node, next: Step): Step {
    switch (node.k) {
      case 'set':
        return this.step(Do.set, next, { set: node.set })
      case 'text':
        // (letters one after another are one text)
        if (next.do === Do.text) return this.step(Do.text, next.next, { text: node.s + next.text })
        return this.step(Do.text, next, { text: node.s })
      case 'seq':
        return node.items.reduceRight((to, x) => this.compile(x, to), next)
      case 'alt':
        return this.kept(node.items.map((x) => this.compile(x, next)).reduceRight((other, x) => this.step(Do.fork, x, { other })))
      case 'group':
        return this.step(Do.open, this.compile(node.body, this.step(Do.close, next, { n: node.n })), { n: node.n })
      case 'atomic': {
        let { body } = node
        while (body.k === 'seq' && body.items.length === 1) body = body.items[0]
        if (body.k === 'rep' && body.how === 'greedy' && body.max > 1 && body.body.k === 'set') return this.repeat({ ...body, how: 'once' }, next)
        return this.step(Do.hold, this.apart(() => this.compile(node.body, this.step(Do.release, next))))
      }
      case 'look':
        return this.look(node, node.not ? NONE : next, node.not ? next : undefined)
      case 'rep':
        return this.repeat(node, next)
      case 'at':
        return this.step(Do.place, next, { place: node.place })
      case 'word':
        return this.step(Do.word, next, { set: node.set, flag: node.not })
      case 'ref':
        return this.step(Do.ref, next, { groups: node.groups, flag: node.anyCase })
      case 'call':
        return this.step(Do.call, next, { n: node.n })
      case 'keep':
        return this.step(Do.keep, next)
      case 'fail':
        return this.step(Do.fail, NONE)
      case 'cut':
        return this.step(Do.cut, next, { other: this.step(Do.gaveUp, NONE, { n: node.then === 'none' ? 0 : node.then === 'next' ? 1 : 2 }) })
      case 'if': {
        const { test } = node
        if (test === 'never') return next
        const yes = this.compile(node.yes, next)
        const no = this.compile(node.no, next)
        if ('look' in test) return test.look.not ? this.look(test.look, no, yes) : this.look(test.look, yes, no)
        if ('groups' in test) return this.step(Do.whether, yes, { other: no, groups: test.groups })
        return this.step(Do.within, yes, { other: no, n: test.in ?? -1 })
      }
    }
  }

  /** a look around: goes on with `hit` when what it looks for is there, else with `miss` (undefined: it has failed) */
  private look(node: Node & { k: 'look' }, hit: Step, miss: Step | undefined): Step {
    const release = this.step(Do.release, hit, { flag: true, n: node.back ? 1 : 0 })
    // (a look back ends where it was asked: that is not in the state)
    const body = this.apart(() => node.back
      ? (node.body.k === 'alt' ? node.body.items : [node.body])
          .map((x, i) => this.step(Do.back, this.compile(x, release), { min: node.lengths![i][0], max: node.lengths![i][1] }))
          .reduceRight((other, x) => this.step(Do.fork, x, { other }))
      : this.compile(node.body, release), node.back)
    return this.step(Do.hold, body, { other: miss ?? NONE })
  }

  private repeat(node: Node & { k: 'rep' }, next: Step): Step {
    const { min, max, how, body } = node
    if (max === 0) return next
    if (min === 1 && max === 1) return how === 'once' ? this.compile({ k: 'atomic', body }, next) : this.compile(body, next)
    const set = body.k === 'set' ? body.set : body.k === 'text' ? single(body.s.codePointAt(0)!) : undefined
    if (set) {
      const once = how === 'once' || (how === 'greedy' && ends(next, set))
      const loop = this.step(Do.loop, next, { set, min, max, how: once ? 'once' : how })
      loop.other = this.step(how === 'lazy' ? Do.more : Do.give, next, { set, max, how: loop.how })
      this.kept(max === Infinity ? loop.other : loop)
      return loop
    }
    if (how === 'once') return this.step(Do.hold, this.apart(() => this.repeat({ ...node, how: 'greedy' }, this.step(Do.release, next))))
    if (min === 0 && max === 1) {
      const once = this.compile(body, next)
      return this.kept(how === 'lazy' ? this.step(Do.fork, next, { other: once }) : this.step(Do.fork, once, { other: next }))
    }
    // (a round goes back to the step that decides whether there is another one)
    const rounds = max === Infinity ? min : max
    const span = 2 * (rounds + 1)
    const { nest } = this
    this.nest *= span
    const round = this.kept(this.step(Do.round, next, { min, max, how, rounds, span }))
    round.other = this.compile(body, round)
    this.nest = nest
    return this.step(Do.enter, round, { rounds, span })
  }

  private sub(n: number): Step {
    let s = this.called.get(n)
    if (!s) this.called.set(n, (s = this.compile(n ? this.tree.bodies[n][0] : this.tree.root, this.step(Do.leave, NONE))))
    return s
  }

  /**
   * The first match at `from` or after it. `whole`: it is all of the text; `again`: not the empty one at `from`, which
   * was found before
   */
  find(text: string, from: number, meter: Meter, { whole = false, again = false } = {}): Found | undefined {
    const { begins, beyond, prefix, anchor } = this
    const size = text.length
    this.failed = undefined
    const long = this.states && Number.isSafeInteger(this.states * (size + 1)) ? meter.left - remembering.after * (500 + 2 * size) : -Infinity
    for (let at = from; at <= size; ) {
      if (!whole) {
        const was = at
        if (anchor) {
          // (from where the search begins, and then from the start of each line, if that)
          if (at > from) {
            if (anchor === 'start') return undefined
            if (text.charCodeAt(at - 1) !== 10) at = text.indexOf('\n', at) + 1
            if (!at) return undefined
          }
        } else if (prefix) {
          at = text.indexOf(prefix, at)
          if (at < 0) return undefined
        } else if (begins) {
          while (at < size) {
            const c = text.charCodeAt(at)
            if (c < 256 ? begins[c] : beyond) break
            at++
          }
          if (at >= size) return undefined
        }
        meter.left -= (at - was) >> 4
      }
      const got = this.run(text, at, from, meter, whole, again, long)
      if (typeof got !== 'number') return got
      if (got < 0 || whole) return undefined
      at = got
    }
    return undefined
  }

  /** all matches, one after another */
  all(text: string, meter: Meter): Found[] {
    const out: Found[] = []
    let m = this.find(text, 0, meter)
    while (m) {
      out.push(m)
      const empty = m.start === m.end
      // (after one that is empty, the next is another one: longer, or further on)
      m = empty && m.end === text.length ? undefined : this.find(text, m.end, meter, { again: empty })
    }
    return out
  }

  /** the match that begins at `begin`, or where the next attempt begins (-1: nowhere) */
  private run(text: string, begin: number, from: number, meter: Meter, whole: boolean, again: boolean, long: number): Found | number {
    const size = text.length
    const { groups } = this
    groups.fill(-1)
    meter.left -= groups.length >> 6
    groups[0] = begin
    steps.length = places.length = arounds.length = more.length = 0
    const push = (s: Step, at: number, a: Around | null, n: number) => {
      steps.push(s)
      places.push(at)
      arounds.push(a)
      more.push(n)
    }
    const put = (slot: number, value: number) => {
      push(this.undo, slot, null, groups[slot])
      groups[slot] = value
    }
    let { left } = meter
    let { failed } = this
    let s = this.root
    let p = begin
    let around: Around | null = null
    try {
      for (;;) {
        if (--left < 0) throw new TooCostly()
        let ok = true
        if (left < long && !failed) {
          this.failed = failed = new Failed(this.states, size)
          left -= failed.cost
        }
        if (failed && s.state >= 0) {
          const key = failed.key(stateOf(s, around, p), p)
          if (failed.has(key)) ok = false
          else push(this.failure, p, null, key)
        }
        if (ok) switch (s.do) {
          case Do.match:
            if ((whole && p !== size) || (again && p === from && groups[0] === from)) {
              ok = false
              break
            }
            groups[1] = p
            // (each match keeps its groups)
            left -= groups.length
            return { start: groups[0], end: p, groups: groups.slice() }
          case Do.fail:
            ok = false
            break
          case Do.text:
            if (text.startsWith(s.text, p)) {
              p += s.text.length
              s = s.next
            } else ok = false
            break
          case Do.set: {
            const w = p < size ? taken(s.set, text, p) : 0
            if (w) {
              p += w
              s = s.next
            } else ok = false
            break
          }
          case Do.loop: {
            const { set, min, max, how, other } = s
            const at = p
            let n = 0
            for (; n < min && p < size; n++) {
              const w = taken(set, text, p)
              if (!w) break
              p += w
            }
            if (n < min) {
              left -= n >> 3
              ok = false
              break
            }
            const least = p
            const known = failed && other.state >= 0 ? failed : undefined
            const key = known ? known.key(stateOf(other, around, p), p) : 0
            if (known?.has(key)) {
              ok = false
              break
            }
            if (how === 'lazy') {
              if (known) push(this.failure, p, null, key)
              if (max > min) push(other, p, around, n)
            } else {
              const state = known ? stateOf(other, around, -2) : -1
              const row = known?.rows.get(state)
              for (; n < max && p < size; n++) {
                if (row && p >= row.from && p <= row.to) {
                  p = row.to
                  break
                }
                const c = text.charCodeAt(p)
                const w = c < 256 ? set.low[c] : taken(set, text, p)
                if (!w) break
                p += w
              }
              if (row && p === row.to) {
                left -= Math.max(0, row.from - at) >> 3
                row.from = Math.min(row.from, at)
                if (row.lo <= p) {
                  if (how === 'once') {
                    ok = false
                    break
                  }
                  p = Math.max(least, row.lo - behind(text, row.lo))
                }
              } else {
                left -= (p - at) >> 3
                known?.rows.set(state, { from: at, to: p, lo: Infinity })
              }
              if (known || (how === 'greedy' && p > least)) push(other, p, around, how === 'once' ? p : least)
            }
            s = s.next
            break
          }
          case Do.fork:
            push(s.other, p, around, 0)
            s = s.next
            break
          case Do.enter:
            around = new Around(around, -1, 0, s, null)
            s = s.next
            break
          case Do.round: {
            // (`around`: the rounds made, and where the last of them began)
            const { n, at } = around!
            const out: Around | null = around!.out
            const enough = n >= s.min
            if (n >= s.max || (enough && p === at && s.max === Infinity)) {
              around = out
              s = s.next
            } else if (!enough) {
              around = new Around(out, p, n + 1, s, null)
              s = s.other
            } else if (s.how === 'lazy') {
              push(s.other, p, new Around(out, p, n + 1, s, null), 0)
              around = out
              s = s.next
            } else {
              push(s.next, p, out, 0)
              around = new Around(out, p, n + 1, s, null)
              s = s.other
            }
            break
          }
          case Do.open:
            around = new Around(around, p, s.n, s, null)
            s = s.next
            break
          case Do.close:
            put(2 * s.n, around!.at)
            put(2 * s.n + 1, p)
            around = around!.out
            s = s.next
            break
          case Do.hold:
            around = new Around(around, p, steps.length, s, null)
            if (s.other !== NONE) push(s.other, p, around.out, 0)
            s = s.next
            break
          case Do.release: {
            const { at, n } = around!
            const out: Around | null = around!.out
            if (s.n && p !== at) {
              ok = false
              break
            }
            // (what was chosen inside stays so; what the groups held before is still to be put back, should this fail)
            const missing = s.next === NONE
            let to = n
            for (let i = n; i < steps.length; i++) {
              if (steps[i] !== this.undo) continue
              steps[to] = steps[i]
              places[to] = places[i]
              arounds[to] = null
              more[to++] = more[i]
            }
            left -= (steps.length - n) >> 2
            steps.length = places.length = arounds.length = more.length = to
            if (missing) {
              ok = false
              break
            }
            around = out
            if (s.flag) p = at
            s = s.next
            break
          }
          case Do.back: {
            // (the farthest first)
            let at = p
            let n = 0
            for (; n < s.min && at > 0; n++) at -= behind(text, at)
            if (n < s.min) {
              ok = false
              break
            }
            for (; n < s.max && at > 0; n++) {
              push(s.next, at, around, 0)
              at -= behind(text, at)
            }
            left -= n
            p = at
            s = s.next
            break
          }
          case Do.place:
            if (stands(s.place, text, p, from)) s = s.next
            else ok = false
            break
          case Do.word: {
            const before = p > 0 && s.set.has(codeBefore(text, p))
            const after = p < size && s.set.has(text.codePointAt(p)!)
            if ((before !== after) !== s.flag) s = s.next
            else ok = false
            break
          }
          case Do.ref: {
            left -= s.groups.length >> 3
            const g = s.groups.find((x) => groups[2 * x + 1] >= 0)
            const n = g === undefined ? -1 : same(text, groups[2 * g], groups[2 * g + 1], p, s.flag)
            if (g !== undefined) left -= s.flag ? (n < 0 ? ~n : n) >> 1 : Math.min(groups[2 * g + 1] - groups[2 * g], size - p) >> 6
            if (n >= 0) {
              p += n
              s = s.next
            } else ok = false
            break
          }
          case Do.call: {
            for (let a = around; a; a = a.out) {
              left--
              // (it would go round for ever)
              if (a.held && a.n === s.n && a.at === p) throw new TooCostly()
            }
            left -= groups.length >> 1
            around = new Around(around, p, s.n, s, groups.slice())
            s = this.sub(s.n)
            break
          }
          case Do.leave: {
            // (the groups hold what they held before the call)
            const { held, step } = around!
            const out: Around | null = around!.out
            for (let i = 1; i < groups.length; i++) if (groups[i] !== held![i]) put(i, held![i])
            around = out
            s = step.next
            break
          }
          case Do.whether:
            left -= s.groups.length >> 3
            s = s.groups.some((x) => groups[2 * x + 1] >= 0) ? s.next : s.other
            break
          case Do.within: {
            let a = around
            while (a && !a.held) a = a.out
            s = a && (s.n < 0 || a.n === s.n) ? s.next : s.other
            break
          }
          case Do.keep:
            put(0, p)
            s = s.next
            break
          case Do.cut:
            push(s.other, p, null, 0)
            s = s.next
            break
        }
        while (!ok) {
          if (!steps.length) return begin + (begin < size ? wide(text, begin) : 1)
          left--
          const x = steps.pop()!
          const at = places.pop()!
          const a = arounds.pop()!
          const n = more.pop()!
          if (x.do === Do.undo) {
            groups[at] = n
            continue
          }
          if (x.do === Do.gaveUp) return x.n === 0 ? -1 : x.n === 2 && at > begin ? at : begin + (begin < size ? wide(text, begin) : 1)
          p = at
          around = a
          if (x.do === Do.failed) {
            failed!.add(n)
            continue
          }
          if (x.do === Do.give) {
            if (failed && x.state >= 0) {
              const here = stateOf(x, around, p)
              const state = stateOf(x, around, -2)
              failed.add(failed.key(here, p))
              const row = here === state ? failed.rows.get(state) : undefined
              if (row && p >= row.from && p < row.lo) row.lo = p
            }
            if (p <= n) continue
            // (a character of two units is given back whole: `n` is where the least number of them ends)
            p -= p - n > 1 ? behind(text, p) : 1
            if (p > n || (failed && x.state >= 0)) push(x, p, around, n)
            s = x.next
          } else if (x.do === Do.more) {
            const w = p < size ? taken(x.set, text, p) : 0
            if (!w) continue
            p += w
            if (failed && x.state >= 0) {
              const key = failed.key(stateOf(x, around, p), p)
              if (failed.has(key)) continue
              push(this.failure, p, null, key)
            }
            if (n + 1 < x.max) push(x, p, around, n + 1)
            s = x.next
          } else s = x
          ok = true
        }
      }
    } finally {
      meter.left = left
      steps.length = places.length = arounds.length = more.length = 0
    }
  }
}

const isHigh = (c: number) => c >= 0xd800 && c <= 0xdbff
const isLow = (c: number) => c >= 0xdc00 && c <= 0xdfff
/** how many units the character at `p` has, and the one before `p` */
const wide = (text: string, p: number) => (isHigh(text.charCodeAt(p)) && isLow(text.charCodeAt(p + 1)) ? 2 : 1)
const behind = (text: string, p: number) => (p > 1 && isLow(text.charCodeAt(p - 1)) && isHigh(text.charCodeAt(p - 2)) ? 2 : 1)
const codeBefore = (text: string, p: number) => text.codePointAt(p - behind(text, p))!

/** how many units the character at `p` has when it is in the set, else 0 */
function taken(set: CharSet, text: string, p: number): number {
  const c = text.charCodeAt(p)
  if (c < 256) return set.low[c]
  const w = wide(text, p)
  return set.has(w === 2 ? text.codePointAt(p)! : c) ? w : 0
}

function stands(place: Place, text: string, p: number, from: number): boolean {
  switch (place) {
    case 'start':
      return p === 0
    case 'from':
      return p === from
    case 'veryEnd':
      return p === text.length
    case 'end':
      return p === text.length || (p === text.length - 1 && text.charCodeAt(p) === 10)
    // (no line begins after the break the text ends with)
    case 'line':
      return p === 0 || (p < text.length && text.charCodeAt(p - 1) === 10)
    case 'lineEnd':
      return p === text.length || text.charCodeAt(p) === 10
  }
}

/** how many units at `p` are the text from `a` to `b` again; below 0: they are not (`~n`: after how many of them, in any case) */
function same(text: string, a: number, b: number, p: number, anyCase: boolean): number {
  if (!anyCase) return text.startsWith(text.slice(a, b), p) ? b - a : -1
  let q = p
  while (a < b) {
    if (q >= text.length) return ~(q - p)
    const x = text.codePointAt(a)!
    const y = text.codePointAt(q)!
    if (x !== y && folded(x) !== folded(y)) return ~(q - p)
    a += x > 0xffff ? 2 : 1
    q += y > 0xffff ? 2 : 1
  }
  return q - p
}

/** whether what comes next never begins with a character of the set: of a row of them none is given back then */
function ends(next: Step, set: CharSet): boolean {
  while (next.do === Do.close) next = next.next
  switch (next.do) {
    case Do.text:
      return !set.has(next.text.codePointAt(0)!)
    case Do.set:
      return (set.narrow || next.set.narrow) && set.low.every((x, i) => !x || !next.set.low[i])
    case Do.place:
      return next.place === 'veryEnd' || ((next.place === 'end' || next.place === 'lineEnd') && !set.low[10])
    default:
      return false
  }
}

function begin(node: Node): Begin {
  const low = new Uint8Array(256)
  const any = { low: low.fill(1), high: true, empty: true }
  const join = (list: Begin[]): Begin => {
    const all = new Uint8Array(256)
    for (const b of list) for (let i = 0; i < 256; i++) all[i] |= b.low[i]
    return { low: all, high: list.some((b) => b.high), empty: list.some((b) => b.empty) }
  }
  const nothing: Begin = { low: new Uint8Array(256), high: false, empty: true }
  switch (node.k) {
    case 'set':
      return { low: node.set.low, high: !node.set.narrow, empty: false }
    case 'text': {
      const c = node.s.charCodeAt(0)
      const one = new Uint8Array(256)
      if (c < 256) one[c] = 1
      return { low: one, high: c > 255, empty: false }
    }
    case 'seq': {
      const list: Begin[] = []
      for (const x of node.items) {
        const b = begin(x)
        list.push(b)
        if (!b.empty) return { ...join(list), empty: false }
      }
      return list.length ? join(list) : nothing
    }
    case 'alt':
      return join(node.items.map(begin))
    case 'group':
    case 'atomic':
      return begin(node.body)
    case 'rep':
      if (!node.max) return nothing
      return node.min ? begin(node.body) : { ...begin(node.body), empty: true }
    case 'look':
    case 'at':
    case 'word':
    case 'keep':
      return nothing
    default:
      return any
  }
}

/** whether nothing of the expression asks what a group holds, or gives up on its own: a search may then skip places */
function plainGroups(tree: Tree): boolean {
  const plain = (n: Node): boolean => {
    switch (n.k) {
      case 'ref':
      case 'call':
      case 'if':
      case 'cut':
      case 'keep':
        return false
      case 'seq':
      case 'alt':
        return n.items.every(plain)
      case 'group':
      case 'atomic':
      case 'rep':
      case 'look':
        return plain(n.body)
      default:
        return true
    }
  }
  return plain(tree.root)
}

/** where alone a match can begin: `.*x` finds nothing further on in a line in which it finds nothing from its start */
function anchor(node: Node, plain: boolean): 'start' | 'line' | undefined {
  switch (node.k) {
    case 'at':
      return node.place === 'start' ? 'start' : node.place === 'line' ? 'line' : undefined
    case 'seq':
      return node.items.length ? anchor(node.items[0], plain) : undefined
    case 'alt': {
      const all = new Set(node.items.map((x) => anchor(x, plain)))
      return all.has(undefined) ? undefined : all.has('line') ? 'line' : 'start'
    }
    case 'group':
      return anchor(node.body, plain)
    case 'rep':
      if (!plain || node.min || node.max !== Infinity || node.how === 'once' || node.body.k !== 'set') return undefined
      return node.body.set === ANY ? 'start' : node.body.set === NOT_LF ? 'line' : undefined
    default:
      return undefined
  }
}
