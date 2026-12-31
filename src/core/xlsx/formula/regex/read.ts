/** Reads a regular expression written for PCRE2 into a tree. */
import { ANY, classOf, kind, letter, NOT_LF, posix, property, type CharSet, type ClassItems } from './chars'

/** no expression of that language, or one with something in it that is not read here */
export class BadPattern extends Error {}

export type Place =
  /** where a line begins, the text begins */
  | 'line'
  | 'start'
  /** where the line ends, the text (or the break it ends with begins), the text and nothing else */
  | 'lineEnd'
  | 'end'
  | 'veryEnd'
  /** where the search began */
  | 'from'

export type Node =
  | { k: 'set'; set: CharSet }
  | { k: 'text'; s: string }
  | { k: 'seq'; items: Node[] }
  | { k: 'alt'; items: Node[] }
  | { k: 'group'; n: number; body: Node }
  | { k: 'rep'; min: number; max: number; how: How; body: Node }
  | { k: 'atomic'; body: Node }
  | Look
  | { k: 'at'; place: Place }
  | { k: 'word'; set: CharSet; not: boolean }
  /** what a group holds, the first of `groups` that holds anything */
  | { k: 'ref'; groups: number[]; anyCase: boolean }
  /** a group's expression again (0: the whole one) */
  | { k: 'call'; n: number }
  | { k: 'if'; test: Test; yes: Node; no: Node }
  /** `\K`: the match begins here */
  | { k: 'keep' }
  | { k: 'fail' }
  /** given back, it ends the attempt: there is no match at all, none that begins here, or none before here */
  | { k: 'cut'; then: 'none' | 'next' | 'here' }

export type How = 'greedy' | 'lazy' | 'once'
/** `lengths`: of each alternative of a look back, in characters */
export type Look = { k: 'look'; back: boolean; not: boolean; body: Node; lengths?: [min: number, max: number][] }
export type Test = { groups: number[] } | { in: number | undefined } | { look: Look } | 'never'

export interface Tree {
  root: Node
  /** how many groups it has */
  groups: number
  names: Map<string, number[]>
  /** the groups by number (one number can be that of several) */
  bodies: Node[][]
}

export interface ReadOptions {
  /** small and capital letters are the same */
  anyCase?: boolean
  /**
   * As RE2 of Google Sheets reads it, where that is another expression: `\w`, `\d`, `\s`, `\b` and `[:alpha:]` know the
   * characters of ASCII only, the hyphen of `[\w-.]` is one, and `$` stands at the end only, not before a last line feed
   */
  google?: boolean
}

interface Options {
  i: boolean
  m: boolean
  s: boolean
  x: boolean
  xx: boolean
  n: boolean
  U: boolean
  J: boolean
  /** those that know ASCII only: `\d`, `\s`, `\w`, the named classes, the named digits */
  D: boolean
  S: boolean
  W: boolean
  P: boolean
  T: boolean
}

const EMPTY: Node = { k: 'seq', items: [] }
const NAME = /[\p{L}_][\p{L}\p{Nd}_]*/uy
/** `[:alpha:]`, `[:^digit:]` */
const NAMED_CLASS = /\[([:.=])(\^?)([^\]\\]{0,100}?)\1\]/y
/** `*`, `{2,3}` */
const COUNT = /[*+?]|\{[ \t]*(?:(\d+)[ \t]*(?:(,)[ \t]*(\d*)[ \t]*)?|,[ \t]*(\d+)[ \t]*)\}/y
const MAX_COUNT = 65535
/** how deep groups may stand in one another, as PCRE2 has it */
const MAX_DEPTH = 250
const NAMED: Record<string, string> = {
  atomic: '?>',
  pla: '?=',
  positive_lookahead: '?=',
  nla: '?!',
  negative_lookahead: '?!',
  plb: '?<=',
  positive_lookbehind: '?<=',
  nlb: '?<!',
  negative_lookbehind: '?<!',
}
const CONTROL: Record<string, number> = { a: 7, e: 27, f: 12, n: 10, r: 13, t: 9 }

class Reader {
  private i = 0
  private o: Options
  private readonly google: boolean
  private quoting = false
  private depth = 0
  /** how many looks around, looks back, atomic groups or looks it is in */
  private looks = 0
  private closed = 0
  private cuts = false
  private calls = false
  private resets = false
  private groups = 0
  /** how long what each group matches is, once a look back has asked */
  private readonly lengths = new Map<number, [min: number, max: number]>()
  private readonly names = new Map<string, number[]>()
  private readonly bodies: Node[][] = []
  /** what is known when all of it was read: groups named before they are there, how long a look back is */
  private readonly later: (() => void)[] = []

  constructor(
    private readonly src: string,
    { anyCase = false, google = false }: ReadOptions,
  ) {
    this.google = google
    const ascii = google
    this.o = { i: anyCase, m: false, s: false, x: false, xx: false, n: false, U: false, J: false, D: ascii, S: ascii, W: ascii, P: ascii, T: ascii }
  }

  read(): Tree {
    // (what is so anyway)
    this.i = /^(?:\(\*(?:UTF|UCP|LF|BSR_UNICODE)\))*/.exec(this.src)![0].length
    const root = this.alternatives()
    if (this.i < this.src.length) throw new BadPattern('a bracket too many')
    this.bodies[0] = [root]
    for (const f of this.later) f()
    if (this.cuts && this.calls) throw new BadPattern('a verb in a group that is called')
    return { root, groups: this.groups, names: this.names, bodies: this.bodies }
  }

  private take(s: string): boolean {
    if (!this.src.startsWith(s, this.i)) return false
    this.i += s.length
    return true
  }

  private match(re: RegExp): RegExpExecArray | null {
    re.lastIndex = this.i
    const m = re.exec(this.src)
    if (m) this.i += m[0].length
    return m
  }

  private need(s: string): void {
    if (!this.take(s)) throw new BadPattern(`no ${s}`)
  }

  private name(): string {
    const m = this.match(NAME)
    if (!m || m[0].length > 128) throw new BadPattern('no name')
    return m[0]
  }

  private char(): number {
    const cp = this.src.codePointAt(this.i)
    if (cp === undefined) throw new BadPattern('ends too soon')
    this.i += cp > 0xffff ? 2 : 1
    return cp
  }

  /** the alternatives up to the bracket that closes them; `reset`: each counts its groups from the same number */
  private alternatives(reset = false): Node {
    const items = this.parts(reset)
    return items.length === 1 ? items[0] : { k: 'alt', items }
  }

  private parts(reset = false): Node[] {
    const from = this.groups
    let most = from
    const items = [this.sequence()]
    while (this.take('|')) {
      if (reset) {
        most = Math.max(most, this.groups)
        this.groups = from
      }
      items.push(this.sequence())
    }
    if (reset) this.groups = Math.max(most, this.groups)
    return items
  }

  /** goes past what says nothing: comments, white space where it is left out, the signs around quoted text */
  private blank(): void {
    for (;;) {
      if (this.quoting) {
        if (!this.take('\\E')) return
        this.quoting = false
      } else if (this.take('\\Q')) this.quoting = true
      else if (this.take('\\E')) continue
      else if (this.take('(?#')) {
        const end = this.src.indexOf(')', this.i)
        if (end < 0) throw new BadPattern('a comment without an end')
        this.i = end + 1
      } else if (!this.o.x || !this.match(/[\t-\r \u0085\u200e\u200f\u2028\u2029]+|#[^\n]*\n?/y)) return
    }
  }

  private sequence(): Node {
    const items: Node[] = []
    for (;;) {
      this.blank()
      const c = this.src[this.i]
      if (c === undefined || (!this.quoting && (c === '|' || c === ')'))) break
      const node = this.item()
      if (node) items.push(this.counted(node))
    }
    return items.length === 1 ? items[0] : { k: 'seq', items }
  }

  /** `node` with the count behind it (`*`, `+?`, `{2,3}`), which is one at most: `a**` is none */
  private counted(node: Node): Node {
    const m = this.count()
    if (!m) return node
    if (node.k === 'at' || node.k === 'word' || node.k === 'keep' || node.k === 'cut' || node.k === 'fail') throw new BadPattern('nothing to repeat')
    let min = m[0] === '+' ? 1 : m[1] ? +m[1] : 0
    let max = m[0] === '?' ? 1 : m[0] === '*' || m[0] === '+' ? Infinity : m[4] ? +m[4] : !m[2] ? min : m[3] ? +m[3] : Infinity
    if (min > MAX_COUNT || (max > MAX_COUNT && max !== Infinity) || min > max) throw new BadPattern('a count that is none')
    // (what says nothing may stand in between: `a* +` of a pattern whose blanks are left out)
    this.blank()
    const how: How = this.quoting ? (this.o.U ? 'lazy' : 'greedy') : this.take('+') ? 'once' : this.take('?') !== this.o.U ? 'lazy' : 'greedy'
    if (this.count()) throw new BadPattern('nothing to repeat')
    // (a look is made once, or not at all)
    if (node.k === 'look') [min, max] = [Math.min(min, 1), Math.min(max, 1)]
    return { k: 'rep', min, max, how, body: node }
  }

  private count(): RegExpExecArray | null {
    this.blank()
    return this.quoting ? null : this.match(COUNT)
  }

  /** the next item; undefined: options were set */
  private item(): Node | undefined {
    if (this.quoting) return this.literal(this.char())
    const c = this.src[this.i]
    switch (c) {
      case '(':
        return this.bracket()
      case '[':
        return this.charClass()
      case '\\':
        return this.escape()
      case '.':
        this.i++
        return { k: 'set', set: this.o.s ? ANY : NOT_LF }
      case '^':
        this.i++
        return { k: 'at', place: this.o.m ? 'line' : 'start' }
      case '$':
        this.i++
        return { k: 'at', place: this.o.m ? 'lineEnd' : this.google ? 'veryEnd' : 'end' }
      case '*':
      case '+':
      case '?':
        throw new BadPattern('nothing to repeat')
      default:
        // (a count of nothing)
        if (c === '{' && this.count()) throw new BadPattern('nothing to repeat')
        return this.literal(this.char())
    }
  }

  private literal(cp: number): Node {
    const set = letter(cp, this.o.i)
    const s = String.fromCodePoint(cp)
    return this.o.i && set !== letter(cp, false) ? { k: 'set', set } : { k: 'text', s }
  }

  /** a group by the number written here: `2`, `+1`, `-1` (counted from here) */
  private number(sign: string, digits: string): number {
    const n = +digits
    const at = sign === '-' ? this.groups + 1 - n : sign === '+' ? this.groups + n : n
    if (at < 0 || (sign && (!n || at < 1)) || at > MAX_COUNT) throw new BadPattern('no such group')
    return at
  }

  private numbered(n: number): number[] {
    this.later.push(() => {
      if (n > this.groups) throw new BadPattern('no such group')
    })
    return [n]
  }

  private byName(name: string): number[] {
    const groups: number[] = []
    this.later.push(() => {
      const all = this.names.get(name)
      if (!all) throw new BadPattern('no group of that name')
      groups.push(...all)
    })
    return groups
  }

  private ref(groups: number[]): Node {
    return { k: 'ref', groups, anyCase: this.o.i }
  }

  private call(n: number | string): Node {
    const node: Node = { k: 'call', n: typeof n === 'number' ? n : 0 }
    this.calls = true
    const groups = typeof n === 'number' ? this.numbered(n) : this.byName(n)
    this.later.push(() => void (node.n = groups[0]))
    return node
  }

  /** the character an escape names (`\n`, `\x{41}`), from after the backslash on; undefined: it is another one */
  private escaped(inClass: boolean): number | undefined {
    const c = this.src[this.i]
    if (c === undefined) throw new BadPattern('ends with a backslash')
    if (!/[A-Za-z\d]/.test(c)) return this.char()
    const code = (m: RegExpExecArray | null, base: number): number => {
      const n = m ? parseInt(m[1], base) : NaN
      if (!(n <= 0x10ffff) || (n >= 0xd800 && n <= 0xdfff)) throw new BadPattern('no such character')
      return n
    }
    if (Object.hasOwn(CONTROL, c)) return this.i++, CONTROL[c]
    if (c === 'x') return code(this.match(/x(?=\{)/y) ? this.match(/\{[ \t]*([\da-f]+)[ \t]*\}/iy) : this.match(/x([\da-f]{1,2})/iy), 16)
    if (c === 'o') return code(this.match(/o\{[ \t]*([0-7]+)[ \t]*\}/y), 8)
    // (`\N{2}` is a count, `\N{name}` nothing that is read)
    if (this.match(/N(?=\{(?![ \t]*[\d,]))/y)) return code(this.match(/\{[ \t]*U\+([\da-f]+)[ \t]*\}/iy), 16)
    if (c === '0' || (inClass && /[1-7]/.test(c))) return code(this.match(/([0-7]{1,3})/y), 8)
    if (c === 'c') {
      const m = this.match(/c([ -~])/y)
      if (!m) throw new BadPattern('no such character')
      return m[1].toUpperCase().charCodeAt(0) ^ 64
    }
    if (inClass && c === 'b') return this.i++, 8
    return undefined
  }

  /** the set an escape names: `\d`, `\P{Lu}` */
  private escapedSet(): [set: CharSet, not: boolean] | undefined {
    const c = this.src[this.i]
    const small = c.toLowerCase()
    const not = c !== small
    if (small === 'p') {
      this.i++
      const m = this.match(/\{([^}]*)\}|([A-Za-z])/y)
      const name = (m?.[2] ?? m?.[1] ?? '').trim()
      const turned = name.startsWith('^')
      const set = m && property(turned ? name.slice(1).trim() : name, this.o.i)
      if (!set) throw new BadPattern('no such property')
      return [set, not !== turned]
    }
    if (small === 'd' || small === 's' || small === 'w' || small === 'h' || small === 'v') {
      this.i++
      return [kind(small, small === 'd' ? this.o.D : small === 's' ? this.o.S : this.o.W), not]
    }
    return undefined
  }

  private escape(): Node {
    this.i++
    const cp = this.escaped(false)
    if (cp !== undefined) return this.literal(cp)
    const set = this.escapedSet()
    if (set) return { k: 'set', set: set[1] ? classOf({ ranges: [], sets: [set] }, false, false) : set[0] }
    const c = this.src[this.i]
    if (/[1-9]/.test(c)) {
      const digits = /^\d+/.exec(this.src.slice(this.i, this.i + 12))![0]
      const n = +digits
      if (n < 10 || c >= '8' || n <= this.groups) {
        this.i += digits.length
        return this.ref(this.numbered(this.number('', digits)))
      }
      return this.literal(parseInt(this.match(/[0-7]{1,3}/y)![0], 8))
    }
    this.i++
    switch (c) {
      case 'A':
        return { k: 'at', place: 'start' }
      case 'Z':
        return { k: 'at', place: 'end' }
      case 'z':
        return { k: 'at', place: 'veryEnd' }
      case 'G':
        return { k: 'at', place: 'from' }
      case 'b':
      case 'B':
        return { k: 'word', set: kind('w', this.o.W), not: c === 'B' }
      case 'N':
        return { k: 'set', set: NOT_LF }
      case 'K':
        if (this.looks) throw new BadPattern('\\K in a look around')
        return { k: 'keep' }
      case 'R': {
        // (a break of two characters is one, and not given back by half)
        const line = classOf({ ranges: [[10, 13], [0x85, 0x85], [0x2028, 0x2029]], sets: [] }, false, false)
        return { k: 'atomic', body: { k: 'alt', items: [{ k: 'text', s: '\r\n' }, { k: 'set', set: line }] } }
      }
      case 'g': {
        const m = this.match(/\{[ \t]*(?:([+-]?)(\d+)|([\p{L}_][\p{L}\p{Nd}_]*))[ \t]*\}|([+-]?)(\d+)/uy)
        if (m) return this.ref(m[3] ? this.byName(m[3]) : this.numbered(this.number(m[1] ?? m[4], m[2] ?? m[5])))
        const call = this.match(/<(?:([+-]?)(\d+)|([\p{L}_][\p{L}\p{Nd}_]*))>|'(?:([+-]?)(\d+)|([\p{L}_][\p{L}\p{Nd}_]*))'/uy)
        if (call) return this.call(call[3] ?? call[6] ?? this.number(call[1] ?? call[4] ?? '', call[2] ?? call[5]))
        throw new BadPattern('\\g of no group')
      }
      case 'k': {
        const m = this.match(/\{[ \t]*([\p{L}_][\p{L}\p{Nd}_]*)[ \t]*\}|<([\p{L}_][\p{L}\p{Nd}_]*)>|'([\p{L}_][\p{L}\p{Nd}_]*)'/uy)
        if (!m) throw new BadPattern('\\k of no name')
        return this.ref(this.byName(m[1] ?? m[2] ?? m[3]))
      }
      default:
        throw new BadPattern(`\\${c}`)
    }
  }

  private charClass(): Node {
    // (the start and the end of a word, as other programs write them)
    const edge = this.match(/\[\[:([<>]):\]\]/y)
    if (edge) {
      const set = kind('w', this.o.W)
      const beside: Node = { k: 'look', back: edge[1] === '>', not: false, body: { k: 'set', set }, lengths: [[1, 1]] }
      return { k: 'seq', items: [{ k: 'word', set, not: false }, beside] }
    }
    if (this.match(NAMED_CLASS)) throw new BadPattern('a named class outside a class')
    this.i++
    const not = this.take('^')
    const items: ClassItems = { ranges: [], sets: [] }
    /** the character a range could begin with: undefined after a range, null after a set */
    let from: number | null | undefined
    let quoting = false
    /** goes past the signs around quoted text, and the blanks that are left out */
    const skip = () => {
      for (;;) {
        if (quoting) {
          if (!this.take('\\E')) return
          quoting = false
        } else if (this.take('\\Q')) quoting = true
        else if (!this.take('\\E') && !(this.o.xx && this.match(/[ \t]+/y))) return
      }
    }
    const next = () => (quoting ? this.char() : this.member())
    for (let first = true; ; first = false) {
      skip()
      if (this.i >= this.src.length) throw new BadPattern('a class without an end')
      if (!quoting && !first && this.take(']')) break
      if (!quoting && from !== undefined && !(from === null && this.google) && this.src[this.i] === '-') {
        this.i++
        skip()
        if (!quoting && this.src[this.i] === ']') items.ranges.push([45, 45])
        else {
          const to = next()
          if (from === null || typeof to !== 'number') throw new BadPattern('a range from a set, or to one')
          if (to < from) throw new BadPattern('a range the wrong way round')
          items.ranges.push([from, to])
        }
        from = undefined
        continue
      }
      const m = next()
      from = typeof m === 'number' ? m : null
      if (typeof m === 'number') items.ranges.push([m, m])
      else items.sets.push(m)
    }
    return { k: 'set', set: classOf(items, not, this.o.i) }
  }

  /** what stands next in a class: a character, or a set */
  private member(): number | [CharSet, boolean] {
    if (this.take('\\')) {
      const cp = this.escaped(true)
      if (cp !== undefined) return cp
      const set = this.escapedSet()
      if (set) return set
      if (/[89]/.test(this.src[this.i])) return this.char()
      throw new BadPattern('an escape a class has none of')
    }
    const named = this.match(NAMED_CLASS)
    if (!named) return this.char()
    const ascii = named[3] === 'digit' || named[3] === 'xdigit' ? this.o.T : this.o.P
    const set = named[1] === ':' ? posix(named[3], ascii, this.o.i) : undefined
    if (!set) throw new BadPattern('no such class')
    return [set, named[2] === '^']
  }

  /** what a bracket opens; undefined: options for what follows it in the same group */
  private bracket(): Node | undefined {
    this.i++
    let form: string | undefined
    if (this.src[this.i] === '*') {
      const verb = this.match(/\*(?:(F|FAIL)|(COMMIT)|(PRUNE)|(SKIP))\)/y)
      if (verb) {
        if (verb[1]) return { k: 'fail' }
        if (this.closed) throw new BadPattern('a verb in an atomic group or a look around')
        this.cuts = true
        return { k: 'cut', then: verb[2] ? 'none' : verb[3] ? 'next' : 'here' }
      }
      const named = this.match(/\*([a-z_]+):/y)
      form = named && Object.hasOwn(NAMED, named[1]) ? NAMED[named[1]] : undefined
      if (!form) throw new BadPattern('a verb that is not read')
    } else if (this.src[this.i] !== '?') return this.inside(() => (this.o.n ? { k: 'seq', items: [this.alternatives()] } : this.group()))
    else {
      const m = this.match(/\?(?:<?[=!]|[>|:])/y)
      if (m) form = m[0]
    }
    switch (form) {
      case '?:': {
        const node = this.inside(() => this.alternatives())
        // (a group can be repeated, whatever is in it)
        return { k: 'seq', items: [node] }
      }
      case '?|':
        this.resets = true
        return this.inside(() => ({ k: 'seq', items: [this.alternatives(true)] }))
      case '?>':
        return this.inside(() => this.once(() => ({ k: 'atomic', body: this.alternatives() })))
      case '?=':
      case '?!':
      case '?<=':
      case '?<!':
        return this.inside(() => this.look(form))
    }
    this.i++
    const named = this.match(/P?<|'/y)
    if (named) {
      const name = this.name()
      this.need(named[0] === "'" ? "'" : '>')
      return this.inside(() => this.group(name))
    }
    if (this.take('P=')) {
      const ref = this.ref(this.byName(this.name()))
      this.need(')')
      return ref
    }
    if (this.take('P>') || this.take('&')) {
      const call = this.call(this.name())
      this.need(')')
      return call
    }
    const call = this.match(/(?:R|([+-]?)(\d+))\)/y)
    if (call) return this.call(call[2] ? this.number(call[1], call[2]) : 0)
    if (this.src[this.i] === '(') return this.condition()
    return this.options()
  }

  /** reads the inside of a group, up to the bracket that closes it; the options set there end with it */
  private inside<T>(read: () => T): T {
    if (++this.depth > MAX_DEPTH) throw new BadPattern('groups too deep')
    const o = this.o
    this.o = { ...o }
    const node = read()
    this.need(')')
    this.o = o
    this.depth--
    return node
  }

  private once<T>(read: () => T): T {
    this.closed++
    const node = read()
    this.closed--
    return node
  }

  private group(name?: string): Node {
    const n = ++this.groups
    if (n > MAX_COUNT) throw new BadPattern('too many groups')
    if (name !== undefined) {
      const all = this.names.get(name)
      for (const [other, groups] of this.names) if (other !== name && groups.includes(n)) throw new BadPattern('two names for one group')
      if (!all) this.names.set(name, [n])
      else if (!all.includes(n)) {
        if (!this.o.J) throw new BadPattern('two groups of one name')
        all.push(n)
      }
    }
    const node: Node = { k: 'group', n, body: EMPTY }
    ;(this.bodies[n] ??= []).push(node)
    node.body = this.alternatives()
    return node
  }

  private look(form: string): Look {
    const back = form.includes('<')
    this.looks++
    const body = this.once(() => this.alternatives())
    this.looks--
    const node: Look = { k: 'look', back, not: form.endsWith('!'), body }
    if (back) {
      this.later.push(() => {
        node.lengths = (body.k === 'alt' ? body.items : [body]).map((x) => this.length(x))
        const fixed = node.lengths.every(([a, b]) => a === b)
        if (node.lengths.some(([, b]) => b > (fixed ? MAX_COUNT : 255))) throw new BadPattern('a look back that is too long')
      })
    }
    return node
  }

  /** how many characters `node` can match: at least, at most */
  private length(node: Node, inside: number[] = []): [number, number] {
    switch (node.k) {
      case 'set':
        return [1, 1]
      case 'text': {
        const n = [...node.s].length
        return [n, n]
      }
      case 'seq':
        return node.items.reduce<[number, number]>(([a, b], x) => {
          const [c, d] = this.length(x, inside)
          return [a + c, b + d]
        }, [0, 0])
      case 'alt': {
        const all = node.items.map((x) => this.length(x, inside))
        return [Math.min(...all.map((x) => x[0])), Math.max(...all.map((x) => x[1]))]
      }
      case 'group':
        return this.lengthOf(node.n, node.body, inside)
      case 'atomic':
        return this.length(node.body, inside)
      case 'rep': {
        const [a, b] = this.length(node.body, inside)
        return [a * node.min, b && node.max ? b * node.max : 0]
      }
      case 'if': {
        const [a, b] = this.length(node.yes, inside)
        const [c, d] = this.length(node.no, inside)
        return node.test === 'never' ? [0, 0] : [Math.min(a, c), Math.max(b, d)]
      }
      case 'ref':
      case 'call': {
        const n = node.k === 'call' ? node.n : node.groups[0]
        if (this.resets || (node.k === 'ref' && node.groups.length > 1) || inside.includes(n)) throw new BadPattern('a look back of no known length')
        const body = this.bodies[n][0]
        return this.lengthOf(n, body.k === 'group' ? body.body : body, inside)
      }
      default:
        return [0, 0]
    }
  }

  /** (reckoned once: groups that call one another twice each would double it with each of them) */
  private lengthOf(n: number, body: Node, inside: number[]): [number, number] {
    let known = this.resets ? undefined : this.lengths.get(n)
    if (!known) this.lengths.set(n, (known = this.length(body, [...inside, n])))
    return known
  }

  private condition(): Node {
    let test: Test | undefined
    const m = this.match(/\((?:([+-]?)(\d+)|<([\p{L}_][\p{L}\p{Nd}_]*)>|'([\p{L}_][\p{L}\p{Nd}_]*)'|(DEFINE)|([\p{L}_][\p{L}\p{Nd}_]*)|R&([\p{L}_][\p{L}\p{Nd}_]*))\)/uy)
    if (m) {
      const [, sign, digits, a, b, define, plain, inName] = m
      if (define && !this.names.has('DEFINE')) test = 'never'
      else if (digits) test = { groups: this.numbered(this.number(sign, digits)) }
      else if (inName) {
        const at: { in: number | undefined } = { in: undefined }
        const groups = this.byName(inName)
        this.later.push(() => void (at.in = groups[0]))
        test = at
      } else {
        const name = a ?? b ?? plain ?? define
        const within = plain && !this.names.has(plain) ? /^R(\d*)$/.exec(plain) : null
        test = within ? { in: within[1] ? this.numbered(this.number('', within[1]))[0] : undefined } : { groups: this.byName(name) }
      }
    } else {
      this.i++
      const named = this.match(/\*([a-z_]+):/y)
      const form = named ? NAMED[named[1]] : this.match(/\?<?[=!]/y)?.[0]
      if (!form || form === '?>') throw new BadPattern('a condition that is none')
      test = { look: this.inside(() => this.look(form)) }
    }
    return this.inside(() => {
      const parts = this.parts()
      if (parts.length > (test === 'never' ? 1 : 2)) throw new BadPattern('a condition of too many parts')
      return { k: 'if', test: test!, yes: parts[0], no: parts[1] ?? EMPTY }
    })
  }
  private options(): Node | undefined {
    const m = this.match(/(\^?)((?:a[DSWPT]*|[imsnUJx])*)(?:(-)((?:a[DSWPT]*|[imsnUJx])*))?([:)])/y)
    if (!m || (m[1] && m[3])) throw new BadPattern('options that are not read')
    const o = { ...this.o }
    if (m[1]) o.i = o.m = o.n = o.s = o.x = o.xx = false
    for (const [list, on] of [
      [m[2], true],
      [m[4] ?? '', false],
    ] as const) {
      for (const [w] of list.matchAll(/a[DSWPT]*|xx?|./g)) {
        if (w[0] === 'a') {
          for (const k of w.length > 1 ? w.slice(1) : 'DSWPT') {
            o[k as 'D'] = on
            if (k === 'P') o.T = on
          }
        } else if (w[0] === 'x') {
          o.x = on
          o.xx = on && w === 'xx'
        } else o[w as 'i'] = on
      }
    }
    if (m[5] === ')') {
      this.o = o
      return undefined
    }
    return this.inside(() => {
      this.o = o
      return { k: 'seq', items: [this.alternatives()] }
    })
  }
}

export const readPattern = (src: string, o: ReadOptions = {}): Tree => new Reader(src, o).read()
