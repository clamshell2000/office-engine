/** What REGEXREPLACE puts in place of a match: the replacement of PCRE2's `pcre2_substitute`, in its extended form. */
import { MAX_CELL_TEXT } from '../../limits'
import { folded } from './chars'
import { BadPattern, type Tree } from './read'
import { TooCostly, type Found, type Meter } from './run'

type Part =
  | string
  /** what a group holds, the first of these that holds anything */
  | { groups: number[] }
  | { piece: 'before' | 'after' | 'all' | 'last' }
  /** small or capital letters from here on (`E`: as they are), or for the next one only */
  | { letters: 'U' | 'L' | 'E' | 'u' | 'l' }
  | { groups: number[]; yes: Part[]; no: Part[] }

const NAME = /[\p{L}_][\p{L}\p{Nd}_]*/uy
const CONTROL: Record<string, number> = { a: 7, b: 8, e: 27, f: 12, n: 10, r: 13, t: 9, v: 11 }

export class Replacement {
  private readonly parts: Part[]
  private i = 0

  constructor(
    private readonly src: string,
    private readonly tree: Tree,
  ) {
    this.parts = this.read('')
    if (this.i < src.length) throw new BadPattern('a brace too many')
  }

  private match(re: RegExp): RegExpExecArray | null {
    re.lastIndex = this.i
    const m = re.exec(this.src)
    if (m) this.i += m[0].length
    return m
  }

  private numbered(digits: string): number[] {
    const n = +digits
    if (n > this.tree.groups) throw new BadPattern('no such group')
    return [n]
  }

  private named(name: string): number[] {
    const all = this.tree.names.get(name)
    if (!all) throw new BadPattern('no group of that name')
    return all
  }

  /** the parts up to one of the signs of `end`, which only the text of `${1:+…:…}` ends with */
  private read(end: string): Part[] {
    const out: Part[] = []
    const text = (s: string) => {
      if (typeof out.at(-1) === 'string') out[out.length - 1] += s
      else out.push(s)
    }
    while (this.i < this.src.length) {
      const c = this.src[this.i]
      if (end.includes(c)) break
      this.i++
      if (c === '$') this.dollar(out, text)
      else if (c === '\\') this.escape(out, text)
      else text(c)
    }
    return out
  }

  private dollar(out: Part[], text: (s: string) => void): void {
    const m = this.match(/([$&`'_+])|(\d+)|<([\p{L}_][\p{L}\p{Nd}_]*)>|([\p{L}_][\p{L}\p{Nd}_]*)|\{(?:(\d+)|([\p{L}_][\p{L}\p{Nd}_]*))(\}|:[-+])/uy)
    if (!m) throw new BadPattern('$ of nothing')
    const [, sign, digits, a, b, n, name, more] = m
    if (sign === '$') text('$')
    else if (sign === '&') out.push({ groups: [0] })
    else if (sign === '_' && this.match(NAME)) throw new BadPattern('no group of that name')
    else if (sign) out.push({ piece: ({ '`': 'before', "'": 'after', _: 'all', '+': 'last' } as const)[sign as '`'] })
    else if (more === undefined) out.push({ groups: digits ? this.numbered(digits) : this.named(a ?? b) })
    else {
      const groups = n ? this.numbered(n) : this.named(name)
      if (more === '}') out.push({ groups })
      else {
        const first = this.read(more === ':-' ? '}' : ':}')
        const second = more === ':+' && this.match(/:/y) ? this.read('}') : []
        if (!this.match(/\}/y)) throw new BadPattern('a brace without an end')
        out.push(more === ':-' ? { groups, yes: [{ groups }], no: first } : { groups, yes: first, no: second })
      }
    }
  }

  private escape(out: Part[], text: (s: string) => void): void {
    const c = this.src[this.i]
    if (c === undefined) throw new BadPattern('ends with a backslash')
    const code = (m: RegExpExecArray | null, base: number) => {
      const n = m ? parseInt(m[1], base) : NaN
      if (!(n <= 0x10ffff) || (n >= 0xd800 && n <= 0xdfff)) throw new BadPattern('no such character')
      text(String.fromCodePoint(n))
    }
    if (!/[A-Za-z\d]/.test(c)) {
      this.i++
      text(c)
    } else if (/[ULEul]/.test(c)) {
      this.i++
      out.push({ letters: c as 'U' })
    } else if (c === 'Q') {
      const to = this.src.indexOf('\\E', this.i)
      text(this.src.slice(this.i + 1, to < 0 ? undefined : to))
      this.i = to < 0 ? this.src.length : to + 2
    } else if (Object.hasOwn(CONTROL, c)) {
      this.i++
      text(String.fromCharCode(CONTROL[c]))
    } else if (c === 'x') code(this.src[this.i + 1] === '{' ? this.match(/x\{[ \t]*([\da-f]+)[ \t]*\}/iy) : this.match(/x([\da-f]{1,2})/iy), 16)
    else if (c === 'o') code(this.match(/o\{[ \t]*([0-7]+)[ \t]*\}/y), 8)
    else if (c === 'N') code(this.match(/N\{[ \t]*U\+([\da-f]+)[ \t]*\}/iy), 16)
    else if (c === '0') code(this.match(/([0-7]{1,3})/y), 8)
    else if (c === 'c') {
      const m = this.match(/c([ -~])/y)
      if (!m) throw new BadPattern('no such character')
      text(String.fromCharCode(m[1].toUpperCase().charCodeAt(0) ^ 64))
    } else if (/\d/.test(c)) {
      const [digits] = /^\d+/.exec(this.src.slice(this.i))!
      if (+digits >= 10 && c < '8' && +digits > this.tree.groups) code(this.match(/([0-7]{1,3})/y), 8)
      else {
        this.i += digits.length
        out.push({ groups: this.numbered(digits) })
      }
    } else {
      const m = this.match(/g<(?:(\d+)|([\p{L}_][\p{L}\p{Nd}_]*))>/uy)
      if (!m) throw new BadPattern(`\\${c}`)
      out.push({ groups: m[1] ? this.numbered(m[1]) : this.named(m[2]) })
    }
  }

  /** what stands in place of the match `m` of `text`; it costs steps as the search does, and is no longer than a cell */
  fill(text: string, m: Found, meter: Meter = { left: Infinity }): string {
    let out = ''
    /** the next letter, and those after it */
    let next: 'U' | 'L' | undefined
    let rest: 'U' | 'L' | undefined
    const put = (s: string) => {
      if (out.length + s.length > MAX_CELL_TEXT) throw new TooCostly()
      if (!next && !rest) out += s
      else {
        for (const c of s) {
          const to = next ?? rest
          next = undefined
          out += to ? inCase(c, to) : c
        }
      }
    }
    const held = (groups: number[]) => {
      const n = groups.find((g) => !g || m.groups[2 * g + 1] >= 0)
      return n === undefined ? undefined : n ? text.slice(m.groups[2 * n], m.groups[2 * n + 1]) : text.slice(m.start, m.end)
    }
    const write = (parts: Part[]) => {
      for (const p of parts) {
        if ((meter.left -= 4) < 0) throw new TooCostly()
        if (typeof p === 'object' && 'groups' in p) meter.left -= p.groups.length >> 3
        if (typeof p === 'string') put(p)
        else if ('letters' in p) {
          if (p.letters === 'u' || p.letters === 'l') {
            next = p.letters === 'u' ? 'U' : 'L'
            rest = undefined
          } else rest = p.letters === 'E' ? undefined : p.letters
          if (p.letters === 'E') next = undefined
        } else if ('piece' in p) {
          if (p.piece === 'last') {
            let n = this.tree.groups
            while (n > 0 && m.groups[2 * n + 1] < 0) n--
            meter.left -= (this.tree.groups - n) >> 3
            if (n) put(held([n])!)
          } else put(p.piece === 'before' ? text.slice(0, m.start) : p.piece === 'after' ? text.slice(m.end) : text)
        } else if ('yes' in p) write(held(p.groups) === undefined ? p.no : p.yes)
        // (a group that is not in this match is nothing)
        else put(held(p.groups) ?? '')
      }
    }
    write(this.parts)
    return out
  }
}

/** the letter as a capital or a small one, where it has one of that kind that is one character */
function inCase(c: string, to: 'U' | 'L'): string {
  const other = to !== 'U' ? c.toLowerCase() : c === 'ß' ? 'ẞ' : c.toUpperCase()
  return other.length === (other.codePointAt(0)! > 0xffff ? 2 : 1) && folded(other.codePointAt(0)!) === folded(c.codePointAt(0)!) ? other : c
}
