/** Sets of characters of a regular expression, and which characters are the same letter in the other case. */

const CASED = [
  [0x41, 0x587],
  [0x10a0, 0x10ff],
  [0x13a0, 0x13fd],
  [0x1c80, 0x1cbf],
  [0x1d79, 0x1fff],
  [0x2126, 0x24e9],
  [0x2c00, 0x2d2d],
  [0xa640, 0xabbf],
  [0xff21, 0xff5a],
  [0x10400, 0x118df],
  [0x16e40, 0x16eff],
  [0x1e900, 0x1e943],
]

/** letters that are one by Unicode's simple folding, which the upper and the lower case of each do not show */
const SAME: Record<number, number> = { 0x1fd3: 0x390, 0x1fe3: 0x3b0, 0xfb05: 0xfb06 }

/** what all the cases of a letter have in common (`k`, `K` and the sign of Kelvin: `k`) */
export function folded(cp: number): number {
  // (a dotless i is no i)
  if (cp < 0x41 || cp === 0x131) return cp
  if (SAME[cp]) return SAME[cp]
  const s = String.fromCodePoint(cp)
  const one = (t: string) => (t.length === (t.codePointAt(0)! > 0xffff ? 2 : 1) ? t : undefined)
  const upper = one(s.toUpperCase()) ?? s
  return (one(upper.toLowerCase()) ?? upper).codePointAt(0)!
}

let families: Map<number, number[]> | undefined

/** the character and its other cases */
export function cases(cp: number): readonly number[] {
  if (!families) {
    families = new Map()
    for (const [from, to] of CASED) {
      for (let c = from; c <= to; c++) {
        const key = folded(c)
        if (key === c) continue
        const all = families.get(key)
        if (!all) families.set(key, [key, c])
        else if (!all.includes(c)) all.push(c)
      }
    }
    families.set(0xfb06, [0xfb06, 0xfb05])
  }
  return families.get(folded(cp)) ?? [cp]
}

type Rule = (cp: number) => boolean

export class CharSet {
  /** of the first 256 characters: 1 those in the set */
  readonly low = new Uint8Array(256)
  /** of the others, asked once each, by the 256: 1 not in the set, 2 in it */
  private readonly high: (Uint8Array | undefined)[] = []

  constructor(
    private readonly rule: Rule,
    /** nothing past the first 256 characters is in it */
    readonly narrow = false,
  ) {
    for (let c = 0; c < 256; c++) this.low[c] = rule(c) ? 1 : 0
  }

  has(cp: number): boolean {
    if (cp < 256) return this.low[cp] === 1
    if (this.narrow) return false
    const page = (this.high[cp >> 8] ??= new Uint8Array(256))
    return (page[cp & 255] ||= this.rule(cp) ? 2 : 1) === 2
  }
}

const within =
  (...ranges: [number, number][]): Rule =>
  (cp) =>
    ranges.some(([a, b]) => cp >= a && cp <= b)
const like = (re: RegExp): Rule => {
  return (cp) => re.test(String.fromCodePoint(cp))
}
const either =
  (...rules: Rule[]): Rule =>
  (cp) =>
    rules.some((r) => r(cp))

/** the white space of `\h` and of `\v` */
const across = within([9, 9], [32, 32], [0xa0, 0xa0], [0x1680, 0x1680], [0x180e, 0x180e], [0x2000, 0x200a], [0x202f, 0x202f], [0x205f, 0x205f], [0x3000, 0x3000])
const down = within([10, 13], [0x85, 0x85], [0x2028, 0x2029])

const made = new Map<string, CharSet>()
const kept = (name: string, rule: () => Rule, narrow = false): CharSet => {
  let set = made.get(name)
  if (!set) {
    if (made.size >= 1000) made.clear()
    made.set(name, (set = new CharSet(rule(), narrow)))
  }
  return set
}

export const ANY = new CharSet(() => true)
export const NOT_LF = new CharSet((cp) => cp !== 10)

export const single = (cp: number): CharSet => kept(`=${cp}`, () => (c) => c === cp, cp < 256)

/** `\d`, `\s`, `\w`, `\h`, `\v`; `ascii`: as they are without Unicode */
export function kind(letter: 'd' | 's' | 'w' | 'h' | 'v', ascii: boolean): CharSet {
  return kept((ascii ? 'a' : 'u') + letter, () => {
    if (letter === 'h') return across
    if (letter === 'v') return down
    if (letter === 'd') return ascii ? within([48, 57]) : like(/^\p{Nd}/u)
    if (letter === 's') return ascii ? within([9, 13], [32, 32]) : either(like(/^\p{Z}/u), across, down)
    return ascii ? like(/^\w/) : like(/^[\p{L}\p{N}\p{Mn}\p{Pc}]/u)
  })
}

const POSIX: Record<string, [unicode: RegExp, ascii: RegExp]> = {
  alnum: [/^[\p{L}\p{N}]/u, /^[A-Za-z\d]/],
  alpha: [/^\p{L}/u, /^[A-Za-z]/],
  ascii: [/^[\0-\x7f]/, /^[\0-\x7f]/],
  cntrl: [/^\p{Cc}/u, /^[\0-\x1f\x7f]/],
  graph: [/^(?![\u061c\u180e\u2066-\u2069])[\p{L}\p{M}\p{N}\p{P}\p{S}\p{Cf}]/u, /^[!-~]/],
  lower: [/^\p{Ll}/u, /^[a-z]/],
  print: [/^(?![\u061c\u180e\u2066-\u2069])[\p{L}\p{M}\p{N}\p{P}\p{S}\p{Cf}\p{Zs}]/u, /^[ -~]/],
  punct: [/^(?:\p{P}|(?=[\0-\xff])\p{S})/u, /^[!-/:-@[-`{-~]/],
  upper: [/^\p{Lu}/u, /^[A-Z]/],
  xdigit: [/^[\da-f\uff10-\uff19\uff21-\uff26\uff41-\uff46]/i, /^[\da-f]/i],
}
/** `[:alpha:]`; `anyCase`: small and capital letters are the same. Undefined: there is none of that name. */
export function posix(name: string, ascii: boolean, anyCase: boolean): CharSet | undefined {
  if (name === 'digit') return kind('d', ascii)
  if (name === 'space') return kind('s', ascii)
  if (name === 'word') return kind('w', ascii)
  if (name === 'blank') return ascii ? kept('ablank', () => within([9, 9], [32, 32])) : kind('h', false)
  if (!Object.hasOwn(POSIX, name)) return undefined
  // (of the letters outside ASCII each stays what it is: a peculiarity of PCRE2's, which `\p{Lu}` does not share)
  if (anyCase && ascii && (name === 'lower' || name === 'upper')) return posix('alpha', true, false)
  return kept(`${ascii ? 'a' : 'u'}:${name}`, () => like(POSIX[name][ascii ? 1 : 0]))
}

const CATEGORY = /^(?:c[cfnos]?|l[mout]?|ll|m[cen]?|n[dlo]?|p[cdefios]?|s[ckmo]?|z[lps]?)$/
const OWN: Record<string, RegExp> = {
  any: /^/,
  'l&': /^\p{LC}/u,
  lc: /^\p{LC}/u,
  xan: /^[\p{L}\p{N}]/u,
  xps: /^[\p{Z}\t-\r]/u,
  xsp: /^[\p{Z}\t-\r]/u,
  xwd: /^[\p{L}\p{N}\p{Mn}\p{Pc}]/u,
  xuc: /^[$@`\u00a0-\ud7ff\ue000-\uffff\u{10000}-\u{10ffff}]/u,
}

/** `\p{…}` by the name of the property. Undefined: there is none of that name, or nothing here knows it. */
export function property(name: string, anyCase: boolean): CharSet | undefined {
  // (no name is as long, and what reads it goes back over its blanks)
  if (name.length > 100) return undefined
  let loose = name.replace(/[\s_-]/g, '').toLowerCase()
  if (anyCase && /^l[ult]$/.test(loose)) loose = 'l&'
  const known = made.get(`p${loose}`)
  if (known) return known
  const keep = (re: RegExp) => kept(`p${loose}`, () => like(re))
  if (Object.hasOwn(OWN, loose)) return keep(OWN[loose])
  if (CATEGORY.test(loose)) return keep(new RegExp(`^\\p{${loose[0].toUpperCase()}${loose.slice(1)}}`, 'u'))
  const [, which = '', value] = /^(?:(sc|scx|script|script_?extensions)\s*[=:])?\s*(.*?)\s*$/is.exec(name)!
  const words = value.split(/[\s_-]+/).map((w) => w.charAt(0).toUpperCase() + w.slice(1).toLowerCase()).join('_')
  // (what is inherited is so by its own script)
  const tries = [`${/^(?:sc|script)$/i.test(which) || /^(?:inherited|zinh|qaai)$/i.test(words) ? 'sc' : 'scx'}=${words}`, ...(which ? [] : [words, value, value.toUpperCase()])]
  for (const t of tries) {
    if (!/^[\w=]+$/.test(t)) continue
    try {
      return keep(new RegExp(`^\\p{${t}}`, 'u'))
    } catch {
      // (not a name of JavaScript's)
    }
  }
  return undefined
}

/** a class (`[a-z\d]`): characters from … to …, and whole sets, some of them turned round */
export interface ClassItems {
  ranges: [from: number, to: number][]
  sets: [set: CharSet, not: boolean][]
}

export function classOf({ ranges, sets }: ClassItems, not: boolean, anyCase: boolean): CharSet {
  // (each range and each set once, in order: a class may have thousands of them, and is asked for every character)
  const from: number[] = []
  const to: number[] = []
  for (const [a, b] of [...ranges].sort((x, y) => x[0] - y[0])) {
    if (from.length && a <= to[to.length - 1] + 1) to[to.length - 1] = Math.max(to[to.length - 1], b)
    else from.push(a), to.push(b)
  }
  const inRange = (cp: number): boolean => {
    let lo = 0
    let hi = from.length
    while (lo < hi) {
      const mid = (lo + hi) >> 1
      if (from[mid] <= cp) lo = mid + 1
      else hi = mid
    }
    return lo > 0 && cp <= to[lo - 1]
  }
  const those = [new Set(sets.filter(([, n]) => !n).map(([s]) => s)), new Set(sets.filter(([, n]) => n).map(([s]) => s))].flatMap((all, n) => [...all].map((s) => [s, n === 1] as const))
  const has = (cp: number) => (anyCase ? cases(cp).some(inRange) : inRange(cp)) || those.some(([s, n]) => s.has(cp) !== n)
  return new CharSet(not ? (cp) => !has(cp) : has, !not && !anyCase && ranges.every(([, b]) => b < 256) && !sets.length)
}

/** the character `cp` in any case */
export const letter = (cp: number, anyCase: boolean): CharSet => {
  const all = anyCase ? cases(cp) : [cp]
  return all.length > 1 ? kept(`~${folded(cp)}`, () => (c) => all.includes(c)) : single(cp)
}
