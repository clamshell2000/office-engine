/**
 * Regular expressions of formulas. Excel's (REGEXTEST, REGEXEXTRACT, REGEXREPLACE, XLOOKUP and XMATCH with the match
 * mode 3) are those of PCRE2, with its Unicode classes; Google's (REGEXMATCH, `matches` of QUERY) read what they share
 * with them, and know the letters of ASCII only in `\w`. A RegExp of JavaScript is another language (`\A` is an A there,
 * `\K` a K), and one that backtracks for hours holds the whole worker: so they are read and run here.
 */
import { MAX_CELL_TEXT } from '../../limits'
import { ERR } from '../types'
import { BadPattern, readPattern, type ReadOptions } from './read'
import { Replacement } from './replace'
import { Program, TooCostly, type Meter } from './run'

/**
 * How many steps a call may take, a fraction of a second. An expression without `\1` takes some for each character; one
 * that finds the words or the entries of a list that come again takes the square of it, and a cell has thousands of them.
 */
const steps = (text: string): number => 3_000_000 + 200 * text.length

export class Regex {
  private readonly program: Program
  private last?: { src: string; replacement: Replacement }

  constructor(pattern: string, options: ReadOptions) {
    this.program = new Program(readPattern(pattern, options))
  }

  test(text: string, meter: Meter = { left: steps(text) }): boolean {
    return costing(() => this.program.find(text, 0, meter) !== undefined)
  }

  /** whether it matches the whole text */
  matches(text: string): boolean {
    return costing(() => this.program.find(text, 0, { left: steps(text) }, { whole: true }) !== undefined)
  }

  /** the first match and its groups */
  first(text: string): string[] | undefined {
    const m = costing(() => this.program.find(text, 0, { left: steps(text) }))
    return m && [text.slice(m.start, m.end), ...Array.from({ length: m.groups.length / 2 - 1 }, (_, i) => (m.groups[2 * i + 3] < 0 ? '' : text.slice(m.groups[2 * i + 2], m.groups[2 * i + 3])))]
  }

  /** every match */
  all(text: string): string[] {
    return costing(() => this.program.all(text, { left: steps(text) })).map((m) => text.slice(m.start, m.end))
  }

  /** `text` with every match replaced, or only the one of that number (from the end when it is below 0) */
  replace(text: string, by: string, nth = 0): string {
    const meter = { left: steps(text) }
    const all = costing(() => this.program.all(text, meter))
    const one = nth && all[nth > 0 ? nth - 1 : all.length + nth]
    // (what stands for a match is read when there is one: `$1` of no group is no fault before)
    if (!all.length || (nth && !one)) return text
    if (this.last?.src !== by) this.last = { src: by, replacement: costing(() => new Replacement(by, this.program.tree)) }
    const { replacement } = this.last
    let out = ''
    let at = 0
    for (const m of one ? [one] : all) {
      out += text.slice(at, m.start) + costing(() => replacement.fill(text, m, meter))
      if (out.length > MAX_CELL_TEXT) throw ERR.VALUE
      at = m.end
    }
    return out + text.slice(at)
  }
}

/** runs what reads or runs an expression; one that is none, or that takes too long, is #VALUE! */
function costing<T>(run: () => T): T {
  try {
    return run()
  } catch (e) {
    if (e instanceof BadPattern || e instanceof TooCostly || e instanceof RangeError) throw ERR.VALUE
    throw e
  }
}

const read = new Map<string, Regex | null>()
/** how long the patterns of `read` are together: one of 32,000 characters takes some 8 MB when it is read */
let kept = 0

/** the expression, read once for all the cells that ask for it; #VALUE! when it is none */
export function regexOf(pattern: string, { anyCase = false, google = false }: ReadOptions = {}): Regex {
  const key = `${anyCase ? 'i' : ''}${google ? 'g' : ''}/${pattern}`
  let r = read.get(key)
  if (r === undefined) {
    try {
      r = costing(() => new Regex(pattern, { anyCase, google }))
    } catch (e) {
      if (e !== ERR.VALUE) throw e
      r = null
    }
    if (read.size >= 256 || (kept += pattern.length) > 200_000) {
      read.clear()
      kept = pattern.length
    }
    read.set(key, r)
  }
  if (!r) throw ERR.VALUE
  return r
}
