import { describe, expect, test } from 'bun:test'
import { readPattern, BadPattern } from '../src/core/xlsx/formula/regex/read'
import { Replacement } from '../src/core/xlsx/formula/regex/replace'
import { Program } from '../src/core/xlsx/formula/regex/run'
import answers from './fixtures/pcre2-answers.json'

/** a text with everything but plain ASCII as its number */
const shown = (s: string) => [...s].map((c) => (/[ -\[\]-~]/.test(c) ? c : `<${c.codePointAt(0)!.toString(16)}>`)).join('')

/** what PCRE2's own test program says of a pattern and a text, in its words: each match, what is after it, its groups */
function answer(pattern: string, text: string, flags: string, by?: string): string {
  try {
    const program = new Program(readPattern(pattern, { anyCase: flags === 'i' }))
    const all = program.all(text, { left: 5_000_000 })
    if (by === undefined)
      return all
        .map((m) => {
          const groups = Array.from({ length: m.groups.length / 2 - 1 }, (_, i) => (m.groups[2 * i + 3] < 0 ? '~' : shown(text.slice(m.groups[2 * i + 2], m.groups[2 * i + 3]))))
          return [shown(text.slice(m.start, m.end)), '+' + shown(text.slice(m.end)), ...groups].join('|')
        })
        .join(' // ')
    if (!all.length) return `0: ${shown(text)}`
    const to = new Replacement(by, program.tree)
    let out = ''
    let at = 0
    for (const m of all) {
      out += text.slice(at, m.start) + to.fill(text, m)
      at = m.end
    }
    return `${all.length}: ${shown(out + text.slice(at))}`
  } catch (e) {
    if (e instanceof BadPattern) return 'bad'
    throw e
  }
}

// (fixtures/pcre2-answers.json: pattern, text, flags, what `pcre2test` 10.50 wrote, with UTF and UCP, and the text put in
// for a match; 40 000 more, made at random, were compared by hand)
describe('a regular expression matches what PCRE2 says', () => {
  const rows = answers as [string, string, string, string, string?][]
  test(`${rows.length} answers of pcre2test`, () => {
    expect(rows.length).toBeGreaterThan(500)
    expect(rows.flatMap(([p, t, f, want, by]) => (answer(p, t, f, by) === want ? [] : [[p, t, f, by, want, answer(p, t, f, by)]]))).toEqual([])
  })
  test('what is not read is an error, not another expression', () => {
    for (const p of ['\\X', '\\C', '(*ACCEPT)', '(*CRLF)a', 'a(*THEN)b', '(?C1)a', '(?>a(*SKIP)b)', '\\N{LATIN SMALL LETTER A}', '\\i', '\\p{Nope}', '[[:nope:]]', '(?z)a'])
      expect([p, answer(p, 'aaa', '')]).toEqual([p, 'bad'])
  })
})
