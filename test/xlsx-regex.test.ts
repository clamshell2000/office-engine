/** the functions with regular expressions: #1576, #1577, #1578, #1690, #1693 */
import { describe, expect, test } from 'bun:test'
import { readPattern } from '../src/core/xlsx/formula/regex/read'
import { Program, remembering, TooCostly } from '../src/core/xlsx/formula/regex/run'
import { regexOf } from '../src/core/xlsx/formula/regex'
import { ERR } from '../src/core/xlsx/formula/types'
import { at, book, openBook, rows } from './xlsx-builder'

type Opened = Awaited<ReturnType<typeof openBook>>
const shown = async (o: Opened, refs: string[]) => Promise.all(refs.map((ref) => o.shown(0, at(ref).r, at(ref).c)))
/** what formulas show when they are typed into a sheet with these cells */
async function typed(cells: (string | number | null)[][], formulas: string[]): Promise<string[]> {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(cells) }] }))
  const out: string[] = []
  for (const f of formulas) {
    await o.set(0, 'Z1', f)
    out.push(...(await shown(o, ['Z1'])))
  }
  return out
}
const pairs = async (cells: (string | number | null)[][], list: [string, string][]) => {
  const got = await typed(cells, list.map((x) => x[0]))
  expect(list.map(([f], i) => [f, got[i]])).toEqual(list)
}

describe('patterns', () => {
  test('of PCRE2 (#1576)', () =>
    pairs([['Order 4512']], [
      ['=REGEXEXTRACT(A1,"[[:digit:]]+")', '4512'],
      ['=REGEXTEST(A1,"^[[:alpha:]]+ ")', 'TRUE'],
      ['=REGEXEXTRACT(A1,"(?P<no>\\d+)")', '4512'],
      ['=REGEXEXTRACT(A1,"\\A\\w+")', 'Order'],
      ['=REGEXEXTRACT(A1,"Order \\K\\d+")', '4512'],
      ['=REGEXREPLACE(A1,"\\h","-")', 'Order-4512'],
      ['=REGEXEXTRACT(A1,"\\d++")', '4512'],
      ['=REGEXEXTRACT(A1,"\\d+")', '4512'],
      ['=REGEXEXTRACT(A1,"\\Qr 4\\E")', 'r 4'],
      ['=REGEXEXTRACT(A1,"\\pL+")', 'Order'],
      ['=REGEXEXTRACT(A1,"\\x{4F}(?>\\w+)")', 'Order'],
      ['=REGEXEXTRACT(A1,"(?x) \\d{2} # two of them")', '45'],
      // (one that is not read is an error, not another expression that finds nothing)
      ['=REGEXTEST(A1,"\\X")', '#VALUE!'],
      ['=REGEXTEST(A1,"a**")', '#VALUE!'],
      ['=REGEXTEST(A1,"[:alpha:]")', '#VALUE!'],
      ['=REGEXTEST(A1,"(")', '#VALUE!'],
    ]))

  test('know the letters of every language, but for REGEXMATCH and QUERY (#1690)', () =>
    pairs([['Köln Süd', 'café']], [
      ['=REGEXEXTRACT(A1,"\\w+")', 'Köln'],
      ['=REGEXREPLACE(A1,"\\W","_")', 'Köln_Süd'],
      ['=REGEXREPLACE(A1,"(\\w+) (\\w+)","$2 $1")', 'Süd Köln'],
      ['=REGEXTEST(B1,"^\\w+$")', 'TRUE'],
      ['=REGEXEXTRACT(A1,"\\p{L}+")', 'Köln'],
      ['=REGEXEXTRACT(A1,"\\bS\\w*\\b")', 'Süd'],
      ['=REGEXTEST(A1,"KÖLN",1)', 'TRUE'],
      ['=REGEXMATCH(B1,"^\\w+$")', 'FALSE'],
      ['=REGEXMATCH(B1,"^caf\\W$")', 'TRUE'],
      ['=REGEXMATCH(B1,"^[[:alpha:]]+$")', 'FALSE'],
      ['=REGEXMATCH(B1,"^\\pL+$")', 'TRUE'],
      ['=COUNTA(QUERY(A1:B1,"select A where B matches \'caf\\W\'",0))', '1'],
    ]))
})

test('what is put in for a match (#1577)', () =>
  pairs([['Blue Chair', 'a.b']], [
    ['=REGEXREPLACE(A1,"(\\w+) (\\w+)","$2 $1")', 'Chair Blue'],
    ['=REGEXREPLACE(A1,"(\\w+) (\\w+)","${2} ${1}")', 'Chair Blue'],
    ['=REGEXREPLACE(A1,"(\\w+) (\\w+)","\\2 \\1")', 'Chair Blue'],
    ['=REGEXREPLACE(A1,"\\w+","[$0]")', '[Blue] [Chair]'],
    ['=REGEXREPLACE(A1,"(\\w+)","\\U$1")', 'BLUE CHAIR'],
    ['=REGEXREPLACE(A1,"(?<a>\\w+) (?<b>\\w+)","${b}")', 'Chair'],
    ['=REGEXREPLACE(A1,"Blue","\\$")', '$ Chair'],
    ['=REGEXREPLACE(A1,"Blue","$2")', '#VALUE!'],
    ['=CODE(REGEXREPLACE(A1,"Blue","\\n"))', '10'],
    ['=REGEXREPLACE(A1,"\\w+","\\L$0",2)', 'Blue chair'],
    ['=REGEXREPLACE(A1,"\\w+","<$0>",-1)', 'Blue <Chair>'],
    ['=REGEXREPLACE(A1,"\\w+","<$0>",3)', 'Blue Chair'],
    // (nothing found: nothing is put in)
    ['=REGEXREPLACE(A1,"Red","$2")', 'Blue Chair'],
    ['=REGEXREPLACE(B1,"\\.","")', 'ab'],
    ['=REGEXREPLACE(A1,"(x)?C","[$1]")', 'Blue []hair'],
    ['=REGEXREPLACE(REPT("a",32000),"a","aa")', '#VALUE!'],
  ]))

test('REGEXEXTRACT works on each cell of a range, and with each of several patterns (#1578)', async () => {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['Room 12'], ['no 34'], ['none'], ['5 kg']]) }] }))
  await o.set(0, 'C1', '=REGEXEXTRACT(A1:A4,"\\d+")')
  expect(await shown(o, ['C1', 'C2', 'C3', 'C4', 'C5'])).toEqual(['12', '34', '#N/A', '5', ''])
  await o.set(0, 'D1', '=IFNA(REGEXEXTRACT(A1:A4,"\\d+"),"-")')
  expect(await shown(o, ['D1', 'D2', 'D3', 'D4'])).toEqual(['12', '34', '-', '5'])
  await o.set(0, 'E1', '=REGEXEXTRACT(A1,{"\\d+";"[A-Z]"})')
  expect(await shown(o, ['E1', 'E2'])).toEqual(['12', 'R'])
  // of every match, or the groups, there is room for the first alone in each cell
  await o.set(0, 'F1', '=REGEXEXTRACT(A1:A4,"(\\w)(\\w)",2)')
  expect(await shown(o, ['F1', 'F2', 'F3', 'F4'])).toEqual(['R', 'n', 'n', 'k'])
  // one text: along the row, as before
  await o.set(0, 'G1', '=REGEXEXTRACT(A1,"\\w",1)')
  expect(await shown(o, ['G1', 'H1', 'I1'])).toEqual(['R', 'o', 'o'])
  await o.set(0, 'A3', 'now 7')
  expect(await shown(o, ['C3', 'D3'])).toEqual(['7', '7'])
})

test('XLOOKUP and XMATCH with the match mode 3 (#1693)', async () => {
  await pairs([['Room 12', 20], ['Hall 3', 120], ['Room 7', 8], ['Lobby', 40], [12, 1], [null, 2]], [
    ['=XLOOKUP("^Hall",A1:A6,B1:B6,"none",3)', '120'],
    ['=XLOOKUP("\\d{2}$",A1:A6,B1:B6,"none",3)', '20'],
    ['=XMATCH("^Room",A1:A6,3)', '1'],
    ['=XMATCH("^Room",A1:A6,3,-1)', '3'],
    ['=XLOOKUP("Hall*",A1:A6,B1:B6,"none",2)', '120'],
    ['=XLOOKUP("^hall",A1:A6,B1:B6,"none",3)', 'none'],
    ['=XLOOKUP("(?i)^hall",A1:A6,B1:B6,"none",3)', '120'],
    ['=XMATCH("x",A1:A6,3)', '#N/A'],
    ['=XMATCH("(",A1:A6,3)', '#VALUE!'],
    ['=XMATCH("^Room",A1:A6,4)', '#VALUE!'],
    ['=SUM(XLOOKUP({"^Hall";"^Lob"},A1:A6,B1:B6,"none",3))', '160'],
  ])
})

describe('an expression with very many ways to fail', () => {
  const solve = (p: string, text: string, after: number, left: number) => {
    remembering.after = after
    try {
      return new Program(readPattern(p)).all(text, { left }).map((m) => [m.start, m.end, ...m.groups].join()).join(';')
    } catch (e) {
      if (e instanceof TooCostly) return undefined
      throw e
    } finally {
      remembering.after = 1
    }
  }
  test('has the answer it has when all of them are gone through', () => {
    let seed = 7
    const rnd = () => {
      seed = (seed * 48271) % 2147483647
      return seed / 2147483647
    }
    const pick = <T>(a: T[]): T => a[Math.floor(rnd() * a.length)]
    const counts = ['*', '+', '?', '*?', '+?', '??', '*+', '{2}', '{1,3}', '{2,}', '{2,}?', '{0,2}?']
    const node = (d: number): string => {
      const r = rnd()
      if (!d || r < 0.4) return pick(['a', 'b', '[ab]', '.', '[^b]', '😀']) + (rnd() < 0.6 ? pick(counts) : '')
      if (r < 0.44) return pick(['^', '$', '\\b'])
      if (r < 0.9) return `(${r < 0.65 ? '' : '?:'}${either(d - 1)})${rnd() < 0.8 ? pick(counts) : ''}`
      return `${pick(['(?>', '(?=', '(?!'])}${either(d - 1)})`
    }
    const row = (d: number) => Array.from({ length: 1 + Math.floor(rnd() * 3) }, () => node(d)).join('')
    const either = (d: number): string => row(d) + (rnd() < 0.35 ? '|' + row(d) : '')
    let compared = 0
    let solved = 0
    for (let i = 0; i < 1500; i++) {
      const p = either(3) + pick(['', 'c', '$'])
      const text = Array.from({ length: 5 + Math.floor(rnd() * 15) }, () => pick(['a', 'a', 'a', 'b', 'b', '😀', 'c'])).join('')
      const all = solve(p, text, Infinity, 50_000)
      const remembered = solve(p, text, 0, 50_000)
      if (all === undefined) {
        if (remembered !== undefined) solved++
        continue
      }
      compared++
      expect([p, text, remembered]).toEqual([p, text, all])
    }
    expect([compared > 1200, solved > 20]).toEqual([true, true])
  })
  test('takes steps in proportion to its text', () => {
    const steps = (p: string, text: string) => {
      const meter = { left: 1e9 }
      expect(new Program(readPattern(p)).find(text, 0, meter)).toBeUndefined()
      return 1e9 - meter.left
    }
    for (const p of ['(a+)+$', '(a|aa)+$', '(\\w+\\s?)+!$', '.*.*.*x', 'a*a*a*b', '[^b]*b', '(?>a+)b', '(?=.*b)', '.*?b', '(((a?)*)*)*b', '(?:a|b|c)*d']) {
      const [short, long] = [2000, 20_000].map((n) => steps(p, 'a'.repeat(n) + '?'))
      expect([p, long / short < 12, long < 3_000_000]).toEqual([p, true, true])
    }
  })
})

test('REGEXMATCH reads what RE2 of Google Sheets reads another way as it does', () =>
  pairs([['an.na-b@mail.example.com', '+49 (30) 12-34']], [
    ['=REGEXMATCH(A1,"^[\\w-\\.]+@([\\w-]+\\.)+[\\w-]{2,4}$")', 'TRUE'],
    ['=REGEXMATCH(B1,"^\\+?[\\d\\s-()]+$")', 'TRUE'],
    ['=REGEXMATCH("a"&CHAR(10),"a$")', 'FALSE'],
    // (PCRE2 takes the hyphen after a set for a range that is none, and `$` stands before the last line feed)
    ['=REGEXTEST(A1,"[\\w-\\.]+")', '#VALUE!'],
    ['=REGEXTEST("a"&CHAR(10),"a$")', 'TRUE'],
  ]))

test('nothing holds the page: what is read, looked for or put in is given up after a moment', () => {
  const a = 'a'.repeat(32_000)
  const calls = Array.from({ length: 40 }, (_, i) => `((?${i + 2})(?${i + 2}))`).join('')
  const list: [name: string, run: () => unknown][] = [
    ['options', () => regexOf('(?' + 'x'.repeat(60) + '!')],
    ['the blanks of a property', () => regexOf('\\p{' + ' '.repeat(30_000))],
    ['groups that call one another in a look back', () => regexOf(`(?<=(?1))${calls}(a{70000})`)],
    ['a group again in any case', () => regexOf('^(.*)c.*.*\\1', { anyCase: true }).test('a'.repeat(8000) + 'bc' + 'a'.repeat(16_000))],
    ['a class of many sets', () => regexOf('^()\\1.*.*[' + '\\d'.repeat(500) + 'x]').test('😀'.repeat(16_000))],
    ['very many groups in very many matches', () => regexOf('a|' + '()'.repeat(16_000)).replace(a, '')],
    ['the whole text again and again', () => regexOf('^').replace(a, '\\U' + '$_'.repeat(16_000))],
    ['nothing again and again', () => regexOf('a()').replace(a, '$1'.repeat(16_000))],
  ]
  const answer = (run: () => unknown) => {
    const from = performance.now()
    try {
      return [run(), performance.now() - from] as const
    } catch (e) {
      return [e, performance.now() - from] as const
    }
  }
  expect(list.map(([name, run]) => [name, answer(run)] as const).map(([name, [got, ms]]) => [name, got === ERR.VALUE, ms < 5000])).toEqual(list.map(([name]) => [name, true, true]))
})

test('groups that count for nothing can be repeated', () => {
  expect(regexOf('(?n)(^)*a').test('a')).toBe(true)
  expect(regexOf('\\p{Inherited}').test('\u064e')).toBe(true)
})

test('what stands in a list again is found in one of some thousand characters', () => {
  const list = Array.from({ length: 250 }, (_, i) => `n${i % 240}`)
  const twice = regexOf('(?<![^ ])(\\w+), (?=(?:.* )?\\1(?:,|$))')
  expect(twice.replace(list.join(', '), '')).toBe(list.slice(10).join(', '))
  expect(regexOf('\\b(\\w+)\\b(?=.*\\b\\1\\b)').all(list.join(' '))).toEqual(list.slice(0, 10))
})
