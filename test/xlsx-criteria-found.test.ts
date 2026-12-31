/**
 * What a criterion of COUNTIF, SUMIF and the like finds, one of the database functions (#1689, #1700), and beside them a
 * pattern in MATCH, XMATCH and SEARCH. Each line is what Excel gives, asked of every cell on its own.
 */
import { describe, expect, test } from 'bun:test'
import { evaluateFormula, FormulaError, type CellProvider, type Value } from '../src/core/xlsx/formula'
import { work } from '../src/core/xlsx/formula/kept'
import { compareText, fold, latin } from '../src/core/xlsx/formula/values'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

const NA = new FormulaError('#N/A')
/** the cells by letter: `A` is the text D~1; P holds an empty text, Q nothing */
const NAMES = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabc'
const CELLS: Value[] = [
  'D~1', 'D1', 'D~~1', 'D~1x', '~', 'a*b', 'axb', 'a~b', 1, 2, '1', '2', 0, true, 'TRUE', '', null, NA, '#N/A', new FormulaError('#DIV/0!'),
  'caf\u00e9', 'cafe\u0301', 'cafe', 'a b', 'a\u00a0b', 'Ap', 'Apple', '5%', 0.05,
]
/** criterion, the cells COUNTIF counts (`-A`: all but A), DCOUNT where it differs, then MATCH (XMATCH too) and SEARCH */
const FOUND: [criterion: Value, countif: string, dcount?: string, match?: string, search?: string][] = [
  ['D~1', 'A', 'AD', 'B', 'B'],
  ['D~~1', 'C', undefined, 'A', 'AD'],
  ['D~1*', 'B', undefined, 'B', 'B'],
  ['D~~1*', 'AD', undefined, 'AD', 'AD'],
  ['D~?1', '', undefined, '', ''],
  ['D~*', '', undefined, '', ''],
  ['D~', '', 'ACD', '', 'ABCD'],
  ['~', 'E', undefined, 'P', '-PQRT'],
  ['~~', '', undefined, 'E', 'ACDEH'],
  ['*~', '-IJMNQRTc', undefined, '-IJMNQRTc', '-PQRT'],
  ['a~*b', 'F', undefined, 'F', 'F'],
  ['a*b', 'FGHXY', undefined, 'FGHXY', 'FGHXY'],
  ['a?b', 'FGHXY', undefined, 'FGHXY', 'FGHXY'],
  ['a~b', 'H', undefined, '', ''],
  ['~a~b', '', undefined, '', ''],
  ['?', 'EKL', '-IJMNPQRTc', 'EKL', '-PQRT'],
  ['*', '-IJMNQRTc', undefined, '-IJMNQRTc', '-PQRT'],
  ['=D~~1', 'C'],
  ['<>D~1', '-A'],
  ['<>D~~1', '-C'],
  ['<>D~~1*', '-AD'],
  ['<>a~*b', '-F'],
  ['<>*', 'IJMNQRTc'],
  ['1', 'IK', undefined, 'K', 'ABCDIK'],
  ['=1', 'IK'],
  ['<>1', '-I'],
  ['<>2', '-J'],
  ['<>', '-Q'],
  ['=', 'Q'],
  [null, 'M', '-'],
  ['<1', 'Mc'],
  ['>=1', 'IJ'],
  ['<>0', '-M'],
  ['<>5%', '-c'],
  ['<>TRUE', '-N'],
  ['=TRUE', 'N'],
  ['<>#N/A', '-R'],
  ['=#N/A', 'R'],
  ['<#N/A', 'T'],
  ['>=#DIV/0!', 'RT'],
  ['<>x', '-'],
  ['café', 'UV', 'U'],
  ['<>cafe\u0301', '-UV'],
  ['caf*', 'UVW', undefined, 'UVW', 'UVW'],
  ['a b', 'XY', undefined, 'XY', 'XY'],
  ['<>a b', '-XY'],
  ['a?b*', 'FGHXY', undefined, 'FGHXY', 'FGHXY'],
  ['Ap', 'Z', 'Za', 'Z', 'Za'],
  ['<Ap', 'EFHKLPSXYb'],
  ['>=Ap', 'ABCDGOUVWZa'],
  ['<>Ap', '-Z'],
  [1, 'IK'],
  [2, 'JL'],
  [true, 'N'],
  [new FormulaError('#N/A'), 'R'],
]
const letters = (s: string) => (s[0] === '-' ? [...NAMES].filter((c) => !s.includes(c)).join('') : s)

/** the cells of which `formula` gives something other than 0, FALSE and an error: the cell in A2, its header in A1, the criterion under the same header in B2, 1 in C2 */
const which = (formula: string, criterion: Value) =>
  CELLS.map((cell, i) => {
    const provider: CellProvider = { value: (_, r, c) => (r === 0 ? 'k' : r === 1 ? [cell, criterion, 1][c] : null), bounds: () => ({ rows: 2, cols: 3 }) }
    const v = evaluateFormula(formula, { provider, r: 5, c: 5 })
    return v && !(v instanceof FormulaError) ? NAMES[i] : ''
  }).join('')

describe('the cells a criterion finds', () => {
  test('of COUNTIF, SUMIF and COUNTIFS', () => {
    for (const [criterion, found] of FOUND)
      for (const formula of ['COUNTIF(A2,B2)', 'SUMIF(A2,B2,C2)', 'COUNTIFS(A2,B2,A1,"k")']) expect([criterion, which(formula, criterion)]).toEqual([criterion, letters(found)])
  })
  test('of the database functions', () => {
    // (the 1 in C2 makes a record of an empty cell too)
    for (const [criterion, found, own = found] of FOUND) expect([criterion, which('DCOUNT(A1:C2,,B1:B2)', criterion)]).toEqual([criterion, letters(own)])
  })
  test('of MATCH, XMATCH and SEARCH', () => {
    for (const [criterion, , , match, search] of FOUND) {
      if (match === undefined) continue
      expect([criterion, which('MATCH(B2,A2:A2,0)', criterion)]).toEqual([criterion, letters(match)])
      expect([criterion, which('XMATCH(B2,A2:A2,2)', criterion)]).toEqual([criterion, letters(match)])
      expect([criterion, which('SEARCH(B2,A2)', criterion)]).toEqual([criterion, letters(search!)])
    }
  })
  test('of a whole column asked many times, and after a cell of it changes', async () => {
    const asked = FOUND.filter(([criterion]) => typeof criterion === 'string')
    const cell = (v: Value): CellSpec | null => (v === '' ? { f: '""' } : v instanceof FormulaError ? { f: v === NA ? 'NA()' : '1/0' } : v)
    const grid = asked.map(([criterion], i): (CellSpec | null)[] => [cell(CELLS[i] ?? null), null, criterion as string, { f: `COUNTIF(A$1:A$60,C${i + 1})` }, { f: `COUNTIF($A:$A,C${i + 1})` }])
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }] }))
    const expectCounts = async (more: (criterion: string) => number) => {
      for (const [i, [criterion, found]] of asked.entries()) {
        // (the cells below the last one are empty, as Q is)
        const count = letters(found).length + more(criterion as string)
        const below = letters(found).includes('Q') ? 1 : 0
        expect([criterion, await o.shown(0, i, 3)]).toEqual([criterion, String(count + below * (60 - CELLS.length))])
        expect([criterion, await o.shown(0, i, 4)]).toEqual([criterion, String(count + below * (1048576 - CELLS.length))])
      }
    }
    await o.shown(0, 0, 3)
    await expectCounts(() => 0)
    // D1 becomes a text that equals two others only for the order of texts
    await o.set(0, 'A2', "'caf\u00e9")
    const was = (criterion: string) => +letters(FOUND.find((f) => f[0] === criterion)![1]).includes('B')
    const now = (criterion: string) => +letters(FOUND.find((f) => f[0] === criterion)![1]).includes('U')
    await expectCounts((criterion) => now(criterion) - was(criterion))
  })
})

describe('texts with accents in a range that grows', () => {
  /** `COUNTIF(A$1:H1,A1)` down `n` rows, a different text in each cell; with the comparisons of texts it takes */
  async function grown(n: number, text: (i: number) => string) {
    const grid = Array.from({ length: n }, (_, r): CellSpec[] => [...Array.from({ length: 8 }, (_, c) => text(r * 8 + c)), { f: `COUNTIF(A$1:H${r + 1},"${text(r * 4)}")` }])
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }] }))
    const before = work.compared
    await o.set(0, 'A1', text(0) + 'x')
    expect([await o.shown(0, 0, 8), await o.shown(0, 1, 8), await o.shown(0, n - 1, 8)]).toEqual(['0', '1', '1'])
    return work.compared - before
  }
  const letters = 'aăâeêoôơuưáàảãạ'
  const word = (i: number) => [...String(i * 7919 + 1e6)].map((d) => letters[+d]).join('')
  test('are found as plain ones are, without comparing them', async () => {
    expect(await grown(600, word)).toBe(0)
  })
  test('those that need comparing are not put in order again for each formula', async () => {
    // (letters and accents apart: about 13 comparisons to a text find its place among 5,000)
    expect(await grown(600, (i) => word(i).normalize('NFD'))).toBeLessThan(600 * 8 * 40)
  })
  test('are found from the row they come in on, however they are written', async () => {
    const n = 200
    // (each row brings two texts more, and asks for one of its own, in the other of its two spellings)
    const grid = Array.from({ length: n }, (_, r): CellSpec[] => [word(2 * r).normalize('NFD'), word(2 * r + 1).normalize('NFC'), { f: `COUNTIF(A$1:B${r + 1},"${word(2 * r + (r % 2)).normalize(r % 2 ? 'NFD' : 'NFC')}")` }])
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }] }))
    await o.set(0, 'E1', '1')
    await o.set(0, 'A1', word(0))
    const counts = await Promise.all(grid.map((_, r) => o.shown(0, r, 2)))
    expect(counts.filter((x) => x !== '1')).toEqual([])
  })
  test('the letters that need no comparing are equal only when they are one letter', () => {
    const all = Array.from({ length: 0x3000 }, (_, i) => String.fromCharCode(i)).filter(latin)
    expect(all.length).toBe(372)
    const wrong: string[] = []
    for (const a of all) {
      if (compareText(a, '') === 0) wrong.push(a)
      for (const b of all) if ((compareText(a, b) === 0) !== (fold(a) === fold(b))) wrong.push(a + b)
    }
    const ascii = all.filter((c) => c < '\x7f')
    for (const a of all) for (const b of ascii) for (const c of ascii) if (compareText(a, b + c) === 0) wrong.push(`${a} ${b}${c}`)
    expect(wrong).toEqual([])
  })
})

test('full-width letters and spaces are the plain ones beside a wildcard too, a full-width star is none', () => {
  const texts = ['Apple', 'APPLE', '\uff21pple', '\uff41\uff0a', 'xyz', 'a b', 'a\u3000b', 'a\u00a0b']
  const provider = { value: (_: unknown, r: number, c: number) => (c ? null : (texts[r] ?? null)) }
  const found = (pattern: string) => evaluateFormula(`COUNTIF(A1:A8,"${pattern}")`, { provider, r: 9, c: 9 })
  expect(['\uff21*', '\uff41p*', '\uff0a', 'a?b', 'a\u3000*', '*\u3000b', '\uff1f*', '\uff21??le'].map((p) => [p, found(p)])).toEqual([['\uff21*', 7], ['\uff41p*', 3], ['\uff0a', 0], ['a?b', 3], ['a\u3000*', 3], ['*\u3000b', 3], ['\uff1f*', 0], ['\uff21??le', 3]])
})

test('SEARCH from past the end finds nothing, FIND the empty text there', () => {
  const on = (formula: string) => evaluateFormula(formula, { provider: { value: () => null }, r: 0, c: 0 })
  for (const formula of ['SEARCH("","")', 'SEARCH("*","")', 'SEARCH("~","")', 'SEARCH("",A9)', 'SEARCH("","abc",4)', 'SEARCH("*","abc",4)']) expect([formula, on(formula)]).toEqual([formula, new FormulaError('#VALUE!')])
  expect(['SEARCH("","abc",3)', 'SEARCH("*","abc",3)', 'FIND("","")', 'FIND("","abc",4)'].map(on)).toEqual([3, 3, 1, 4])
})
