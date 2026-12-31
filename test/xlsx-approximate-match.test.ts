/**
 * The approximate match of MATCH, VLOOKUP, HLOOKUP and LOOKUP searches by halves, as Excel does (#1692): a list that is
 * in order gives what it always gave, one that is not gives the cell the halves lead to.
 */
import { describe, expect, test } from 'bun:test'
import { compare } from '../src/core/xlsx/formula/values'
import { Cells, halves } from '../src/core/xlsx/formula/kept'
import { ERR, type Value } from '../src/core/xlsx/formula/types'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

const parts: CellSpec[][] = [['Bolt', 10], ['Nut', 20], ['Axle', 30], ['Gear', 40], ['Pipe', 50]]

/** the results of `formulas` beside the cells `data`: held by a file, then typed */
async function results(data: (CellSpec | null)[][], formulas: string[]): Promise<string[]> {
  const wide = Array.from({ length: Math.max(data.length, formulas.length) }, (_, i) => Array.from({ length: 9 }, (_, c) => data[i]?.[c] ?? null))
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(wide.map((r, i) => (formulas[i] ? [...r, { f: formulas[i] }] : r))) }] }))
  for (let i = 0; i < formulas.length; i++) await o.set(0, `L${i + 1}`, '=' + formulas[i])
  await o.set(0, 'N1', '1')
  const out: string[] = []
  for (let i = 0; i < formulas.length; i++) {
    out.push((await o.shown(0, i, 11)) ?? '')
    await o.set(0, `J${i + 1}`, '=' + formulas[i])
    expect(await o.shown(0, i, 9)).toBe(out[i])
  }
  return out
}

describe('approximate match', () => {
  test('a list in no order: the formulas of the report, with the results of Excel', async () => {
    const got = await results(parts, [
      'VLOOKUP("Lamp",$A$1:$B$5,2)',
      'VLOOKUP("Axle",$A$1:$B$5,2)',
      'VLOOKUP("Axle",$A$1:$B$5,2,FALSE)',
      'MATCH(5,{1,9,3,7,5,8})',
      'LOOKUP(5,{1,9,3,7,5,8},{"a","b","c","d","e","f"})',
      'MATCH("Mar",{"Jan","Feb","Mar","Apr"})',
      'HLOOKUP("Mar",{"Jan","Feb","Mar","Apr";1,2,3,4},2)',
      'LOOKUP("Lamp",$A$1:$B$5)',
    ])
    expect(got).toEqual(['40', '30', '30', '5', 'e', '3', '3', '40'])
  })

  // results of Excel, from the tests of ClosedXML
  const EXCEL: [formula: string, value: string][] = [
    ['MATCH(17,{14;5;3;5;11;12;11;13;13;4})', '10'],
    ['MATCH(12,{5;15;18;18;11;1;15;17})', '1'],
    ['MATCH(4,{10,3,FALSE,FALSE,FALSE})', '#N/A'],
    ['MATCH(8,{14;0;17;FALSE;8})', '#N/A'],
    ['MATCH(39,{25,38,38,38,40,41},1)', '4'],
    ['MATCH(25,{20,TRUE,FALSE,38,40},1)', '1'],
    ['MATCH(8,{FALSE;FALSE},1)', '#N/A'],
    ['MATCH(20,{25,38,40},1)', '#N/A'],
  ]
  test('lists in no order and of several types, as recorded from Excel', async () => {
    expect(await results([], EXCEL.map(([f]) => f))).toEqual(EXCEL.map(([, v]) => v))
  })

  test('data in order: the last of equal cells, headers and empty cells left out, whole columns', async () => {
    const data: (CellSpec | null)[][] = [['Points', 'Grade'], [0, 'F'], [50, 'D'], [50, 'C'], [null, null], [80, 'B'], [90, 'A']]
    const got = await results(data, ['VLOOKUP(50,A:B,2)', 'VLOOKUP(85,$A$2:$B$7,2)', 'MATCH(9.99E+307,A:A)', 'LOOKUP(79,A:A,B:B)', 'MATCH(-1,A:A)', 'MATCH("zz",A:A)', 'VLOOKUP(95,A1:B1000,2)'])
    expect(got).toEqual(['C', 'B', '7', 'C', '#N/A', '1', 'A'])
  })

  test('an empty cell looked for is found nowhere, beside an error neither, and is 0 to VLOOKUP', async () => {
    const data: (CellSpec | null)[][] = [[{ f: 'NA()' }, 'x'], [0, 'y'], [null, null], [3, 'z']]
    expect(await results(data, ['LOOKUP(H1,A1:A4,B1:B4)', 'LOOKUP(H1,A1:B4)', 'VLOOKUP(H1,A1:B4,2)'])).toEqual(['#N/A', '#N/A', 'y'])
    for (const list of [[ERR.NA, 1, null, 2], Array.from({ length: 40 }, (_, i) => (i % 3 ? i : i % 2 ? null : ERR.NA))])
      for (const x of [null, ERR.NA]) expect([halves(list, x, list.length), new Cells(list, 1).upTo(x, list.length)]).toEqual([-1, -1])
  })

  test('many formulas over one range give what each gives alone, and follow an edit', async () => {
    const grid = Array.from({ length: 40 }, (_, i): CellSpec[] => [(i * 17) % 41, i + 1, { f: `MATCH(${i},$A$1:$A$40)` }])
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(grid) }] }))
    for (const [ref, v] of [['A20', '3'], ['A21', '40'], ['A3', ''], ['A10', "'x"]]) {
      await o.set(0, ref, v)
      const list: Value[] = []
      for (let r = 0; r < 40; r++) {
        const t = (await o.shown(0, r, 0)) ?? ''
        list.push(t === '' ? null : t === 'x' ? t : Number(t))
      }
      for (let i = 0; i < 40; i++) expect(await o.shown(0, i, 2)).toBe(String(halves(list, i, 40) + 1 || '#N/A'))
    }
  })

  test('at random: in order the same as a walk from the top, and the kept search the same as the plain one', () => {
    let s = 1692
    const rnd = (n: number) => ((s = (s * 48271) % 2147483647), s % n)
    const words = ['a', 'B', 'b', 'Axle', 'é', 'z', '']
    for (let k = 0; k < Number(process.env.OE_ROUNDS ?? 3000); k++) {
      const text = !rnd(3)
      const one = (): Value => (text ? words[rnd(words.length)] : rnd(20))
      const sorted = Array.from({ length: 1 + rnd(50) }, one).sort((a, b) => compare(a, b))
      const x = one()
      expect(halves(sorted, x, sorted.length)).toBe(sorted.filter((v) => compare(v, x) <= 0).length - 1)
      const mixed = Array.from({ length: 1 + rnd(50) }, () => [one(), one(), null, !!rnd(2), 'q', 7][rnd(6)])
      const n = mixed.length + rnd(3) * 20
      expect(new Cells(mixed, 1).upTo(x, n)).toBe(halves(mixed, x, n))
    }
  })
})
