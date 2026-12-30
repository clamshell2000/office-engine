import { expect, test } from 'bun:test'
import { ERR } from '../src/core/xlsx/formula/types'
import { evaluateDynamic, parseFormula, type EvalContext } from '../src/core/xlsx/formula'
import type { Value } from '../src/core/xlsx/formula/types'
import { book, openBook, rows } from './xlsx-builder'

/** the sheet a formula is computed on, from A1 */
function on(grid: Value[][]) {
  const provider = {
    value: (_: string | undefined, r: number, c: number) => grid[r]?.[c] ?? null,
    bounds: () => ({ rows: grid.length, cols: grid[0].length }),
    hasSheet: () => true,
    sheetNames: () => ['Data'],
  }
  return (f: string) => evaluateDynamic(parseFormula(f), { provider, sheet: 'Data', row: 20, col: 20 } as unknown as EvalContext).map((row) => row.map((v) => (v as { code?: string } | null)?.code ?? v))
}

const TEAMS = [['Team', 'Score', '', '', ''], ['North', 10], ['South', 8], ['North', null], ['North', 20], ['South', 14], ['South', null], ['North', null], ['North', 30]]
const FORMULAS = ['AVERAGE(IF(A2:A9="North",B2:B9))', 'MEDIAN(IF(A2:A9="North",B2:B9))', 'AVERAGE(IFERROR(B2:B9,0))', 'COUNTA(FILTER(B2:B9,A2:A9="North"))']

test('an empty cell that goes through IF or IFERROR is 0, and COUNTA counts what FILTER gives, after an edit too', async () => {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows(TEAMS as never) }] }))
  for (const [i, f] of FORMULAS.entries()) await o.set(0, `E${i + 2}`, '=' + f)
  const shown = () => Promise.all(FORMULAS.map((_, i) => o.shown(0, i + 1, 4)))
  expect(await shown()).toEqual(['12', '10', '10.25', '5'])
  await o.set(0, 'B2', '11')
  expect(await shown()).toEqual(['12.2', '11', '10.375', '5'])
})

test('what Excel gives for an empty cell (first) and an error in an array', () => {
  // (recorded in Excel 2024, build 20527)
  const at = on([[null], [ERR.NA]])
  for (const [f, want] of [
    ['COUNTA(A1:A2)', 1],
    ['COUNTA(IF(TRUE,A1:A2))', 1],
    ['COUNTA(IF({1;1;1},A1:A2))', 3],
    ['SUM(--ISBLANK(IF({1;1;1},A1:A2)))', 0],
    ['ARRAYTOTEXT(TOROW(IF({1;1;1},A1:A2),1),1)', '{0,#N/A,#N/A}'],
    ['ARRAYTOTEXT(TOROW(IFERROR(A1:A2,0),1),1)', '{0,0}'],
    ['SUM(--(IFERROR(A1:A2,0)=""))', 0],
    ['COUNTA(SORT(A1:A2))', 2],
    ['SUM(--ISBLANK(SORT(A1:A2)))', 1],
    ['COUNTA(VSTACK(A1:A2))', 2],
    ['COUNTA(HSTACK(A1:A2))', 2],
    ['COUNTA(UNIQUE(A1:A2))', 2],
    ['COUNTA(TOCOL(A1:A2))', 2],
    ['COUNTA(TOCOL(A1:A2,1))', 1],
    ['COUNTA(EXPAND(A1:A2,3))', 3],
    ['COUNTA(TRANSPOSE(TRANSPOSE(A1:A2)))', 2],
    ['COUNTA(MAP(A1:A2,LAMBDA(v,v)))', 2],
    ['COUNTA(INDEX(A1:A2,{1;2;3}))', 3],
    // (these give cells, not an array)
    ['COUNTA(INDEX(A1:A2,0,1))', 1],
    ['COUNTA(TAKE(A1:A2,3))', 1],
    ['COUNTA(DROP(A1:A2,0))', 1],
    ['COUNTA(LET(v,A1:A2,v))', 1],
    ['COUNTA(CHOOSE(1,A1:A2))', 1],
    // (an empty cell and an empty text are two values)
    ['ROWS(UNIQUE(VSTACK(A1:A2,"")))', 3],
  ] as const) expect([f, at(f)[0][0]]).toEqual([f, want])
})

test('the other functions that choose an argument for each element, and what is made of them', () => {
  const at = on([['a', 1, 5], ['a', null, null], ['b', 'x', null], [null, null, ''], ['a', 4, 0]])
  expect(at('IFNA(B1:B5,"e")=""').flat()).toEqual([false, false, false, false, false])
  expect(at('SWITCH(A1:A5,"a",B1:B5,"n")&"z"').flat()).toEqual(['1z', '0z', 'nz', 'nz', '4z'])
  expect(at('IFS(A1:A5="a",B1:B5,TRUE,"n")&"z"').flat()).toEqual(['1z', '0z', 'nz', 'nz', '4z'])
  expect(at('CHOOSE({1,2},A1:A5,B1:B5)&"z"')).toEqual([['az', '1z'], ['az', '0z'], ['bz', 'xz'], ['0z', '0z'], ['az', '4z']])
  expect(at('MATCH(0,IF(A1:A5="a",B1:B5),0)')).toEqual([[2]])
  expect(at('CONCAT(IF(A1:A5="a",B1:B5,"-"))')).toEqual([['10--4']])
  expect(at('ROUND(STDEV.S(IF(A1:A5="a",B1:B5)),3)')).toEqual([[2.082]])
  expect(at('UNIQUE(C1:C5)').flat()).toEqual([5, 0, '', 0])
})

test('ranges, groups and results of a query count no empty cell, and an IFERROR with nothing to do does nothing', () => {
  const at = on([['a', 1, 5], ['a', null, null], ['b', 'x', null], [null, null, ''], ['a', 4, 0]])
  expect(at('BYROW(A1:C5,LAMBDA(r,COUNTA(r)))').flat()).toEqual([3, 1, 2, 1, 3])
  expect(at('GROUPBY(A1:A3,B1:B3,COUNTA)')).toEqual([['a', 1], ['b', 1], ['Total', 2]])
  expect(at('ROWS(GROUPBY(C2:C5,C2:C5,COUNT,0,0))')).toEqual([[2]])
  expect(at('COUNTA(QUERY(A1:B5,"select A",0))')).toEqual([[4]])
  // (more rows than are read: still the range)
  expect(at('ROWS(IFERROR(B:B,0))')).toEqual([[1048576]])
  // (no error: the other value has no part in the result, its shape either)
  expect(at('ROWS(IFERROR(B1:B2,A1:A5))')).toEqual([[2]])
  // (values, not a reference: with an empty cell in it, an error, or neither)
  for (const f of ['ROW(IFERROR(C1:C2,0))', 'ROW(IFERROR(C4:C5,0))', 'SUBTOTAL(3,IFERROR(C1:C2,0))', 'SUBTOTAL(3,IFERROR(C4:C5,0))']) expect([f, at(f)]).toEqual([f, [['#VALUE!']]])
})

test('an empty cell a query gives stays empty in what is around it, in IFERROR and IF too', () => {
  const at = on([['a', 1, 5], ['a', null, null], ['b', ERR.NA, 2], ['b', 3, null]])
  const q = 'QUERY(A1:C4,"select A, B, C",0)'
  // (as the cells get it: empty, not 0; with an error in the data and without)
  const rest = [['a', 1, 5], ['a', null, null]]
  expect(at(`IFERROR(${q},"e")`)).toEqual([...rest, ['b', 'e', 2], ['b', 3, null]])
  expect(at('IFERROR(QUERY(A1:C2,"select A, B, C",0),"e")')).toEqual(rest)
  expect(at(`IFNA(${q},"e")`)).toEqual([...rest, ['b', 'e', 2], ['b', 3, null]])
  expect(at(`IF({TRUE;TRUE},QUERY(A1:C2,"select A, B, C",0))`)).toEqual(rest)
  expect(at('COUNTA(SORT(QUERY(A1:C2,"select A, B, C",0)))')).toEqual([[4]])
  expect(at('COUNTA(UNIQUE(QUERY(A1:C2,"select A, B, C",0)))')).toEqual([[4]])
  expect(at('SUM(BYROW(QUERY(A1:C2,"select A, B, C",0),LAMBDA(r,COUNTA(r))))')).toEqual([[4]])
  expect(at('AVERAGE(IFERROR(QUERY(A1:C4,"select C",0),0))')).toEqual([[3.5]])
})
