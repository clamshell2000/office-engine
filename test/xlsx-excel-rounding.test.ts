/** what Excel makes of the last binary digits of a result (#1676): the values of the tables are those Excel gave */
import { describe, expect, test } from 'bun:test'
import { evaluateFormula, FormulaError, type Value } from '../src/core/xlsx/formula'
import { book, openBook, rows } from './xlsx-builder'

/** the value of a formula over the numbers of column A */
function calc(f: string, a: Value[] = []): Value {
  const provider = { value: (_: unknown, r: number, c: number) => (c === 0 ? (a[r] ?? null) : null), bounds: () => ({ rows: a.length, cols: 1 }), hasSheet: () => true }
  const v = evaluateFormula(f, { provider, r: 50, c: 5 })
  return v instanceof FormulaError ? v.code : v
}
const table = (cases: [string, Value][], a?: Value[]) => expect(cases.map(([f]) => [f, calc(f, a)])).toEqual(cases)

describe('the last + or - of a formula (#1676)', () => {
  test('a difference of long whole numbers is kept', () => {
    table([
      ['1000000000000000-999999999999999', 1],
      ['1E+15+1-1E+15', 1],
      ['2E+15+2-2E+15', 2],
      ['1E+15+3-(1E+15+2)', 1],
      ['999999999999999-999999999999998', 1],
      ['1E+14+1-1E+14', 1],
      ['4.1-4', 0.09999999999999964],
    ])
  })
  test('what is left is 0 from 50 powers of 2 below the first number on', () => {
    // steps of 2^-53 below 1, of 2^-52 below 1.5
    const below = (x: number, steps: number, step: number) => calc('A1-A2', [x, x - steps * step])
    expect([1, 2, 7, 8, 15].map((k) => below(1, k, 2 ** -53))).toEqual([0, 0, 0, 0, 0])
    expect(below(1, 16, 2 ** -53)).toBe(2 ** -49)
    expect([1, 3, 7].map((k) => below(1.5, k, 2 ** -52))).toEqual([0, 0, 0])
    expect(below(1.5, 8, 2 ** -52)).toBe(2 ** -49)
    // the first number counts, not the larger one
    expect(calc('A1-A2', [2 - 2 ** -49, 2])).toBe(-(2 ** -49))
    expect(calc('A1-A2', [2, 2 - 2 ** -49])).toBe(0)
  })
  test('only the last one, and not in parentheses', () => {
    table([
      ['0.5-0.4-0.1', 0],
      ['(0.5-0.4-0.1)', -2.7755575615628914e-17],
      ['(0.5-0.4)-0.1', 0],
      ['(0.5-0.4-0.1)*1', -2.7755575615628914e-17],
      ['IF(TRUE,0.5-0.4-0.1)', -2.7755575615628914e-17],
      ['SUM(0.5-0.4-0.1)', -2.7755575615628914e-17],
      ['LAMBDA(x,x-0.4-0.1)(0.5)', 0],
      ['LAMBDA(x,(x-0.4-0.1))(0.5)', -2.7755575615628914e-17],
    ])
  })
  test('the definition of a name ends as a formula does', async () => {
    const names = '<definedName name="Off">0.5-0.4-0.1</definedName><definedName name="Kept">(0.5-0.4-0.1)</definedName>'
    const o = await openBook(await book({ names, sheets: [{ name: 'S', rows: rows([[1]]) }] }))
    await o.set(0, 'B1', '=IF(Off=0,"zero","not")')
    await o.set(0, 'B2', '=IF(Kept*1E+20<-1,"kept","zero")')
    expect([await o.shown(0, 0, 1), await o.shown(0, 1, 1)]).toEqual(['zero', 'kept'])
  })
  test('a number is read to its 15th digit, zeros for the rest', () => {
    table([
      ['1000000000000001-1000000000000000', 0],
      ['1234567890123456', 1234567890123450],
      ['-1234567890123459', -1234567890123450],
      ['12345678901234567890', 1.23456789012345e19],
      ['0.00012345678901234567', 0.000123456789012345],
      ['1.00000000000000999E+20', 1e20],
      ['123456789012345678E-10', 12345678.9012345],
      ['SUM({1234567890123456})', 1234567890123450],
      ['"1234567890123456"+0', 1234567890123450],
      ['VALUE("0001234567890123456")', 1234567890123450],
      ['NUMBERVALUE("1000000000000009")', 1e15],
      ['0.1+0.2', 0.30000000000000004],
    ])
  })
})
