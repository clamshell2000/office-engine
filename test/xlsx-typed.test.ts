/** #1221: what is typed and not entered holds addresses as a cell's formula does */
import { describe, expect, test } from 'bun:test'
import { textFollows } from '../src/collab/xlsx-typed'
import type { XOp } from '../src/collab/xlsx-ops'
import { followTyped, formulaContext } from '../src/core/xlsx/formula/assist'
import { shiftFormula } from '../src/core/xlsx/formula'

const inserted = (f: string) => shiftFormula(f, { sheet: 'S', formulaSheet: 'S', axis: 'row', at: 0, delta: 1 })
/** `|` is the caret */
const typed = (text: string, rewrite = inserted) => {
  const at = text.indexOf('|')
  const x = followTyped(text.replace('|', ''), rewrite, at < 0 ? [] : [at])
  return at < 0 ? x.text : x.text.slice(0, x.at[0]) + '|' + x.text.slice(x.at[0])
}

describe('a formula being typed follows what moved', () => {
  test('finished or not, the caret at the same letters', () => {
    expect(typed('SUM(C2:C9')).toBe('SUM(C3:C10')
    expect(typed('C3*|')).toBe('C4*|')
    expect(typed('IF(A1>"x|')).toBe('IF(A2>"x|')
    expect(typed('C9|+1')).toBe('C10|+1')
    expect(typed('A1+|B2')).toBe('A2+|B3')
    expect(typed('SUM(|A1)')).toBe('SUM(|A2)')
    expect(typed('C|9')).toBe('C|10')
    expect(typed('')).toBe('')
    expect(typed('SUM(')).toBe('SUM(')
  })

  test('a sheet name with nothing behind it: the rest of the formula is still read', () => {
    expect(formulaContext('=SUM(A1,Sheet1!', 15).refs.map((r) => r.text)).toEqual(['A1'])
  })

  const op = (o: object) => o as XOp
  const sheets = [{ path: 'one', name: 'S' }, { path: 'two', name: 'T' }]
  const res = { sheet: 0, range: { r0: 0, c0: 0, r1: 0, c1: 0 } }

  test('a sheet renamed or deleted, rows deleted', () => {
    const renamed = textFollows(op({ t: 'book', id: '1', op: { op: 'rename', path: 'two', name: 'New' }, did: { name: 'T', to: 'New' } }), res, sheets)!
    expect(renamed.text('T!A1+A1', 'one')).toBe('New!A1+A1')
    expect(followTyped('1+T!', (g) => renamed.text(g, 'one')).text).toBe('1+New!')
    const deleted = textFollows(op({ t: 'book', id: '1', op: { op: 'delete', path: 'two' }, did: { name: 'T', order: ['S', 'T'], tables: [] } }), res, sheets)!
    expect(deleted.text('T!A1+A1', 'one')).toBe('#REF!+A1')
    expect(deleted.cell('two', 0, 0)).toBeNull()
    const rows = textFollows(op({ t: 'sheet', id: '1', sheet: 'one', op: { op: 'deleteRows', at: 1, n: 1 }, did: { name: 'S' } }), res, sheets)!
    expect(rows.text('A3+B2', 'one')).toBe('A2+#REF!')
    expect(rows.text('S!A3+A3', 'two')).toBe('S!A2+A3')
    expect(rows.cell('one', 4, 2)).toEqual({ path: 'one', r: 3, c: 2 })
    expect(rows.cell('one', 1, 0)).toBeNull()
  })

  test('cells cut to another place, and a column of a table renamed', () => {
    const cut = textFollows(op({ t: 'sheet', id: '1', sheet: 'two', op: { op: 'paste' } }), { ...res, relocated: { kind: 'move', from: 'one', to: 'two', range: { r0: 0, c0: 0, r1: 1, c1: 0 }, dr: 2, dc: 1 } }, sheets)!
    expect(cut.text('SUM(A1:A2)', 'one')).toBe('SUM(T!B3:B4)')
    expect(cut.cell('one', 0, 0)).toEqual({ path: 'two', r: 2, c: 1 })
    const header = textFollows(op({ t: 'set', id: '1', sheet: 'one', cells: [] }), { ...res, renamed: [{ table: 'List', from: 'Qty', to: 'Count', sheet: 'one', area: { r0: 0, c0: 0, r1: 3, c1: 1 } }] }, sheets)!
    expect(header.text('SUM(List[Qty]', 'one')).toBe('SUM(List[Count]')
    expect(header.text('[@Qty]*2', 'one', { r: 1, c: 1 })).toBe('[@Count]*2')
  })

  test('an operation that moves nothing gives nothing to follow', () => {
    expect(textFollows(op({ t: 'set', id: '1', sheet: 'one', cells: [] }), res, sheets)).toBeUndefined()
  })
})
