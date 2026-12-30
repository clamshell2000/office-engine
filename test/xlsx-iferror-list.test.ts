import { expect, test } from 'bun:test'
import { at, book, openBook, rows } from './xlsx-builder'

test('a list whose source is an IFERROR around a range keeps its cells, and holds what is typed to them (#1239)', async () => {
  const names = '<definedName name="Items">IFERROR(OFFSET(S!$A$1,0,0,3,1),"")</definedName>'
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['Apple', 'A1:A3'], ['Pear', ''], ['Plum', '']]) }], names }))
  for (const [i, source] of ['=IFERROR(INDIRECT($B$1),"")', '=Items', '=IFERROR(A1:A3,"")'].entries()) {
    const ref = `D${i + 2}`
    const { r, c } = at(ref)
    await o.engine.call('xlsx.sheetOp', [0, { op: 'validate', range: { r0: r, c0: c, r1: r, c1: c }, rule: { source } }])
    expect([source, ((await o.engine.call('xlsx.listValues', [0, r, c])) as any).values]).toEqual([source, ['Apple', 'Pear', 'Plum']])
    await expect(o.engine.call('xlsx.set', [0, [{ r, c, input: 'Kiwi' }], { validate: true }])).rejects.toThrow()
  }
})
