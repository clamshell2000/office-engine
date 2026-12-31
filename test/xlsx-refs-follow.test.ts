/** what reads cells follows them: cut and pasted over, taken into a table, merged, filled, deleted (#1585, #1708, #1531, #1586, #1710, #1712) */
import { expect, test } from 'bun:test'
import { at, book, openBook, rows, type BookSpec, type Opened } from './xlsx-builder'

const open = async (spec: BookSpec) => openBook(await book(spec))
const shown = (o: Opened, refs: string, sheet = 0) => Promise.all(refs.split(' ').map((x) => o.shown(sheet, at(x).r, at(x).c)))

test('functions of a cell that was deleted show #REF!, and Undo brings their values back', async () => {
  const fs = ['ROW(A9)', 'COLUMN(A9)', 'COUNTBLANK(A9:A9)', 'CELL("row",A9)', 'ROWS(A9:A9)', 'SHEETS(A9)', 'ISFORMULA(A9)']
  const o = await open({ sheets: [{ name: 'S', rows: rows(fs.map((f) => [{ f, v: 0 }])) }] })
  await o.set(0, 'A9', '5')
  await o.engine.call('xlsx.sheetOp', [0, { op: 'deleteRows', at: 8, n: 1 }])
  const refs = fs.map((_, i) => `A${i + 1}`).join(' ')
  expect(await shown(o, refs)).toEqual(fs.map(() => '#REF!'))
  await o.engine.call('xlsx.undo', [])
  expect(await shown(o, refs)).toEqual(['9', '1', '0', '9', '1', '1', 'FALSE'])
})
