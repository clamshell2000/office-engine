/** Empty cells in QUERY: no comparison finds them, and what is empty in its result is an empty cell, not a 0 (#1359). */
import { expect, test } from 'bun:test'
import { at, book, openBook, rows } from './xlsx-builder'

const staff = () =>
  book({
    sheets: [
      {
        name: 'S',
        rows: rows([
          ['Name', 'Team', 'Pay'],
          ['Ann', 'KT', 1000],
          ['Bob', 'NS', 900],
          ['Cid', null, 400],
          ['Dee', 'NS', 850],
          ['Eve', 'KT', null],
        ]),
      },
    ],
  })
type Opened = Awaited<ReturnType<typeof openBook>>
const grid = (o: Opened, from: string, h: number, w: number) =>
  Promise.all(Array.from({ length: h }, (_, i) => Promise.all(Array.from({ length: w }, (_, j) => o.shown(0, at(from).r + i, at(from).c + j)))))
const query = async (o: Opened, text: string, h: number, w: number, headers = 1) => {
  await o.set(0, 'H1', `=QUERY(A1:C6,"${text}",${headers})`)
  return grid(o, 'H1', h, w)
}

test('no comparison finds an empty cell, only `is null` does', async () => {
  const o = await openBook(await staff())
  expect(await query(o, "select B, sum(C) where B<>'' group by B", 4, 2)).toEqual([['Team', 'sum Pay'], ['KT', '1000'], ['NS', '1750'], ['', '']])
  expect(await query(o, "select A where B<>'KT'", 4, 1)).toEqual([['Name'], ['Bob'], ['Dee'], ['']])
  expect(await query(o, 'select A where C != 900', 5, 1)).toEqual([['Name'], ['Ann'], ['Cid'], ['Dee'], ['']])
  expect(await query(o, "select A where B<>'KT' or B is null", 5, 1)).toEqual([['Name'], ['Bob'], ['Cid'], ['Dee'], ['']])
  // two empty cells are not equal either
  await o.set(0, 'C4', '')
  expect(await query(o, 'select A where B = C or B <> C', 6, 1)).toEqual([['Name'], ['Ann'], ['Bob'], ['Dee'], [''], ['']])
  expect(await query(o, 'select A where B is null and C is null', 3, 1)).toEqual([['Name'], ['Cid'], ['']])
})

test('an empty value of the result is an empty cell', async () => {
  const o = await openBook(await staff())
  const all = [['Name', 'Team', 'Pay'], ['Ann', 'KT', '1000'], ['Bob', 'NS', '900'], ['Cid', '', '400'], ['Dee', 'NS', '850'], ['Eve', 'KT', '']]
  expect(await query(o, 'select A, B, C', 6, 3)).toEqual(all)
  for (const [f, is] of [['=ISBLANK(I4)', 'TRUE'], ['=COUNTA(I1:I6)', '5'], ['=I4&"x"', 'x'], ['=J6+1', '1'], ['=AVERAGE(J2:J6)', '787.5'], ['=COUNTBLANK(H1#)', '2']]) {
    await o.set(0, 'M1', f)
    expect([f, await o.shown(0, 0, 12)]).toEqual([f, is])
  }
  // the cell follows its source, and goes with the formula
  await o.set(0, 'B4', 'PX')
  expect(await o.shown(0, 3, 8)).toBe('PX')
  await o.engine.call('xlsx.undo', [])
  expect(await grid(o, 'H1', 6, 3)).toEqual(all)
  // saved as a cell with nothing in it, and so read again
  const saved = await o.save()
  expect(await saved.text('xl/worksheets/sheet1.xml')).not.toMatch(/<c r="(I4|J6)"[^>]*>.*?<v>0<\/v>/)
  const again = await openBook(saved.blob)
  expect(await grid(again, 'H1', 6, 3)).toEqual(all)
  await again.set(0, 'C6', '7')
  expect((await grid(again, 'H1', 6, 3))[5]).toEqual(['Eve', 'KT', '7'])
  await o.set(0, 'H1', '')
  expect(await grid(o, 'H1', 6, 3)).toEqual(Array(6).fill(['', '', '']))
})

test('a query that gives one empty value, as an array formula, and in other functions', async () => {
  const o = await openBook(await staff())
  // (the first cell is the formula itself: it computes with 0, as an empty cell)
  expect(await query(o, "select B where A = 'Cid'", 1, 1, 0)).toEqual([['']])
  await o.set(0, 'M1', '=H1+1')
  expect(await o.shown(0, 0, 12)).toBe('1')
  const saved = await openBook((await o.save()).blob)
  expect([await saved.shown(0, 0, 7), await saved.shown(0, 0, 12)]).toEqual(['', '1'])
  // the sum of nothing is nothing
  expect(await query(o, "select sum(C) where A = 'Eve' label sum(C) ''", 1, 1)).toEqual([['']])
  await o.set(0, 'M1', '=SUM(QUERY(A1:C6,"select C",1))')
  expect(await o.shown(0, 0, 12)).toBe('3150')
  // other functions give 0 for an empty cell, as in Excel
  await o.set(0, 'H1', '=FILTER(B1:B6,A1:A6="Cid")')
  expect(await o.shown(0, 0, 7)).toBe('0')
})

test('it stays empty through what the formula does with it', async () => {
  const o = await openBook(await staff())
  // (an error makes IFERROR a new array of what it is given)
  await o.set(0, 'C2', '=1/0')
  const at4 = async (f: string) => {
    await o.set(0, 'H1', f)
    return (await grid(o, 'H1', 6, 2)).find((row) => row[0] === 'Cid')
  }
  const q = 'QUERY(A1:C6,"select A,B",1)'
  for (const f of [q, `IFERROR(${q},"")`, `IFERROR(QUERY(A1:C6,"select A,B,C",1),"e")`, `IFNA(${q},"")`, `SORT(${q},1,TRUE)`, `VSTACK(${q})`, `HSTACK(${q})`, `TAKE(${q},5)`, `FILTER(${q},{1;1;1;1;1;1})`, `CHOOSECOLS(${q},1,2)`, `UNIQUE(${q})`, `LET(x,${q},x)`, `ARRAYFORMULA(${q})`, `IF({1},${q})`]) expect([f, await at4('=' + f)]).toEqual([f, ['Cid', '']])
  await o.set(0, 'H1', '=TRANSPOSE(QUERY(A1:C6,"select B,A",1))')
  expect(await o.shown(0, 0, 10)).toBe('')
  await o.set(0, 'H1', `=INDEX(${q},4,2)`)
  expect(await grid(o, 'H1', 1, 1)).toEqual([['']])
  // an arithmetic takes it as 0, as an empty cell, and a formula without a query gives 0 for one
  await o.set(0, 'H1', `=INDEX(${q},4,2)+0`)
  expect(await grid(o, 'H1', 1, 1)).toEqual([['0']])
  await o.set(0, 'H1', '=IFERROR(SORT(A2:B6,1),"")')
  expect((await grid(o, 'H1', 3, 2))[2]).toEqual(['Cid', '0'])
})

test('a text in a column of numbers is an empty cell of the result (#1358)', async () => {
  const o = await openBook(await staff())
  await o.set(0, 'C4', 'n/a')
  expect(await query(o, 'select A, C', 6, 2)).toEqual([['Name', 'Pay'], ['Ann', '1000'], ['Bob', '900'], ['Cid', ''], ['Dee', '850'], ['Eve', '']])
  expect(await query(o, 'select B, sum(C) where B is not null group by B', 4, 2)).toEqual([['Team', 'sum Pay'], ['KT', '1000'], ['NS', '1750'], ['', '']])
  expect(await query(o, 'select A where C <> 900', 4, 1)).toEqual([['Name'], ['Ann'], ['Dee'], ['']])
  // (the cell itself is as it was typed)
  expect(await o.shown(0, 3, 2)).toBe('n/a')
})
