/** Sort puts an empty text, as of the formula `=""`, among the texts; only cells that hold nothing go last (#1714) */
import { expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { BlockOut } from '../src/core/xlsx/types'
import { book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

type List = (CellSpec | null)[]
/** the values in column A, what they are in column B */
const make = (list: List) => book({ sheets: [{ name: 'S', rows: rows([['Value', 'What it is'], ...list.map((v, i) => [v, `r${i + 1}`])]) }] })
const sort = (n: number, desc = false, col = 0) => ({ op: 'sort', range: { r0: 1, c0: 0, r1: n, c1: 1 }, col, desc })
/** column B, top down: which row is where */
const names = async (o: Opened, n: number) => (await Promise.all(Array.from({ length: n }, (_, i) => o.shown(0, i + 1, 1)))).join(' ')
const sorted = async (list: List, desc = false) => {
  const o = await openBook(await make(list))
  await o.engine.call('xlsx.sheetOp', [0, sort(list.length, desc)])
  return names(o, list.length)
}
/** a formula with the empty text saved as its result */
const NONE: CellSpec = { f: '""', v: '' }

test('the list of the issue: 1, 3, "", a, b; the other way round b, a, "", 3, 1', async () => {
  const list: List = ['b', NONE, 3, 'a', 1]
  expect(await sorted(list)).toBe('r5 r3 r2 r4 r1')
  expect(await sorted(list, true)).toBe('r1 r4 r2 r3 r5')
})

test('cells that hold nothing stay last in both directions, below the empty texts', async () => {
  const list: List = [null, 'b', NONE, true, null, 2, NONE, { f: '1/0' }]
  expect(await sorted(list)).toBe('r6 r3 r7 r2 r4 r8 r1 r5')
  expect(await sorted(list, true)).toBe('r8 r4 r2 r3 r7 r6 r1 r5')
})

test('a formula typed, one the file has no result of, an apostrophe alone, an empty text of the file: all empty texts', async () => {
  const o = await openBook(await make(['b', null, { f: 'IF(1=1,"","x")' }, null, { s: 0, v: '' }, 7]))
  await o.set(0, 'A3', '=""')
  await o.set(0, 'A5', "'")
  await o.engine.call('xlsx.sheetOp', [0, sort(6)])
  expect(await names(o, 6)).toBe('r6 r2 r3 r4 r5 r1')
  // emptied again, it holds nothing
  await o.set(0, 'A3', '')
  await o.engine.call('xlsx.sheetOp', [0, sort(6)])
  expect((await names(o, 6)).split(' ').pop()).toBe('r2')
})

test('the formula goes with its row; Undo, Redo, and the saved file', async () => {
  const o = await openBook(await make(['b', NONE, 3, 'a', 1]))
  await o.engine.call('xlsx.sheetOp', [0, sort(5)])
  const formulas = async () => [...(await (await o.save()).text('xl/worksheets/sheet1.xml')).matchAll(/<c r="(\w+)"[^>]*><f>/g)].map((m) => m[1])
  expect(await formulas()).toEqual(['A4'])
  await o.engine.call('xlsx.undo', [] as never)
  expect([await names(o, 5), ...(await formulas())]).toEqual(['r1 r2 r3 r4 r5', 'A3'])
  await o.engine.call('xlsx.redo', [] as never)
  expect([await names(o, 5), ...(await formulas())]).toEqual(['r5 r3 r2 r4 r1', 'A4'])
})

test('in the order of SORT, which works on the same values', async () => {
  const list: List = ['b', NONE, 3, null, 'a', 1]
  const o = await openBook(await make(list))
  await o.set(0, 'D2', '=INDEX(SORT(A2:B7),SEQUENCE(6),2)')
  await o.engine.call('xlsx.sheetOp', [0, sort(6)])
  expect(await names(o, 6)).toBe('r6 r3 r2 r5 r1 r4')
  const fresh = await openBook(await make(list))
  await fresh.set(0, 'D2', '=INDEX(SORT(A2:B7),SEQUENCE(6),2)')
  expect((await Promise.all([1, 2, 3, 4, 5, 6].map((r) => fresh.shown(0, r, 3)))).join(' ')).toBe('r6 r3 r2 r5 r1 r4')
})

test('an empty field of a CSV file holds nothing: last', async () => {
  const client = await DocumentClient.open(new Blob(['n,w\nb,1\n,2\n"",3\na,4\n5,5\n']), { worker: false, name: 'list.csv' } as never)
  await client.call('xlsx.load', 0)
  await Bun.sleep(20)
  await client.call('xlsx.sheetOp', 0, sort(5) as never)
  const b = (await client.call('xlsx.block', 0, 0, 10)) as BlockOut
  expect(b.rows.slice(1).map((r) => r.cells.at(-1)![1])).toEqual(['5', '4', '1', '2', '3'])
  client.destroy()
})

test('in a room, a row put in among the ones being sorted: both copies sort it again, in this order', async () => {
  const file = await make(['b', NONE, 3, null, 'a', 1])
  const hub = new CollabHub()
  const join = async (name: string) => {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    await Bun.sleep(30)
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 5), room: 'empty', user: { name } }) }
  }
  const all = [await join('Ann'), await join('Bo')]
  const settle = async () => {
    for (let i = 0; i < 500; i++) {
      await Bun.sleep(10)
      await Promise.all(all.map((x) => x.collab.session.idle()))
      if (all.every((x) => x.collab.pending === 0 && x.collab.status === 'live') && all[0].collab.session.rev === all[1].collab.session.rev) return
    }
    throw new Error('did not settle')
  }
  await settle()
  const [a, b] = all
  await Promise.all([a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 3, n: 1 }), b.client.call('xlsx.sheetOp', 0, sort(6) as never)])
  await settle()
  for (const { client } of all) expect((await names(await openBook((await client.call('save')) as Blob), 7)).replace(/ +/g, ' ')).toBe('r6 r3 r2 r5 r1 r4')
  for (const { client, collab } of all) {
    collab.close()
    client.destroy()
  }
})
