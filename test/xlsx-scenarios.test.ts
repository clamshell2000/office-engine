/** The cells of scenarios (*What-If Analysis*) follow rows and columns inserted and deleted (#1309) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { SheetOp } from '../src/core/xlsx/types'
import { book, openBook, rows, unzip, type Opened } from './xlsx-builder'

const DATA = rows([['Item', 'Qty'], ['Pens', 4], ['Paper', 2], ['Tape', 6], ['Glue', 3], ['Sum', { f: 'SUM(B2:B5)', v: 15 }]])
const input = (r: string, val = '1', more = '') => `<inputCells r="${r}"${more} val="${val}"/>`
const scenario = (name: string, cells: string[]) => `<scenario name="${name}" locked="1" count="${cells.length}" user="Ann">${cells.join('')}</scenario>`
const list = (at: string, ...of: string[]) => `<scenarios${at}>${of.join('')}</scenarios>`
const make = (scenarios: string) => book({ sheets: [{ name: 'Data', rows: DATA, tail: `<sheetProtection scenarios="1"/><protectedRanges><protectedRange sqref="B2:B3" name="x"/></protectedRanges>${scenarios}<pageMargins left="0.7" right="0.7" top="0.7" bottom="0.7" header="0.3" footer="0.3"/>` }, { name: 'Other', rows: DATA }] })
const op = (o: Opened, sheet: number, x: SheetOp) => o.engine.call('xlsx.sheetOp', [sheet, x] as never)
const saved = async (o: Opened, sheet = 1) => /<scenarios[\s\S]*<\/scenarios>/.exec(await (await o.save()).text(`xl/worksheets/sheet${sheet}.xml`))?.[0]

const BEST = scenario('Best', [input('B2', '80'), input('B3', '90', ' numFmtId="3"')])

describe('scenarios', () => {
  test('follow rows and columns inserted, also over several edits, and come back with Undo', async () => {
    const o = await openBook(await make(list(' current="0" show="0" sqref="B6"', BEST)))
    await op(o, 0, { op: 'insertRows', at: 1, n: 2 })
    expect(await saved(o)).toBe(list(' current="0" show="0" sqref="B8"', scenario('Best', [input('B4', '80'), input('B5', '90', ' numFmtId="3"')])))
    await op(o, 0, { op: 'insertCols', at: 0, n: 1 })
    await op(o, 0, { op: 'insertRows', at: 4, n: 1 })
    expect(await saved(o)).toBe(list(' current="0" show="0" sqref="C9"', scenario('Best', [input('C4', '80'), input('C6', '90', ' numFmtId="3"')])))
    for (let i = 0; i < 3; i++) await o.engine.call('xlsx.undo', [])
    expect(await saved(o)).toBe(list(' current="0" show="0" sqref="B6"', BEST))
    await o.engine.call('xlsx.redo', [])
    expect(await saved(o)).toContain('r="B4"')
    // (a file saved, opened and changed again)
    const again = await openBook((await o.save()).blob)
    await op(again, 0, { op: 'deleteRows', at: 1, n: 1 })
    expect(await saved(again)).toBe(list(' current="0" show="0" sqref="B7"', scenario('Best', [input('B3', '80'), input('B4', '90', ' numFmtId="3"')])))
  })

  test('lose the cells deleted, one left with none goes, and the current and the last shown stay the ones they were', async () => {
    const all = list(' current="2" show="1" sqref="B6 B3"', BEST, scenario('Low', [input('B3')]), scenario('High', [input('B3'), input('B5', '7')]))
    const o = await openBook(await make(all))
    await op(o, 0, { op: 'deleteRows', at: 2, n: 1 })
    // (Low, shown last, is gone: none was; High is the second now)
    expect(await saved(o)).toBe(list(' current="1" sqref="B5"', scenario('Best', [input('B2', '80')]), scenario('High', [input('B4', '7')])))
    await o.engine.call('xlsx.undo', [])
    expect(await saved(o)).toBe(all)
    await op(o, 0, { op: 'deleteCols', at: 1, n: 1 })
    expect(await saved(o)).toBeUndefined()
    await o.engine.call('xlsx.undo', [])
    expect(await saved(o)).toBe(all)
    // (its result cell alone: the list has none then, and stays)
    await op(o, 0, { op: 'deleteRows', at: 5, n: 1 })
    expect(await saved(o)).toBe(all.replace('B6 B3', 'B3'))
    await op(o, 0, { op: 'deleteRows', at: 0, n: 1 })
    expect(await saved(o)).toContain('current="2" show="1" sqref="B2"')
  })

  test('are left by rows of another sheet and by edits that move no rows or columns, and are taken by a duplicate as they are', async () => {
    const all = list(' current="0"', BEST)
    const o = await openBook(await make(all))
    await o.load(1)
    await op(o, 1, { op: 'insertRows', at: 0, n: 3 })
    await o.set(0, 'B2', '5')
    await op(o, 0, { op: 'sort', range: { r0: 1, c0: 0, r1: 4, c1: 1 }, col: 1, desc: true })
    await o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 0, name: 'Plan' }] as never)
    expect(await saved(o)).toBe(all)
    await op(o, 0, { op: 'insertRows', at: 1, n: 2 })
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }] as never)
    await op(o, 0, { op: 'insertRows', at: 1, n: 1 })
    expect(await saved(o)).toContain('r="B5"')
    expect(await saved(o, 3)).toContain('r="B4"')
  })
  test('are the same in every copy of a room, also when one inserts and another deletes rows at once', async () => {
    const hub = new CollabHub()
    const src = await make(list(' current="0" sqref="B6"', BEST))
    const join = async (name: string) => {
      const client = await DocumentClient.open(src, { worker: false })
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } }) }
    }
    const [ann, ben] = [await join('Ann'), await join('Ben')]
    const settled = async () => {
      for (let i = 0, still = 0; still < 5; i++) {
        if (i > 1000) throw new Error('the room did not settle')
        await new Promise((r) => setTimeout(r, 3))
        still = [ann, ben].every((x) => x.collab.status === 'live' && x.collab.pending === 0) && ann.collab.session.rev === ben.collab.session.rev ? still + 1 : 0
      }
      const [x, y] = await Promise.all([ann, ben].map(async (p) => /<scenarios[\s\S]*<\/scenarios>/.exec(await (await unzip((await p.client.call('save')) as Blob)).text('xl/worksheets/sheet1.xml'))?.[0]))
      expect(x).toBe(y!)
      expect(await ann.client.direct('collab.digest')).toBe(await ben.client.direct('collab.digest'))
      return x
    }
    await settled()
    await Promise.all([ann.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 2 }), ben.client.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 2, n: 1 })])
    expect(await settled()).toBe(list(' current="0" sqref="B7"', scenario('Best', [input('B4', '80')])))
    // (rows deleted in a room stay deleted; those inserted are taken back)
    await ann.client.call('xlsx.undo')
    expect(await settled()).toBe(list(' current="0" sqref="B5"', scenario('Best', [input('B2', '80')])))
    ann.collab.close()
    ben.collab.close()
  })
})
