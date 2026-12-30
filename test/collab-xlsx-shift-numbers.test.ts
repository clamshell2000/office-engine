/** Rows or columns inserted or deleted without a whole number are refused, and a room's copies stay equal */
import { expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { book, openBook, rows } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const source = () => book({ sheets: [{ name: 'S', rows: rows([[1.234567, 2], [3, 4]]) }] })
const BAD = [{ op: 'insertRows', at: 0, count: 1 }, { op: 'deleteRows', at: 0 }, { op: 'insertCols', at: 0 }, { op: 'deleteCols', at: 0, n: 1.5 }, { op: 'insertRows', n: 1 }] as never[]

async function settle(cs: Collab[]) {
  for (let i = 0; i < 1000; i++) {
    await sleep(5)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

test('a workbook refuses them and keeps its cells', async () => {
  const o = await openBook(await source())
  for (const op of BAD) await expect(o.engine.call('xlsx.sheetOp', [0, op])).rejects.toThrow('whole numbers')
  expect(await o.shown(0, 1, 1)).toBe('4')
})

test('in a room nothing of them is shared, and what is formatted after one is the same in both copies', async () => {
  const hub = new CollabHub()
  const src = await source()
  const join = async (name: string) => {
    const client = await DocumentClient.open(src, { worker: false })
    await client.call('xlsx.load', 0)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'x', user: { name } })
    await settle([collab])
    return { client, collab }
  }
  const [a, b] = [await join('A'), await join('B')]
  const bad = a.client.call('xlsx.sheetOp', 0, BAD[0]).then(() => 'made', (e: Error) => e.message)
  await a.client.call('xlsx.format', 0, { r0: 1, c0: 0, r1: 1, c1: 1 }, { numFmt: '0.00' })
  expect(await bad).toContain('whole numbers')
  await settle([a.collab, b.collab])
  const formats = async (x: typeof a) => Promise.all([0, 1].map(async (r) => (await x.client.call('xlsx.formatOf', 0, { r0: r, c0: 0, r1: r, c1: 0 })).numFmt))
  expect(await formats(a)).toEqual(['General', '0.00'])
  expect(await formats(b)).toEqual(['General', '0.00'])
})
