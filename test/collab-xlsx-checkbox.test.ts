/** Checkboxes in a room of two (#1282) */
import { expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { book } from './xlsx-builder'
import { checks } from './xlsx-checkbox-book'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function settle(cs: Collab[]) {
  for (let i = 0; i < 1000; i++) {
    await sleep(5)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

async function join(hub: CollabHub, name: string, src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  await client.call('xlsx.load', 0)
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'x', user: { name } })
  await settle([collab])
  return { client, collab }
}

const B = { r0: 1, c0: 1, r1: 3, c1: 1 }

test('turning, taking away by Delete and taking that back are the same in both copies', async () => {
  const hub = new CollabHub()
  const src = await book(checks())
  const [a, b] = [await join(hub, 'A', src), await join(hub, 'B', src)]
  const boxes = async () => {
    await settle([a.collab, b.collab])
    const got = []
    for (const x of [a, b]) got.push((await x.client.call('xlsx.checks', 0, [B])).map((y) => y.on))
    expect(got[1]).toEqual(got[0])
    return got[0]
  }
  await a.client.call('xlsx.set', 0, [{ r: 2, c: 1, input: 'TRUE' }])
  expect(await boxes()).toEqual([true, true, true])
  await b.client.call('xlsx.sheetOp', 0, { op: 'clear', range: B, checks: true })
  expect(await boxes()).toEqual([false, false, false])
  await b.client.call('xlsx.sheetOp', 0, { op: 'clear', range: B, checks: true })
  expect(await boxes()).toEqual([])
  await b.client.call('xlsx.undo')
  expect(await boxes()).toEqual([false, false, false])
  await b.client.call('xlsx.undo')
  expect(await boxes()).toEqual([true, true, true])
})
