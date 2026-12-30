/**
 * Two people comment, edit, move rows, take back and make again, reconnect; a third joins from a compacted snapshot;
 * the two take back some more. Every copy has the same comments (every one the worker keeps) and the same digest
 * (#1157). `SEEDS=1-2000` runs more.
 */
import { expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import type { DocComment } from '../src/core/comments'
import { DocumentClient } from '../src/core/worker/client'
import { book, rows } from './xlsx-builder'

const [FROM, TO] = (process.env.SEEDS ?? '1-300').split('-').map(Number)
const SHEET = 'xl/worksheets/sheet1.xml'
const id = (n: number) => `{00000000-0000-4000-8000-${String(n).padStart(12, '0')}}`
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const lcg = (seed: number) => () => ((seed = (seed * 1664525 + 1013904223) % 4294967296) / 4294967296)

async function settle(cs: Collab[]) {
  for (let i = 0; i < 2000; i++) {
    await sleep(1)
    const queues = cs.map((c) => c.session.idle())
    await Promise.all(queues)
    if (cs.every((c, k) => c.session.idle() === queues[k] && c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

/** what went otherwise than alike in the run of `seed`, with what was done; '' when nothing did */
async function run(seed: number): Promise<string> {
  const random = lcg(seed)
  const pick = (n: number) => Math.floor(random() * n)
  const file = await book({ sheets: [{ name: 'S', rows: rows([[1, 2, 3], [4, 5, 6], [7, 8, 9]]) }] })
  const hub = new CollabHub()
  const open: DocumentClient[] = []
  const cs: Collab[] = []
  const log: string[] = []
  const join = async (name: string, src: Blob = file, base = 0) => {
    const client = await DocumentClient.open(src, { worker: false })
    await client.call('xlsx.load', 0)
    const transport = new MemoryTransport(hub, () => pick(3))
    const collab = startCollab(client, { transport, room: 'f', user: { name }, base })
    open.push(client)
    cs.push(collab)
    for (let i = 0; i < 2000 && collab.status !== 'live'; i++) await sleep(1)
    return { client, transport }
  }
  const state = async (client: DocumentClient) => {
    const list = ((await client.call('comments.list')) as DocComment[]).sort((p, q) => (p.id < q.id ? -1 : 1))
    // (the order of a comment's fields says nothing)
    return `${JSON.stringify(list, (_, v) => (v && typeof v === 'object' && !Array.isArray(v) ? Object.fromEntries(Object.entries(v).sort(([p], [q]) => (p < q ? -1 : 1))) : v))} ${await client.call('collab.digest')}`
  }
  const alike = async (when: string) => {
    await settle(cs)
    const all = await Promise.all(open.map(state))
    if (new Set(all).size > 1) throw new Error(`${when}:\n${all.join('\n')}`)
  }
  try {
    const a = await join('Ann')
    const b = await join('Bo')
    await settle(cs)
    const sent: Promise<unknown>[] = []
    const failed: string[] = []
    for (let step = 0, n = 0; step < 24; step++) {
      const x = pick(2) ? a : b
      const who = x === a ? 'Ann' : 'Bo'
      const list = (await x.client.call('comments.list')) as DocComment[]
      const roots = list.filter((c) => !c.parent)
      const kind = pick(16)
      const k = ++n
      const one = list.length ? list[pick(list.length)] : undefined
      const thread = roots.length ? roots[pick(roots.length)] : undefined
      const at = { sheet: SHEET, r: pick(4), c: pick(2) }
      const author = { name: who }
      const time = `2026-01-01T00:00:${String(k).padStart(2, '0')}Z`
      const put = (cid: string, c: DocComment | null, opened?: boolean) => x.client.call('xlsx.comment', cid, c, opened)
      let did: Promise<unknown> | undefined
      let what = ''
      if (kind <= 1) [did, what] = [put(id(k), { id: id(k), author, time, text: `t${k}`, at }), `adds t${k} @${at.r},${at.c}`]
      else if (kind === 2 && thread) {
        if (thread.done) await put(thread.id, { ...thread, done: undefined })
        ;[did, what] = [put(id(k), { id: id(k), parent: thread.id, author, time, text: `r${k}` }, !!thread.done), `replies r${k} to ${thread.text}`]
      } else if (kind === 3 && one) [did, what] = [put(one.id, { ...one, text: `e${k}` }), `edits ${one.text} to e${k}`]
      else if (kind === 4 && thread) [did, what] = [put(thread.id, { ...thread, done: !thread.done || undefined }), `resolves ${thread.text}: ${!thread.done}`]
      else if (kind === 5 && one) [did, what] = [put(one.id, null), `deletes ${one.text}`]
      else if (kind <= 9) [did, what] = [x.client.call('xlsx.undo'), 'undoes']
      else if (kind === 10) [did, what] = [x.client.call('xlsx.redo'), 'redoes']
      else if (kind === 11) {
        const r = pick(4)
        ;[did, what] = [x.client.call('xlsx.set', 0, [{ r, c: pick(3), input: String(k) }]), `types in row ${r}`]
      } else if (kind === 12 || kind === 13) {
        const op = kind === 12 ? 'insertRows' : 'deleteRows'
        const r = pick(3)
        ;[did, what] = [x.client.call('xlsx.sheetOp', 0, { op, at: r, n: 1 }), `${op} ${r}`]
      } else if (kind === 14) [did, what] = [x.client.call('xlsx.sheetOp', 0, { op: 'sort', range: { r0: 0, c0: 0, r1: 3, c1: 2 }, col: pick(3), desc: !!pick(2) }), 'sorts']
      else if (kind === 15 && pick(2)) {
        x.transport.close()
        ;[did, what] = [sleep(pick(20)).then(() => x.transport.connect()), 'reconnects']
      }
      if (what) log.push(`${who} ${what}`)
      // (refused, as a sort over merged cells is, is no fault)
      if (did) sent.push(did.catch((e: Error) => failed.push(e.message)))
      if (pick(2)) {
        await Promise.all(sent)
        await settle(cs)
      } else await sleep(pick(3))
    }
    await Promise.all(sent)
    await alike('after the steps')
    const server = await DocumentClient.open(file, { worker: false })
    const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('f')!.log })))
    const held = await server.call('save')
    server.destroy()
    if (!hub.snapshot('f', snap)) throw new Error('snapshot refused')
    await join('Cy', held, snap.seq)
    await alike('once a third joined')
    for (let i = 0; i < 6; i++) {
      const x = i % 2 ? a : b
      await x.client.call(i === 4 ? 'xlsx.redo' : 'xlsx.undo').catch((e: Error) => failed.push(e.message))
      log.push(`${i % 2 ? 'Ann' : 'Bo'} ${i === 4 ? 'redoes' : 'undoes'}`)
      await alike(`after late step ${i}`)
    }
    return ''
  } catch (e) {
    return `seed ${seed} ${(e as Error).message}\n${log.join('; ')}`
  } finally {
    cs.forEach((c) => c.close())
    open.forEach((c) => c.destroy())
  }
}

test(`rooms with comments agree, seeds ${FROM} to ${TO}`, async () => {
  const bad: string[] = []
  for (let seed = FROM; seed <= TO; seed++) {
    const said = await run(seed)
    if (said) bad.push(said)
  }
  expect([bad.length, bad.slice(0, 2)]).toEqual([0, []])
}, 1_200_000)
