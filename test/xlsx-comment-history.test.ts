/** A comment is a step of the sheet's history: Undo and Redo take it back and make it again, also in a room (#1157) */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import type { Snapshot } from '../src/collab/protocol'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { DocComment } from '../src/core/comments'
import { book, openBook } from './xlsx-builder'

const make = () => book({ sheets: [{ name: 'S', rows: '<row r="1"><c r="A1"><v>1</v></c></row><row r="3"><c r="C3"><v>3</v></c></row>' }] })
const id = (n: number) => `{00000000-0000-4000-8000-${String(n).padStart(12, '0')}}`
const SHEET = 'xl/worksheets/sheet1.xml'
const root = (n: number, text: string, r = 2, c = 2, who = 'Ann'): DocComment => ({ id: id(n), author: { name: who }, time: '2026-01-01T00:00:00Z', text, at: { sheet: SHEET, r, c } })
const reply = (n: number, of: number, text: string, who = 'Ann'): DocComment => ({ id: id(n), parent: id(of), author: { name: who }, time: `2026-01-01T00:00:0${n}Z`, text })
/** the comments as short words: text, "!" resolved, cell of a root */
const said = (list: DocComment[]) =>
  list
    .map((c) => `${c.text}${c.done ? '!' : ''}${c.at && 'sheet' in c.at ? `@${c.at.r},${c.at.c}` : ''}`)
    .sort()
    .join(' ')

describe('comments and Undo', () => {
  const open = async () => {
    const o = await openBook(await make())
    const call = (m: string, ...a: unknown[]) => o.engine.call(m as never, a as never) as Promise<any>
    const now = async () => said(await call('comments.list'))
    return {
      ...o,
      now,
      comment: (c: DocComment | null, at = c!.id, join?: boolean) => call('xlsx.comment', at, c, join),
      undo: () => call('xlsx.undo'),
      redo: () => call('xlsx.redo'),
      op: (what: object) => call('xlsx.sheetOp', 0, what),
      call,
    }
  }

  test('a reply to a thread that became a reply of another is kept in that one, through Undo and Redo too', async () => {
    const o = await open()
    await o.comment(root(1, 'why'))
    // (a second thread started on the same cell answers the first)
    await o.comment(root(2, 'so'))
    await o.comment(reply(3, 2, 'because'))
    const held = async () => ((await o.call('comments.list')) as DocComment[]).map((c) => `${c.text}<${c.parent ? c.parent.slice(-2, -1) : ''}`).sort().join(' ').toLowerCase()
    expect(await held()).toBe('because<1 so<1 why<')
    await o.undo()
    expect(await held()).toBe('so<1 why<')
    await o.redo()
    expect(await held()).toBe('because<1 so<1 why<')
  })

  test('adding, replying, editing, resolving and deleting are each taken back and made again', async () => {
    const o = await open()
    const added = await o.comment(root(1, 'why'))
    expect([added.history, added.range]).toEqual([{ undo: 1, redo: 0 }, { r0: 2, c0: 2, r1: 2, c1: 2 }])
    await o.comment(reply(2, 1, 'because'))
    await o.comment({ ...root(1, 'why?') })
    await o.comment({ ...root(1, 'why?'), done: true })
    const last = await o.comment(null, id(1))
    expect(last.history).toEqual({ undo: 5, redo: 0 })
    // (the reply goes with its thread, and comes back with it)
    const states = ['', 'because why?!@2,2', 'because why?@2,2', 'because why@2,2', 'why@2,2', '']
    for (const want of states.slice(1)) {
      await o.undo()
      expect(await o.now()).toBe(want)
    }
    expect(await o.undo()).toBeNull()
    for (const want of [...states].reverse().slice(1)) {
      await o.redo()
      expect(await o.now()).toBe(want)
    }
  })

  test('the saved file has the comments as Undo left them', async () => {
    const o = await open()
    await o.comment(root(1, 'kept'))
    await o.comment(root(2, 'gone', 0, 0))
    await o.undo()
    const again = await openBook((await o.save()).blob)
    expect(said((await again.engine.call('comments.list', [] as never)) as DocComment[])).toBe('kept@2,2')
    await o.undo()
    const none = await openBook((await o.save()).blob)
    expect((await none.engine.call('comments.list', [] as never)) as DocComment[]).toEqual([])
  })

  test('a comment and the edits around it are taken back in their order, with rows that moved it', async () => {
    const o = await open()
    await o.set(0, 'A1', '5')
    await o.comment(root(1, 'here'))
    await o.op({ op: 'insertRows', at: 0, n: 2 })
    expect(await o.now()).toBe('here@4,2')
    await o.undo()
    expect(await o.now()).toBe('here@2,2')
    await o.undo()
    expect([await o.now(), await o.shown(0, 0, 0)]).toEqual(['', '5'])
    await o.undo()
    expect(await o.shown(0, 0, 0)).toBe('1')
  })

  test('a reply that opens a resolved thread again is one step with that', async () => {
    const o = await open()
    await o.comment(root(1, 'why'))
    await o.comment({ ...root(1, 'why'), done: true })
    await o.comment(root(1, 'why'))
    const res = await o.comment(reply(2, 1, 'so'), id(2), true)
    expect(res.history).toEqual({ undo: 3, redo: 0 })
    await o.undo()
    expect(await o.now()).toBe('why!@2,2')
    await o.redo()
    expect(await o.now()).toBe('so why@2,2')
  })

  test('`xlsx.undo` of a given step takes back that step or nothing', async () => {
    const o = await open()
    const filled = await o.op({ op: 'fill', range: { r0: 0, c0: 0, r1: 1, c1: 0 }, dir: 'down' })
    await o.comment(root(1, 'on the fill', 1, 0))
    expect(await o.call('xlsx.undo', filled.step)).toBeNull()
    expect([await o.now(), await o.shown(0, 1, 0)]).toEqual(['on the fill@1,0', '1'])
    await o.undo()
    expect(await o.call('xlsx.undo', filled.step)).not.toBeNull()
    expect(await o.shown(0, 1, 0)).toBe('')
  })

  test('nothing changed is no step, and `comments.set` makes none', async () => {
    const o = await open()
    expect(await o.comment(null, id(9))).toBeNull()
    await o.call('comments.set', id(1), root(1, 'raw'))
    expect(await o.undo()).toBeNull()
    expect(await o.now()).toBe('raw@2,2')
  })
})

describe('comments and Undo in a room', () => {
  const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
  async function room() {
    const file = await make()
    const hub = new CollabHub()
    const join = async (name: string) => {
      const client = await DocumentClient.open(file, { worker: false })
      await client.call('xlsx.load', 0)
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'c', user: { name } }) }
    }
    const [a, b] = [await join('Ann'), await join('Bo')]
    const settled = async () => {
      for (let i = 0; i < 300; i++) {
        await sleep(10)
        const cs: Collab[] = [a.collab, b.collab]
        const queues = cs.map((c) => c.session.idle())
        await Promise.all(queues)
        if (cs.every((c, k) => c.session.idle() === queues[k] && c.pending === 0 && c.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    await settled()
    type Copy = typeof a
    /** what every copy has (they must agree) */
    const all = async () => {
      await settled()
      const [one, two] = await Promise.all([a, b].map(async (x) => said(await x.client.call('comments.list'))))
      expect(two).toBe(one)
      const [d, e] = await Promise.all([a, b].map((x) => x.client.call('collab.digest')))
      expect(e).toBe(d)
      return one
    }
    const comment = async (x: Copy, c: DocComment | null, at = c!.id, join?: boolean) => {
      await x.client.call('xlsx.comment', at, c, join)
      await settled()
    }
    const undo = async (x: Copy) => (await x.client.call('xlsx.undo'), all())
    const redo = async (x: Copy) => (await x.client.call('xlsx.redo'), all())
    const close = () => [a, b].forEach((x) => (x.collab.close(), x.client.destroy()))
    return { a, b, all, comment, undo, redo, close, settled }
  }

  test('each step is taken back and made again on every copy', async () => {
    const r = await room()
    await r.comment(r.a, root(1, 'why'))
    await r.comment(r.a, { ...root(1, 'why?') })
    await r.comment(r.a, null, id(1))
    expect(await r.all()).toBe('')
    expect([await r.undo(r.a), await r.undo(r.a), await r.undo(r.a)]).toEqual(['why?@2,2', 'why@2,2', ''])
    expect([await r.redo(r.a), await r.redo(r.a), await r.redo(r.a)]).toEqual(['why@2,2', 'why?@2,2', ''])
    r.close()
  })

  test("takes back one's own step, not another's", async () => {
    const r = await room()
    await r.comment(r.a, root(1, 'mine'))
    await r.comment(r.b, root(2, 'theirs', 0, 0, 'Bo'))
    expect(await r.undo(r.a)).toBe('theirs@0,0')
    r.close()
  })

  test('keeps what others did to the comment since', async () => {
    const r = await room()
    await r.comment(r.a, root(1, 'why'))
    await r.comment(r.a, { ...root(1, 'why?') })
    // resolved by another: the edit of the words is taken back, the thread stays resolved
    await r.comment(r.b, { ...root(1, 'why?'), done: true })
    expect(await r.undo(r.a)).toBe('why!@2,2')
    // rewritten by another since: theirs
    await r.redo(r.a)
    await r.comment(r.b, { ...root(1, 'Bo says'), done: true })
    expect(await r.undo(r.a)).toBe('Bo says!@2,2')
    r.close()
  })

  test('a thread others answered stays', async () => {
    const r = await room()
    await r.comment(r.a, root(1, 'why'))
    await r.comment(r.b, reply(2, 1, 'because', 'Bo'))
    expect(await r.undo(r.a)).toBe('because why@2,2')
    r.close()
  })

  test('a thread deleted with its answers comes back with them, and is deleted again', async () => {
    const r = await room()
    await r.comment(r.a, root(1, 'why'))
    await r.comment(r.b, reply(2, 1, 'because', 'Bo'))
    await r.comment(r.a, null, id(1))
    expect(await r.undo(r.a)).toBe('because why@2,2')
    expect(await r.redo(r.a)).toBe('')
    r.close()
  })

  test('a deletion made again takes what it took: a thread answered since stays', async () => {
    const r = await room()
    await r.comment(r.a, root(1, 'why'))
    await r.comment(r.a, null, id(1))
    await r.undo(r.a)
    await r.comment(r.b, reply(2, 1, 'wait', 'Bo'))
    expect(await r.redo(r.a)).toBe('wait why@2,2')
    r.close()
  })

  test('a reply that comes for a thread deleted meanwhile is kept by no copy', async () => {
    const r = await room()
    await r.comment(r.a, root(1, 'why'))
    await Promise.all([r.a.client.call('xlsx.comment', id(1), null), r.b.client.call('xlsx.comment', id(2), reply(2, 1, 'late', 'Bo'))])
    const after = await r.all()
    expect(['', 'late why@2,2']).toContain(after)
    expect(await r.undo(r.a)).toBe(after ? '' : 'why@2,2')
    r.close()
  })

  test('an Undo with nothing left to take back goes on to the step before', async () => {
    const r = await room()
    await r.comment(r.a, root(1, 'first', 0, 0))
    await r.comment(r.a, root(2, 'second'))
    await r.comment(r.b, reply(3, 2, 'answered', 'Bo'))
    expect(await r.undo(r.a)).toBe('answered second@2,2')
    r.close()
  })

  test('a deleted thread comes back where its cell is by now', async () => {
    const r = await room()
    await r.comment(r.a, root(1, 'why'))
    await r.comment(r.a, null, id(1))
    await r.b.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 3 })
    await r.settled()
    expect(await r.undo(r.a)).toBe('why@5,2')
    r.close()
  })

  test('`xlsx.undo` of a given step takes back that step or nothing', async () => {
    const r = await room()
    const filled = (await r.a.client.call('xlsx.sheetOp', 0, { op: 'fill', range: { r0: 0, c0: 0, r1: 1, c1: 0 }, dir: 'down' })) as { step: string }
    await r.settled()
    await r.comment(r.a, root(1, 'on the fill', 1, 0))
    expect(await r.a.client.call('xlsx.undo', filled.step)).toBeNull()
    expect(await r.all()).toBe('on the fill@1,0')
    await r.a.client.call('xlsx.undo')
    await r.settled()
    expect(await r.a.client.call('xlsx.undo', filled.step)).not.toBeNull()
    await r.all()
    r.close()
  })

  test('a reply that opens a resolved thread again is one step with that', async () => {
    const r = await room()
    await r.comment(r.a, root(1, 'why'))
    await r.comment(r.a, { ...root(1, 'why'), done: true })
    await r.comment(r.a, root(1, 'why'))
    await r.comment(r.a, reply(2, 1, 'so'), id(2), true)
    expect(await r.undo(r.a)).toBe('why!@2,2')
    expect(await r.redo(r.a)).toBe('so why@2,2')
    r.close()
  })

  test('two who comment on one cell at once end alike, and undo alike', async () => {
    const r = await room()
    await Promise.all([r.a.client.call('xlsx.comment', id(1), root(1, 'mine')), r.b.client.call('xlsx.comment', id(2), root(2, 'theirs', 2, 2, 'Bo'))])
    const both = await r.all()
    expect(both.split(' ').length).toBe(2)
    // (the one the room took first is the thread: answered, it stays until the answer is taken back)
    expect(await r.undo(r.a)).toBe(both)
    expect(await r.undo(r.b)).toBe('mine@2,2')
    r.close()
  })
})

/** a step of comments needs no cells: the sheet of the thread may never have been shown */
describe('comments and Undo on a sheet that is not loaded', () => {
  const two = () => book({ sheets: [{ name: 'S', rows: '<row r="1"><c r="A1"><v>1</v></c></row>' }, { name: 'T', rows: '<row r="1"><c r="A1"><v>2</v></c></row>' }] })
  const there = (n: number, text: string, who = 'Ann'): DocComment => ({ ...root(n, text, 0, 0, who), at: { sheet: 'xl/worksheets/sheet2.xml', r: 0, c: 0 } })

  test('is taken back and made again', async () => {
    const o = await openBook(await two())
    const call = (m: string, ...a: unknown[]) => o.engine.call(m as never, a as never) as Promise<any>
    await call('xlsx.comment', id(1), there(1, 'why'))
    await call('xlsx.comment', id(1), { ...there(1, 'why'), done: true })
    await call('xlsx.undo')
    expect(said(await call('comments.list'))).toBe('why@0,0')
    await call('xlsx.redo')
    expect(said(await call('comments.list'))).toBe('why!@0,0')
  })

  test('in a room too, also where a comment of one\'s own is rolled back under another\'s edit', async () => {
    const file = await two()
    const hub = new CollabHub()
    let latency = 0
    const join = async (name: string) => {
      const client = await DocumentClient.open(file, { worker: false })
      await client.call('xlsx.load', 0)
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => latency), room: 'n', user: { name } }) }
    }
    const [a, b] = [await join('Ann'), await join('Bo')]
    const errors: unknown[] = []
    const failed: unknown[] = []
    const logged = console.error
    console.error = (...x: unknown[]) => void failed.push(x.map(String).join(' '))
    const settled = async () => {
      for (let i = 0; i < 300; i++) {
        await new Promise((r) => setTimeout(r, 10))
        if ([a, b].every((x) => x.collab.pending === 0 && x.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    const both = async () => {
      await settled()
      const [one, other] = await Promise.all([a, b].map(async (x) => said(await x.client.call('comments.list'))))
      expect(other).toBe(one)
      const [d, e] = await Promise.all([a, b].map((x) => x.client.call('collab.digest')))
      expect(e).toBe(d)
      return one
    }
    await settled()
    // (Bo's comment on that cell is taken first: Ann's, made already, is rolled back and made again behind it)
    latency = 40
    const edit = b.client.call('xlsx.comment', id(2), there(2, 'first', 'Bo')).catch((e) => errors.push(e))
    await new Promise((r) => setTimeout(r, 5))
    const comment = a.client.call('xlsx.comment', id(1), there(1, 'why')).catch((e) => errors.push(e))
    await Promise.all([edit, comment])
    const all = await both()
    expect(all.split(' ').length).toBe(2)
    latency = 0
    await a.client.call('xlsx.undo')
    expect(await both()).toBe('first@0,0')
    await a.client.call('xlsx.redo')
    expect(await both()).toBe(all)
    expect([errors, failed, a.collab.status]).toEqual([[], [], 'live'])
    console.error = logged
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  })
})

/** a copy that joins holds what one that was there holds, whatever was deleted and taken back before and after */
test('a thread deleted, a copy that joins from the saved workbook, and Undo: every copy has the same comments', async () => {
  const file = await make()
  const hub = new CollabHub()
  const clients: { client: DocumentClient; collab: Collab }[] = []
  const join = async (name: string, src = file, base = 0) => {
    const client = await DocumentClient.open(src, { worker: false })
    await client.call('xlsx.load', 0)
    const x = { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'j', user: { name }, base }) }
    clients.push(x)
    return x
  }
  const settled = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      if (clients.every((x) => x.collab.pending === 0 && x.collab.status === 'live') && new Set(clients.map((x) => x.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  const all = async () => {
    await settled()
    return Promise.all(clients.map(async (x) => said((await x.client.call('comments.list')) as DocComment[])))
  }
  const [a, b] = [await join('Ann'), await join('Bo')]
  await settled()
  await a.client.call('xlsx.comment', id(1), root(1, 'why'))
  await settled()
  await b.client.call('xlsx.comment', id(2), reply(2, 1, 'because', 'Bo'))
  await settled()
  await a.client.call('xlsx.comment', id(1), null)
  await settled()
  const server = await DocumentClient.open(file, { worker: false })
  const snap = decode<Snapshot>(encode(await compact(server, { batches: hub.rooms.get('j')!.log })))
  const held = await server.call('save')
  expect(hub.snapshot('j', snap)).toBe(true)
  await join('Cy', held, snap.seq)
  expect(await all()).toEqual(['', '', ''])
  await a.client.call('xlsx.undo')
  expect(await all()).toEqual(Array(3).fill('because why@2,2'))
  await a.client.call('xlsx.redo')
  expect(await all()).toEqual(['', '', ''])
  await a.client.call('xlsx.undo')
  expect(await all()).toEqual(Array(3).fill('because why@2,2'))
  const digests = await Promise.all(clients.map((x) => x.client.call('collab.digest')))
  expect(new Set(digests).size).toBe(1)
  server.destroy()
  for (const x of clients) {
    x.collab.close()
    x.client.destroy()
  }
})
