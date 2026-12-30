/**
 * A step of several records in a room is taken back whole or not at all: cells cut and pasted are never lost and never
 * there twice, and the rules they had go back to them alone (#1203 #1222 #1277)
 */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { Range, SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { at, book, rows, unzip } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

async function settle(cs: Collab[]) {
  for (let i = 0; i < 1000; i++) {
    await sleep(3)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

async function join(hub: CollabHub, name: string, src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  await client.call('xlsx.load', 0)
  await client.call('xlsx.load', 1)
  const transport = new MemoryTransport(hub, () => 1)
  const collab = startCollab(client, { transport, room: 'x', user: { name } })
  const left: string[] = []
  client.on('collab:left', (kind) => left.push(kind))
  await settle([collab])
  return { client, collab, transport, left }
}
type Copy = Awaited<ReturnType<typeof join>>

const range = (ref: string): Range => {
  const [a, b = a] = ref.split(':').map(at)
  return { r0: a.r, c0: a.c, r1: b.r, c1: b.c }
}

const DATA = [['Name', 'Qty', 'Status'], ...Array.from({ length: 12 }, (_, i) => [`Task ${i + 1}`, i + 1, ['Open', 'Done', 'Hold'][i % 3]])]
const LIST = '<dataValidations count="1"><dataValidation type="list" sqref="C2:C13"><formula1>"Open,Done,Hold"</formula1></dataValidation></dataValidations>'

async function two() {
  const hub = new CollabHub()
  const src = await book({ sheets: [{ name: 'Data', rows: rows(DATA), tail: LIST }, { name: 'Other', rows: rows([['x']]) }] })
  return { a: await join(hub, 'Ann', src), b: await join(hub, 'Bob', src) }
}

async function cutPaste(c: Copy, src: string, to: string, sheet = 0) {
  const clip = (await c.client.call('xlsx.copy', 0, range(src), true)) as XlsxClip
  const [d, g] = [range(to), clip.range]
  const op: SheetOp = { op: 'paste', range: { ...d, r1: d.r0 + g.r1 - g.r0, c1: d.c0 + g.c1 - g.c0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true }
  await c.client.call('xlsx.sheetOp', sheet, op)
}

/** every value of both sheets with where it is, and the lists of the first as the file saves them */
async function state({ client }: Copy) {
  const out: string[] = []
  for (const sheet of [0, 1])
    for (const row of (await client.call('xlsx.block', sheet, 0, 40)).rows)
      for (const [c, shown] of row.cells) if (shown) out.push(`${sheet}!${String.fromCharCode(65 + c)}${row.r + 1}=${shown}`)
  const xml = await (await unzip(await client.call('save'))).text('xl/worksheets/sheet1.xml')
  out.push(...[...xml.matchAll(/<dataValidation [^>]*?sqref="([^"]*)"[^>]*><formula1>([^<]*)</g)].map((m) => `list ${m[1]} ${m[2]}`))
  return out
}

async function same(a: Copy, b: Copy) {
  await settle([a.collab, b.collab])
  const s = await state(a)
  expect(await state(b)).toEqual(s)
  return s
}

const where = (s: string[], value: string) => s.filter((x) => x.endsWith(`=${value}`))

describe('Undo of cells cut in a room after what others did', () => {
  const others: [string, (a: Copy) => Promise<unknown>][] = [
    ['sorted the list', (a) => a.client.call('xlsx.sheetOp', 0, { op: 'sort', range: range('A2:C13'), col: 0, desc: true })],
    ['typed where one was', (a) => a.client.call('xlsx.set', 0, [{ ...at('A6'), input: 'typed' }])],
    ['typed over one where it is', (a) => a.client.call('xlsx.set', 0, [{ ...at('E6'), input: 'typed' }])],
    ['deleted the column one goes back to', (a) => a.client.call('xlsx.sheetOp', 0, { op: 'deleteCols', at: 1, n: 1 })],
  ]
  for (const [what, act] of others)
    test(`somebody ${what}: the step is left whole, and said`, async () => {
      const { a, b } = await two()
      await cutPaste(b, 'A6:C8', 'E6')
      await settle([a.collab, b.collab])
      await act(a)
      const before = await same(a, b)
      await b.client.call('xlsx.undo')
      expect(await same(a, b)).toEqual(before)
      expect(b.left).toEqual(['undo'])
      expect(a.left).toEqual([])
    })

  test('somebody deleted the column of some where they are: all of them go back, once', async () => {
    const { a, b } = await two()
    const was = await same(a, b)
    await cutPaste(b, 'A6:C8', 'E6')
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.sheetOp', 0, { op: 'deleteCols', at: 4, n: 1 })
    await settle([a.collab, b.collab])
    await b.client.call('xlsx.undo')
    const cells = (s: string[]) => s.filter((x) => !x.startsWith('list'))
    expect(cells(await same(a, b))).toEqual(cells(was))
    expect(b.left).toEqual([])
  })

  test('where the step before is taken back in its place, that is said', async () => {
    const { a, b } = await two()
    await b.client.call('xlsx.set', 0, [{ ...at('H1'), input: 'older' }])
    await cutPaste(b, 'A6:C8', 'E6')
    await settle([a.collab, b.collab])
    await a.client.call('xlsx.set', 0, [{ ...at('E6'), input: 'typed' }])
    await settle([a.collab, b.collab])
    await b.client.call('xlsx.undo')
    expect(await same(a, b)).not.toContain('0!H1=older')
    expect(b.left).toEqual(['undo'])
  })

  test('what comes in while the Undo is on its way is told by every copy alike, and by its author', async () => {
    const { a, b } = await two()
    await cutPaste(b, 'A6:C8', 'E6')
    await same(a, b)
    b.transport.drop()
    await b.client.call('xlsx.undo')
    await a.client.call('xlsx.set', 0, [{ ...at('A6'), input: 'typed' }])
    await a.collab.session.idle()
    b.transport.connect()
    const s = await same(a, b)
    expect(where(s, 'typed')).toEqual(['0!A6=typed'])
    for (const t of ['Task 5', 'Task 6', 'Task 7']) expect(where(s, t)).toHaveLength(1)
    expect(where(s, 'Task 5')).toEqual(['0!E6=Task 5'])
    expect(b.left).toEqual(['undo'])
    expect(a.left).toEqual([])
  })

  test('Redo is left too where the old place is taken, and the cells stay once', async () => {
    const { a, b } = await two()
    await cutPaste(b, 'A6:C8', 'E6')
    await same(a, b)
    await b.client.call('xlsx.undo')
    await a.client.call('xlsx.set', 0, [{ ...at('E6'), input: 'typed' }])
    const before = await same(a, b)
    await b.client.call('xlsx.redo')
    expect(await same(a, b)).toEqual(before)
    expect(b.left).toEqual(['redo'])
  })

  test('cells moved a row down, over themselves, go back and again', async () => {
    const { a, b } = await two()
    const start = await same(a, b)
    await cutPaste(b, 'A6:C8', 'A7')
    const moved = await same(a, b)
    await b.client.call('xlsx.undo')
    expect(await same(a, b)).toEqual(start)
    await b.client.call('xlsx.redo')
    expect(await same(a, b)).toEqual(moved)
    expect(b.left).toEqual([])
  })

  test('a row inserted above both places: the cells go back where they are by then', async () => {
    const { a, b } = await two()
    await cutPaste(b, 'A6:C8', 'E6')
    await same(a, b)
    await a.client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 2, n: 1 })
    await same(a, b)
    await b.client.call('xlsx.undo')
    const s = await same(a, b)
    expect(where(s, 'Task 5')).toEqual(['0!A7=Task 5'])
    expect(b.left).toEqual([])
  })
})

describe('the list of cells cut, taken back', () => {
  const change: [string, (a: Copy) => Promise<unknown>, string[]][] = [
    ['removed', (a) => a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: range('C2:C13'), rule: null }), []],
    ['replaced', (a) => a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: range('C2:C13'), rule: { values: ['Planned', 'Running'] } }), ['list C2:C13 "Planned,Running"']],
  ]
  for (const [what, act, lists] of change)
    test(`${what} by somebody since: the cells come back, the old list does not`, async () => {
      const { a, b } = await two()
      await cutPaste(b, 'A6:C8', 'E6')
      await same(a, b)
      await act(a)
      await same(a, b)
      await b.client.call('xlsx.undo')
      const s = await same(a, b)
      expect(where(s, 'Task 5')).toEqual(['0!A6=Task 5'])
      expect(s.filter((x) => x.startsWith('list '))).toEqual(lists)
    })

  test('set on other cells meanwhile: it goes back to the cells that were cut', async () => {
    const { a, b } = await two()
    await cutPaste(b, 'A6:C8', 'E6')
    await same(a, b)
    await a.client.call('xlsx.sheetOp', 0, { op: 'validate', range: range('H1:H3'), rule: { values: ['yes'] } })
    await same(a, b)
    await b.client.call('xlsx.undo')
    const s = await same(a, b)
    expect(s.filter((x) => x.startsWith('list '))).toEqual(['list C2:C5 C9:C13 C6:C8 "Open,Done,Hold"', 'list H1:H3 "yes"'])
  })
})
