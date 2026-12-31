/**
 * Tables and snapshots: what a table's parts and its totals row say in a file (as Excel wants it) and what the copies
 * in a room hold are one document. A copy that joins from the snapshot holds what the others hold and saves what they
 * save, then and after what each of them does next.
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import type { Snapshot } from '../src/collab/protocol'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { SheetOp } from '../src/core/xlsx/types'
import { at, book, rows, unzip, type CellSpec } from './xlsx-builder'
import { problems } from './xlsx-valid'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const rels = (list: [string, string, string][]) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, to]) => `<Relationship Id="${id}" Type="${REL}/${type}" Target="${to}"/>`).join('')}</Relationships>`
const override = (path: string, type: string) => `<Override PartName="/${path}" ContentType="${CT}.${type}+xml"/>`
const range = (a: string, b = a) => ({ r0: at(a).r, c0: at(a).c, r1: at(b).r, c1: at(b).c })
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

type Copy = { client: DocumentClient; collab: Collab }
type Step = (c: Copy) => Promise<unknown>
/** what Ann and Bob do at the same moment, or Ann alone */
type First = Step | [Step, Step]
const set = (ref: string, input: string, sheet = 0): Step => (c) => c.client.call('xlsx.set', sheet, [{ ...at(ref), input }], { grow: true })
const op = (o: SheetOp, sheet = 0): Step => (c) => c.client.call('xlsx.sheetOp', sheet, o)
const insertRow = (at: number) => op({ op: 'insertRows', at, n: 1 })
const duplicate: Step = (c) => c.client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })
const cut = (area: string, ref: string, to = 0, from = 0): Step => async (c) => {
  const [a, b] = area.split(':')
  const g = range(a, b)
  const { r, c: col } = at(ref)
  const clip = await c.client.call('xlsx.copy', from, g, true)
  await c.client.call('xlsx.sheetOp', to, { op: 'paste', range: { r0: r, c0: col, r1: r + g.r1 - g.r0, c1: col + g.c1 - g.c0 }, cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true })
}
const undo: Step = (c) => c.client.call('xlsx.undo')
const redo: Step = (c) => c.client.call('xlsx.redo')

async function join(hub: CollabHub, name: string, src: Blob, base = 0): Promise<Copy> {
  const client = await DocumentClient.open(src, { worker: false })
  for (const s of client.info.xlsx!.sheets) await client.call('xlsx.load', s.index)
  return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name }, base }) }
}

async function settle(cs: Copy[]) {
  for (let i = 0; i < 1000; i++) {
    await sleep(2)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle: ' + cs.map((c) => `${c.collab.status} ${c.collab.session.error ?? ''}`).join(', '))
}

/** the room's snapshot as a server takes it (from its snapshot before, when it has one), and the file to join it from */
async function snapshot(hub: CollabHub, upload: Blob, last?: { snap: Snapshot; file: Blob }) {
  const server = await DocumentClient.open(last?.file ?? upload, { worker: false })
  const snap = decode<Snapshot>(encode(await compact(server, { ...(last ? { from: last.snap } : {}), batches: hub.rooms.get('r')!.log })))
  const file = await server.call('save')
  server.destroy()
  expect(hub.snapshot('r', snap)).toBe(true)
  return { snap, file }
}

/** the parts of the file, as text; Excel opens it */
async function parts(file: Blob): Promise<Record<string, string>> {
  expect(await problems(file)).toEqual([])
  const out = await unzip(file)
  return Object.fromEntries(await Promise.all(out.paths.map(async (p) => [p, await out.text(p)] as const)))
}

/** the copies hold one document: the hub would tell them apart by their fingerprints, and they save the same file */
async function same(cs: Copy[], when: string) {
  const digests = await Promise.all(cs.map((c) => c.client.direct('collab.digest')))
  expect([when, new Set(digests).size]).toEqual([when, 1])
  const files = await Promise.all(cs.map(async (c) => parts(await c.client.call('save'))))
  for (const f of files.slice(1)) expect(f).toEqual(files[0])
  return files[0]
}

/**
 * Ann does `before` (a pair: she the first and Bob the second, at once) with Bob in the room; Cat joins from a snapshot of it, Dan from one a server took of that one.
 * Then each step of `after` is one of the four's (0 to 3), and after each they are the same.
 */
async function room(file: Blob, before: First[], after: [number, string, Step][] = []): Promise<Copy[]> {
  const hub = new CollabHub()
  const cs = [await join(hub, 'Ann', file), await join(hub, 'Bob', file)]
  await settle(cs)
  for (const step of before) {
    await (Array.isArray(step) ? Promise.all(step.map((one, i) => one(cs[i]))) : step(cs[0]))
    if (Array.isArray(step)) await settle(cs)
  }
  await settle(cs)
  const first = await snapshot(hub, file)
  cs.push(await join(hub, 'Cat', first.file, first.snap.seq))
  await settle(cs)
  await same(cs, 'joined')
  const second = await snapshot(hub, file, first)
  expect(await parts(second.file)).toEqual(await parts(first.file))
  cs.push(await join(hub, 'Dan', second.file, second.snap.seq))
  await settle(cs)
  await same(cs, 'joined from the second')
  for (const [who, what, step] of after) {
    await step(cs[who])
    await settle(cs)
    await same(cs, what)
  }
  return cs
}

describe('a value in a totals row (#1518)', () => {
  /** two rows of data and a totals row, `last` its cells; the table says nothing of the total of Hours but `hours` */
  const make = (last: (CellSpec | null)[] = ['Total'], hours = '', pr?: string) =>
    book({
      ...(pr ? { pr } : {}),
      // (a date the file has as one)
      sheets: [{ name: 'S', rows: rows([['Who', 'Hours', 'Pay'], ['Ann', 1, 10], ['Bob', 2, 20], last]).replace(/ t="inlineStr"><is><t>(\d{4}-\d\d-\d\d)<\/t><\/is>/g, ' t="d"><v>$1</v>'), tail: '<tableParts count="1"><tablePart r:id="t"/></tableParts>' }],
      types: override('xl/tables/table1.xml', 'table'),
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': rels([['t', 'table', '../tables/table1.xml']]),
        'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="Pay" displayName="Pay" ref="A1:C4" totalsRowCount="1"><autoFilter ref="A1:C3"/><tableColumns count="3"><tableColumn id="1" name="Who" totalsRowLabel="Total"/><tableColumn id="2" name="Hours"${hours}/><tableColumn id="3" name="Pay"/></tableColumns></table>`,
      },
    })
  const more: [number, string, Step][] = [
    [2, 'filled to the right', op({ op: 'fill', range: range('B4', 'C4'), dir: 'right' })],
    [1, 'filled down, past the table', op({ op: 'fill', range: range('B4', 'B6'), dir: 'down' })],
    [3, 'read by a formula', set('F1', '=B4')],
    [2, 'a row inserted above', insertRow(2)],
    [0, 'what was done first taken back', undo],
    [0, 'and done again', redo],
    [1, 'the sheet copied', duplicate],
    [2, 'the copy edited', set('A2', 'Zed', 1)],
    [2, 'the rows sorted', op({ op: 'sort', range: range('A2', 'C4'), col: 1, desc: true })],
    [3, 'another value', set('B5', '7')],
    [2, 'a formula over it', set('B5', '=7')],
    [2, 'the totals row deleted', op({ op: 'deleteRows', at: 4, n: 1 })],
  ]

  test.each([
    ['a number', '32'],
    ['a very large number', '1E+25'],
    ['a number larger than a formula may say', '1.5E+308'],
    ['one smaller', '-3E-310'],
    ['a formula that has several values', '=B2:C2'],
    ['a date', '2027-01-02'],
    ['a percentage', '10%'],
    ['TRUE', 'TRUE'],
    ['an error', '#N/A'],
    ['a formula that is a number', '=32'],
    ['a text', 'none'],
  ])('%s', async (_, input) => {
    const cs = await room(await make(), [set('B4', input)])
    const cells = await Promise.all(cs.map((c) => c.client.call('xlsx.cell', 0, 3, 1)))
    for (const c of cells.slice(1)) expect(c).toEqual(cells[0])
    expect(cells[0]?.formula).toBe(input[0] === '=' ? input : undefined)
  }, 30000)

  test('what each does after it', async () => {
    await room(await make(), [set('B4', '32')], more)
    await room(await make(), [set('B4', '=32')], more)
  }, 60000)

  test('a value over a total, and one filled into the row', async () => {
    const sum = () => make(['Total', { f: 'SUBTOTAL(109,Pay[Hours])', v: 3 }], ' totalsRowFunction="sum"')
    await room(await sum(), [set('B4', '5')], more)
    await room(await sum(), [op({ op: 'fill', range: range('B3', 'B4'), dir: 'down' })], more)
  }, 60000)

  test('a table whose cells went elsewhere, cut on to another sheet or another place: its columns say no total', async () => {
    const all = 'A1:C4'
    const add: Step = (c) => c.client.call('xlsx.bookOp', { op: 'add', name: 'T' })
    // (Bob takes his cut back as Ann cuts the cells away from where it put them)
    const before: First[] = [add, [set('H9', '1'), cut(all, 'A2')], [cut('A2:C5', 'B10'), undo]]
    for (const [ref, to] of [['A1', 1], ['H1', 0]] as const) {
      const cs = await room(await make(['Total', { f: 'SUBTOTAL(109,Pay[Hours])', v: 3 }], ' totalsRowFunction="sum"'), before, [[1, 'cut on', cut(all, ref, to)], [2, 'typed', set('F2', 'x')]])
      expect((await parts(await cs[0].client.call('save')))['xl/tables/table1.xml']).not.toMatch(/totalsRow(?:Label|Function)/)
    }
  }, 60000)

  test('a date of the file as one, counted from 1904 too', async () => {
    for (const pr of [undefined, 'date1904="1"']) await room(await make(['Total', '2027-01-02'], '', pr), [set('F2', 'x')], more)
  }, 60000)
})
