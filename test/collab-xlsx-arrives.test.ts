/** #1276: what is refused where it is asked for comes out right when it arrives after another's change */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { Range, SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { at, book, cell, unzip } from './xlsx-builder'
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
async function settle(cs: Collab[]) {
  for (let i = 0; i < 1000; i++) {
    await sleep(3)
    await Promise.all(cs.map((c) => c.session.idle()))
    if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const R = (ref: string): Range => { const [a, b = a] = ref.split(':').map(at); return { r0: a.r, c0: a.c, r1: b.r, c1: b.c } }
async function src() {
  const data = `<row r="1">${cell('A1', 'h1')}${cell('B1', 'h2')}<c r="C1"><f t="array" ref="C1:C3">{1;2;3}*2</f><v>2</v></c></row><row r="2">${cell('A2', 'a2')}${cell('B2', 'b2')}${cell('C2', 4)}</row><row r="3">${cell('A3', 'a3')}${cell('B3', 'b3')}${cell('C3', 6)}</row>`
  return book({
    sheets: [{ name: 'Data', rows: data, tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="T" displayName="T" ref="A1:B3"><tableColumns count="2"><tableColumn id="1" name="h1"/><tableColumn id="2" name="h2"/></tableColumns></table>`,
    },
  })
}
async function join(hub: CollabHub, name: string, file: Blob) {
  const client = await DocumentClient.open(file, { worker: false })
  await client.call('xlsx.load', 0)
  const transport = new MemoryTransport(hub, () => 1)
  const collab = startCollab(client, { transport, room: 'x', user: { name } })
  await settle([collab])
  const left: string[] = []
  client.on('collab:left', (kind) => left.push(kind))
  return { client, collab, transport, left }
}
type Copy = Awaited<ReturnType<typeof join>>
const cut = async (c: Copy, from: string, to: string) => {
  const clip = (await c.client.call('xlsx.copy', 0, R(from), true)) as XlsxClip
  const g = clip.range, d = R(to)
  await c.client.call('xlsx.sheetOp', 0, { op: 'paste', range: { ...d, r1: d.r0 + g.r1 - g.r0, c1: d.c0 + g.c1 - g.c0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true } as SheetOp)
}
const op = (x: SheetOp) => (c: Copy) => c.client.call('xlsx.sheetOp', 0, x)
const grow = (ref: string, v: string) => (c: Copy) => c.client.call('xlsx.set', 0, [{ ...at(ref), input: v }], { grow: true })
const undo = (c: Copy) => c.client.call('xlsx.undo')
const redo = (c: Copy) => c.client.call('xlsx.redo')
const merge = (ref: string, mode: 'all' | 'across' = 'all') => op({ op: 'merge', range: R(ref), mode })
async function saved(c: Copy) {
  const zip = await unzip(await c.client.call('save'))
  const xml = await zip.text('xl/worksheets/sheet1.xml')
  const merges = [...xml.matchAll(/<mergeCell ref="([^"]*)"/g)].map((m) => m[1])
  const arrays = [...xml.matchAll(/<c r="([A-Z]+\d+)"[^>]*><f t="array" ref="([^"]*)">([^<]*)</g)].map((m) => `${m[1]} ref=${m[2]} ${m[3]}`)
  const table = /ref="([^"]*)"/.exec(await zip.text('xl/tables/table1.xml'))?.[1]
  const cells = [...xml.matchAll(/<c r="([A-Z]+\d+)"[^>]*?(?:\/>|>(.*?)<\/c>)/g)].filter((m) => m[2]).map((m) => m[1])
  const again = await DocumentClient.open(new Blob([await c.client.call('save')]), { worker: false })
  await again.call('xlsx.load', 0)
  return { merges, arrays, table, cells: cells.join(' ') }
}
/** Ann and Bob; `first` is Ann's and is in the room before Bob's `second`, made without having seen it */
async function race(first: (c: Copy) => Promise<unknown>, second: (c: Copy) => Promise<unknown>, before: ((a: Copy, b: Copy) => Promise<unknown>)[] = []) {
  const hub = new CollabHub()
  const file = await src()
  const [a, b] = [await join(hub, 'Ann', file), await join(hub, 'Bob', file)]
  for (const f of before) {
    await f(a, b)
    await settle([a.collab, b.collab])
  }
  b.transport.drop()
  await first(a)
  await a.collab.session.idle()
  const sent = second(b)
  await sleep(20)
  b.transport.connect()
  await sent
  await settle([a.collab, b.collab])
  const got = await saved(a)
  expect(await saved(b)).toEqual(got)
  return { ...got, a, b }
}

describe('a merge and a table made without seeing each other', () => {
  test('a merge that arrives over a table is dropped, and empties nothing', async () => {
    const x = await race((c) => cut(c, 'A1:B3', 'E6'), merge('E6:F7'))
    expect([x.merges, x.table, x.cells]).toEqual([[], 'E6:F8', 'C1 C2 C3 E6 F6 E7 F7 E8 F8'])
  })

  test('of a merge across, the rows that meet the table are dropped and the others made', async () => {
    const x = await race((c) => cut(c, 'A1:B3', 'E6'), merge('E8:F10', 'across'))
    expect([x.merges, x.cells]).toEqual([['E9:F9', 'E10:F10'], 'C1 C2 C3 E6 F6 E7 F7 E8 F8'])
  })

  test('a row the table took in meanwhile is not merged', async () => {
    const x = await race(grow('A4', 'grown'), merge('A4:B5'))
    expect([x.merges, x.table]).toEqual([[], 'A1:B4'])
  })

  test('a table that arrives on merged cells is there, and they are merged no more; Undo gives the merge back', async () => {
    const x = await race(merge('E6:F7'), (c) => cut(c, 'A1:B3', 'E6'))
    expect([x.merges, x.table, x.cells]).toEqual([[], 'E6:F8', 'C1 C2 C3 E6 F6 E7 F7 E8 F8'])
    await undo(x.b)
    await settle([x.a.collab, x.b.collab])
    const back = await saved(x.a)
    expect(await saved(x.b)).toEqual(back)
    expect([back.merges, back.table]).toEqual([['E6:F7'], 'A1:B3'])
  })

  const moved = async (a: Copy) => cut(a, 'A1:B3', 'E6')

  test('cells merged where a cut table was, then its Undo: the step is left, and said', async () => {
    const x = await race(merge('A1:B2'), undo, [(_a, b) => moved(b)])
    expect([x.merges, x.table, x.b.left]).toEqual([['A1:B2'], 'E6:F8', ['undo']])
  })

  test('the Undo first, then the merge: the merge is dropped', async () => {
    const x = await race(undo, merge('A1:B2'), [(a) => moved(a)])
    expect([x.merges, x.table]).toEqual([[], 'A1:B3'])
  })

  test('Redo of a merge where a table is by now leaves the cells unmerged', async () => {
    const x = await race((c) => cut(c, 'A1:B3', 'E6'), redo, [(_a, b) => merge('E6:F7')(b), (_a, b) => undo(b)])
    expect([x.merges, x.table]).toEqual([[], 'E6:F8'])
  })

  test('a sort that arrives over merged cells does nothing, quietly', async () => {
    const said: unknown[] = []
    const was = console.warn
    const error = console.error
    console.warn = console.error = (...x: unknown[]) => void said.push(x)
    try {
      const x = await race(merge('E6:F6'), op({ op: 'sort', range: R('E5:F7'), col: 4, desc: true }))
      expect([x.merges, said]).toEqual([['E6:F6'], []])
    } finally {
      console.warn = was
      console.error = error
    }
  })
})
