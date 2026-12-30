/** Cell color, borders, vertical alignment and equal columns leave selected what was selected, for the next command (#1328) */
import { afterEach, describe, expect, test } from 'bun:test'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import type { Block, Paragraph } from '../src/core/docx/types'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para, table } from './docx-builder'
import { load, tableAt, textOf } from './docx-table-harness'

type Doc = Awaited<ReturnType<typeof load>>
const docs: Doc[] = []
const rooms: { close(): void }[] = []
afterEach(() => {
  for (const r of rooms.splice(0)) r.close()
  for (const d of docs.splice(0)) d.close()
})
const own = (d: Doc) => {
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  docs.push(d)
  return d
}
const open = async (body: string) => own(await load(await bareDocx(body)))
const sel = (a: string, ao: number, f = a, fo = ao): Sel => ({ a: { pa: a, o: ao }, f: { pa: f, o: fo } })
/** the command, and what is selected after it: what the view puts there */
const after = (d: Doc, s: Sel, run: (ed: Doc['ed']) => void) => {
  d.ed.input.lastSel = s
  run(d.ed)
  const now = d.ed.pendingSel
  if (now) d.ed.input.lastSel = now
  d.ed.pendingSel = null
  return now
}
const COMMANDS: [string, (ed: Doc['ed']) => void][] = [
  ['cell color', (ed) => ed.setCellShade('#ffcc00')],
  ['no fill', (ed) => ed.setCellShade(null)],
  ['outer borders', (ed) => ed.setCellBorders('outer')],
  ['no borders', (ed) => ed.setCellBorders('none')],
  ['a border at the left', (ed) => ed.setCellBorders('left')],
  ['vertical align', (ed) => ed.setCellVAlign('middle')],
  ['equal columns', (ed) => ed.distributeColumns()],
]
const TEAM = para('top') + table([['Name', 'Room', 'Phone'], ['Ann', '12', '555'], ['Bob', '14', '556']], { widths: [1500, 2000, 2500] }) + para('end')
const MERGED = para('top') + '<w:tbl><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid>' +
  `<w:tr><w:tc><w:tcPr><w:vMerge w:val="restart"/></w:tcPr>${para('tall')}</w:tc><w:tc><w:tcPr><w:gridSpan w:val="2"/></w:tcPr>${para('wide')}</w:tc></w:tr>` +
  `<w:tr><w:tc><w:tcPr><w:vMerge/></w:tcPr>${para('')}</w:tc><w:tc>${para('b')}</w:tc><w:tc>${para('c')}</w:tc></w:tr></w:tbl>` + para('end')

describe('what is selected stays selected', () => {
  for (const [name, run] of COMMANDS)
    test(name, async () => {
      const d = await open(TEAM)
      for (const s of [
        // a row, from its first cell to its last and the other way round
        sel('1.0.0.0', 0, '1.0.2.0', 5),
        sel('1.2.2.0', 3, '1.1.0.0', 1),
        // a caret at the end of its cell, and in the middle; a part of the text of one cell
        sel('1.0.0.0', 4),
        sel('1.1.2.0', 2),
        sel('1.0.1.0', 1, '1.0.1.0', 3),
      ])
        expect(after(d, s, run)).toEqual(s)
      const m = await open(MERGED)
      for (const s of [sel('1.1.1.0', 1, '1.0.0.0', 2), sel('1.0.1.0', 4)]) expect(after(m, s, run)).toEqual(s)
    })

  test('the command after it goes to all the cells, and each is a step of its own to undo', async () => {
    const d = await open(TEAM)
    const row = sel('1.0.0.0', 0, '1.0.2.0', 5)
    after(d, row, (ed) => ed.setCellShade('#ffcc00'))
    after(d, d.ed.input.lastSel!, (ed) => ed.setPara({ align: 'center' }, { align: 'center' }))
    after(d, d.ed.input.lastSel!, (ed) => ed.setCellVAlign('bottom'))
    after(d, d.ed.input.lastSel!, (ed) => ed.format({ b: true }, { b: true }))
    const look = (ri: number, t = tableAt(d.blocks)) => t.rows[ri].cells.map((c) => [c.shd, (c.blocks[0] as Paragraph).ps.align, c.vAlign, (c.blocks[0] as Paragraph).runs.every((r) => r.t !== 'text' || !!r.s?.b)])
    await d.settle()
    expect(look(0)).toEqual(Array(3).fill(['#ffcc00', 'center', 'bottom', true]))
    expect(look(1)).toEqual(Array(3).fill([undefined, look(1)[0][1], undefined, false]))
    const again = own(await d.reopen())
    expect(look(0, tableAt(again.blocks))).toEqual(look(0))
    d.ed.undo()
    expect(d.ed.pendingSel).toEqual(row)
    d.ed.undo()
    d.ed.undo()
    expect(look(0).map((x) => x[0])).toEqual(Array(3).fill('#ffcc00'))
    d.ed.undo()
    expect(look(0).map((x) => x[0])).toEqual([undefined, undefined, undefined])
    expect(d.ed.pendingSel).toEqual(row)
    d.ed.redo()
    expect(look(0).map((x) => x[0])).toEqual(Array(3).fill('#ffcc00'))
    expect(d.ed.pendingSel).toEqual(row)
  })

  test('a cell that begins with a table: the caret stays in the line below that', async () => {
    const d = await open(para('top') + table([['a', 'b']]).replace(para('a'), table([['x']]) + para('below')) + para('end'))
    const s = sel('1.0.0.1', 3)
    expect(textOf(d.ed.para('1.0.0.1')!)).toBe('below')
    for (const [, run] of COMMANDS) expect(after(d, s, run)).toEqual(s)
  })

  test('Merge still puts the caret in the merged cell', async () => {
    const d = await open(TEAM)
    expect(after(d, sel('1.0.0.0', 2, '1.0.2.0', 5), (ed) => ed.mergeCells())).toEqual(sel('1.0.0.0', 0))
  })
})

test('in a room: someone puts a table and a row in above, and the same cells are selected still', async () => {
  const hub = new CollabHub()
  const src = await bareDocx(TEAM)
  const copies: (Doc & { collab: ReturnType<typeof startCollab> })[] = []
  for (const name of ['Ann', 'Bob']) {
    const x = own(await load(src))
    registerHost(x.client, 'docx', { editor: x.ed, st: x.st } as never)
    const collab = startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'd', user: { name } })
    rooms.push(collab)
    copies.push(Object.assign(x, { collab }))
  }
  const [a, b] = copies
  const quiet = async () => {
    for (let i = 0; i < 3000; i++) {
      await new Promise((r) => setTimeout(r, 1))
      if (i > 20 && copies.every((c) => !c.collab.pending && !c.ed.busy && c.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
    }
  }
  await quiet()
  // (a table above, put in at the same moment; then a row above the cells)
  b.ed.input.lastSel = sel('0', 3)
  b.ed.insertTable(1, 1)
  after(a, sel('1.1.0.0', 0, '1.1.2.0', 3), (ed) => ed.setCellShade('#ffcc00'))
  await quiet()
  const team = b.st.blocks.findIndex((x: Block) => x.t === 'tbl' && x.rows.length > 1)
  b.ed.input.lastSel = sel(`${team}.0.0.0`, 0)
  b.ed.tableOp('rowAbove')
  await quiet()
  const s = a.ed.input.lastSel!
  expect([s.a.pa, s.f.pa].map((pa) => textOf(a.ed.para(pa)!))).toEqual(['Ann', '555'])
  a.ed.format({ b: true }, { b: true })
  await quiet()
  for (const c of copies) expect(tableAt(c.blocks, 1).rows.map((r) => r.cells.map((x) => [x.shd, (x.blocks[0] as Paragraph).runs.some((r) => r.t === 'text' && !!r.s?.b)]))).toEqual([0, 1, 2, 3].map((i) => Array(3).fill(i === 2 ? ['#ffcc00', true] : [undefined, false])))
  const digests = await Promise.all(copies.map((c) => c.client.direct('collab.digest')))
  expect(digests[0]).toEqual(digests[1])
  expect(copies.map((c) => c.collab.status)).toEqual(['live', 'live'])
})
