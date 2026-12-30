/** A list item (or a note) put into a cell with Enter goes with its row, column or table: what follows is counted again at once (#1384) */
import { describe, expect, test } from 'bun:test'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import type { Block } from '../src/core/docx/types'
import { opEnter, opInsert } from '../src/react/edit/input'
import { bareDocx, item, listParts, para, table, wordPart } from './docx-builder'
import { caret, load, textOf } from './docx-table-harness'

type D = Awaited<ReturnType<typeof load>>
const LIST = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>')
const TABLE = table([['Room', 'To do'], ['Kitchen', 'Clean'], ['Hall', 'Tidy']])
/** the list items in the order they stand: mark and text */
const items = (blocks: Block[]): string =>
  blocks
    .flatMap((b): string[] => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.map((c) => items(c.blocks))) : b.t === 'p' && b.marker ? [b.marker.text + textOf(b)] : []))
    .filter(Boolean)
    .join(' ')
const at = (d: D, pa: string, o = 0) => {
  const s = caret(pa, o)
  d.ed.input.sel = () => s
  d.ed.input.lastSel = s
  return s
}
/** Enter after the text of a paragraph, and a list item typed there */
const add = async (d: D, pa: string, next: string) => {
  opEnter(d.ed, at(d, pa, textOf(d.ed.para(pa))!.length))
  await d.settle()
  opInsert(d.ed, at(d, next), 'Floor')
  at(d, next, 1)
  d.ed.setList('number')
  await d.settle()
}
const op = (d: D, pa: string, kind: 'delRow' | 'delCol' | 'delTable' | 'colLeft') => {
  at(d, pa)
  d.ed.tableOp(kind)
}
const same = async (d: D, want: string) => {
  await d.settle()
  expect(items(d.blocks)).toBe(want)
  const again = await d.reopen()
  expect(items(again.blocks)).toBe(want)
  again.close()
}

describe('a list added to a cell goes with it, and the list below is counted again', () => {
  for (const kind of ['delRow', 'delCol', 'delTable'] as const)
    test(kind, async () => {
      const d = await load(await bareDocx(TABLE + item('Call') + item('Buy'), LIST))
      await add(d, '0.2.1.0', '0.2.1.1')
      await same(d, '1.Floor 2.Call 3.Buy')
      op(d, '0.2.1.0', kind)
      await same(d, '1.Call 2.Buy')
      d.ed.undo()
      await same(d, '1.Floor 2.Call 3.Buy')
      d.ed.redo()
      await same(d, '1.Call 2.Buy')
      d.close()
    })

  test('the list below made here as well, as the issue has it', async () => {
    const d = await load(await bareDocx(TABLE + para('Call') + para('Buy'), LIST))
    d.ed.input.sel = () => ({ a: { pa: '1', o: 0 }, f: { pa: '2', o: 1 } })
    d.ed.setList('number')
    await d.settle()
    await add(d, '0.2.1.0', '0.2.1.1')
    await same(d, '1.Floor 2.Call 3.Buy')
    op(d, '0.2.1.0', 'delRow')
    await same(d, '1.Call 2.Buy')
    d.close()
  })

  test('a list pasted on a new line of the cell', async () => {
    const d = await load(await bareDocx(TABLE + item('Call') + item('Buy'), LIST))
    opEnter(d.ed, at(d, '0.2.1.0', 4))
    await d.settle()
    d.ed.pasteRich(at(d, '0.2.1.1'), { files: [], getData: (t: string) => (t === 'text/html' ? '<ol><li>Floor</li><li>Stairs</li></ol>' : '') } as unknown as DataTransfer)
    await same(d, '1.Floor 2.Stairs 3.Call 4.Buy')
    op(d, '0.2.1.0', 'delRow')
    await same(d, '1.Call 2.Buy')
    d.close()
  })

  test('one of two tables in a content control: the list in the other one stays', async () => {
    const d = await load(await bareDocx(`<w:sdt><w:sdtContent>${TABLE}${para('between')}${TABLE}</w:sdtContent></w:sdt>${item('Call')}`, LIST))
    await add(d, '0.2.1.0', '0.2.1.1')
    await add(d, '2.2.1.0', '2.2.1.1')
    await same(d, '1.Floor 2.Floor 3.Call')
    op(d, '2.2.1.0', 'delRow')
    await same(d, '1.Floor 2.Call')
    op(d, '0.2.1.0', 'delTable')
    await same(d, '1.Call')
    d.close()
  })

  test('a table written again before, and a row without the list', async () => {
    const d = await load(await bareDocx(TABLE + item('Call'), LIST))
    op(d, '0.0.0.0', 'colLeft')
    await d.settle()
    await add(d, '0.2.2.0', '0.2.2.1')
    op(d, '0.1.0.0', 'delRow')
    await same(d, '1.Floor 2.Call')
    op(d, '0.1.0.0', 'delRow')
    await same(d, '1.Call')
    d.close()
  })

  test('deleted as a tracked change it still counts, until that is accepted', async () => {
    const d = await load(await bareDocx(TABLE + item('Call'), LIST))
    await add(d, '0.2.1.0', '0.2.1.1')
    d.ed.setTracking(true)
    op(d, '0.2.1.0', 'delRow')
    await same(d, '1.Floor 2.Call')
    d.close()
  })
})

test('a footnote moved to a new line of a cell with Enter goes with the row: the one below is 1', async () => {
  const note = (id: number) => `<w:footnote w:id="${id}"><w:p><w:r><w:t>note</w:t></w:r></w:p></w:footnote>`
  const ref = (id: number) => `<w:r><w:footnoteReference w:id="${id}"/></w:r></w:p>`
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const d = await load(
    await bareDocx(TABLE.replace(/(Tidy<\/w:t><\/w:r>)<\/w:p>/, `$1${ref(1)}`) + para('below').replace('</w:p>', ref(2)), {
      files: { 'word/footnotes.xml': wordPart('footnotes', note(1) + note(2)) },
      rels: `<Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/>`,
      types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
    }),
  )
  const refs = (blocks: Block[]) => blocks.flatMap((b) => (b.t === 'p' ? b.runs.flatMap((r) => (r.t === 'ref' ? [r.text] : [])) : []))
  expect(refs(d.blocks)).toEqual(['2'])
  opEnter(d.ed, at(d, '0.2.1.0', 4))
  await d.settle()
  op(d, '0.2.1.0', 'delRow')
  await d.settle()
  expect(refs(d.blocks)).toEqual(['1'])
  const again = await d.reopen()
  expect(refs(again.blocks)).toEqual(['1'])
  d.close()
  again.close()
})

test('in a room: both copies count again, whoever deletes the row', async () => {
  const hub = new CollabHub()
  const src = await bareDocx(TABLE + item('Call') + item('Buy'), LIST)
  const copies = await Promise.all(
    ['Ann', 'Bob'].map(async (name) => {
      const x = await load(src)
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st } as any)
      return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'l', user: { name } }) }
    }),
  )
  const [a, b] = copies
  const both = async (want: string) => {
    for (let [i, end] = [0, Date.now() + 5000]; Date.now() < end; i++) {
      await new Promise<void>((r) => setImmediate(r))
      if (i > 20 && copies.every((c) => !c.collab.pending && !c.ed.busy && c.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) break
    }
    for (const c of copies) await same(c, want)
    expect(await b.client.direct('collab.digest')).toEqual(await a.client.direct('collab.digest'))
  }
  await both('1.Call 2.Buy')
  await add(a, '0.2.1.0', '0.2.1.1')
  await both('1.Floor 2.Call 3.Buy')
  op(b, '0.2.1.0', 'delRow')
  await both('1.Call 2.Buy')
  b.ed.undo()
  await both('1.Floor 2.Call 3.Buy')
  op(a, '0.2.1.0', 'delTable')
  await both('1.Call 2.Buy')
  for (const c of copies) (c.collab.close(), c.close())
})
