/** Every header row at the top of a table has the look of the style's first row, and the bands begin below them (#1335) */
import { describe, expect, test } from 'bun:test'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import type { Paragraph, Table } from '../src/core/docx/types'
import { bareDocx, para } from './docx-builder'
import { caret, load, looks, tableAt } from './docx-table-harness'

const fill = (c: string) => `<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="${c}"/></w:tcPr>`
const cond = (type: string, inner: string) => `<w:tblStylePr w:type="${type}">${inner}</w:tblStylePr>`
const line = (side: string, c: string) => `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="${c}"/>`
const STYLE = `<w:style w:type="table" w:styleId="T"><w:name w:val="T"/><w:tblPr><w:tblStyleRowBandSize w:val="1"/></w:tblPr>${cond('firstRow', `<w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr><w:tcPr><w:tcBorders>${line('top', '110000')}${line('bottom', '220000')}${line('insideH', '330000')}</w:tcBorders><w:shd w:val="clear" w:color="auto" w:fill="1F4E79"/></w:tcPr>`)}${cond('band1Horz', fill('DEEBF7'))}${cond('lastRow', '<w:rPr><w:i/></w:rPr>')}${cond('nwCell', '<w:rPr><w:i/></w:rPr>')}</w:style>`
type Row = [head: boolean | string, ...cells: string[]]
const cell = (t: string) => {
  const [text, x = ''] = t.split('!')
  return `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${x === 'down' ? '<w:vMerge w:val="restart"/>' : x === 'on' ? '<w:vMerge/>' : ''}</w:tcPr>${para(text)}</w:tc>`
}
const table = (rows: Row[], look = '') =>
  `<w:tbl><w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"${look}/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.map(([h, ...cells]) => `<w:tr>${h ? `<w:trPr><w:tblHeader${typeof h === 'string' ? ` w:val="${h}"` : ''}/></w:trPr>` : ''}${cells.map(cell).join('')}</w:tr>`).join('')}</w:tbl>`
const open = async (rows: Row[], look = '') => load(await bareDocx(table(rows, look) + para('z'), { styles: STYLE }))
/** each row by its first cell: H the look of a header (its fill, its white bold text), B a band's, - none */
const kinds = (t: Table) =>
  t.rows.map((r) => {
    const c = r.cells.at(-1)!
    const s = (c.blocks[0] as Paragraph).runs.map((x) => (x.t === 'text' ? x.s : {}))[0]
    const white = s?.b === true && s.color === '#ffffff'
    return c.shd === '#1f4e79' ? (white ? 'H' : 'fill only') : white ? 'text only' : c.shd === '#deebf7' ? 'B' : '-'
  }).join('')

const TWO: Row[] = [[true, 'Team', 'Q1'], [true, 'x', 'Planned'], [false, 'a', '1'], [false, 'b', '2'], [false, 'c', '3']]

describe('which rows are the first row', () => {
  for (const [name, rows, want] of [
    ['two header rows', TWO, 'HHB-B'],
    ['three', [[true, 'a', 'b'], [true, 'c', 'd'], [true, 'e', 'f'], [false, 'g', 'h'], [false, 'i', 'j']], 'HHHB-'],
    ['one, or none', [[false, 'a', 'b'], [false, 'c', 'd'], [false, 'e', 'f']], 'HB-'],
    ['a row marked further down, which Word does not repeat', [[true, 'a', 'b'], [false, 'c', 'd'], [true, 'e', 'f'], [false, 'g', 'h']], 'HB-B'],
    ['marked below a row that is not', [[false, 'a', 'b'], [true, 'c', 'd'], [false, 'e', 'f']], 'HB-'],
    ['a mark that says no', [[true, 'a', 'b'], ['0', 'c', 'd'], [false, 'e', 'f']], 'HB-'],
  ] as [string, Row[], string][])
    test(name, async () => {
      const d = await open(rows)
      expect(kinds(tableAt(d.blocks))).toBe(want)
      d.close()
    })

  test('a table that does not set its first row apart has none', async () => {
    const d = await load(await bareDocx(table(TWO).replace('w:firstRow="1"', 'w:firstRow="0"') + para('z'), { styles: STYLE }))
    expect(kinds(tableAt(d.blocks))).toBe('B-B-B')
    d.close()
  })
})

test('lines at the edges of the header rows, and between them; the corner is in each', async () => {
  const d = await load(await bareDocx(table(TWO).replace('w:firstColumn="0"', 'w:firstColumn="1"') + para('z'), { styles: STYLE }))
  const t = tableAt(d.blocks)
  const at = (r: number) => [t.rows[r].cells[1].borders.t, t.rows[r].cells[1].borders.b].map((x) => x?.slice(-7))
  expect([at(0), at(1), at(2)]).toEqual([['#110000', '#330000'], ['#330000', '#220000'], ['#220000', undefined]])
  expect(t.rows.map((r) => (r.cells[0].blocks[0] as Paragraph).runs.map((x) => x.t === 'text' && !!x.s.i)[0])).toEqual([true, true, false, false, false])
  d.close()
})

test('a cell merged over both header rows', async () => {
  const d = await open([[true, 'Team!down', 'Q1'], [true, '!on', 'Planned'], [false, 'a', '1'], [false, 'b', '2']])
  const t = tableAt(d.blocks)
  expect(kinds(t)).toBe('HHB-')
  expect(t.rows[0].cells[0]).toMatchObject({ shd: '#1f4e79', rowSpan: 2, borders: { t: '0.5pt solid #110000', b: '0.5pt solid #220000' } })
  d.close()
})

describe('after a command, the page shows what the saved file shows', () => {
  for (const [name, at, op, want] of [
    ['a row put in below the header rows', '0.1.0.0', 'rowBelow', 'HHB-B-'],
    ['a row put in between them', '0.0.0.0', 'rowBelow', 'HHHB-B'],
    ['a row of the body put in', '0.2.0.0', 'rowBelow', 'HHB-B-'],
    ['the second header row deleted', '0.1.0.0', 'delRow', 'HB-B'],
    ['the first header row deleted', '0.0.0.0', 'delRow', 'HB-B'],
    ['a column put in', '0.1.0.0', 'colRight', 'HHB-B'],
  ] as const)
    test(name, async () => {
      const d = await open(TWO)
      d.ed.input.sel = () => caret(at)
      expect(d.ed.tableOp(op)).toBe(true)
      await d.settle()
      const again = await d.reopen()
      // (a new cell has no text to look at)
      if (!name.includes('put in')) expect(kinds(tableAt(d.blocks))).toBe(want)
      expect(tableAt(d.blocks).rows.map((r) => r.cells[0].shd)).toEqual([...want].map((k) => ({ H: '#1f4e79', B: '#deebf7' })[k]))
      expect(looks(tableAt(d.blocks))).toEqual(looks(tableAt(again.blocks)))
      d.ed.undo()
      await d.settle()
      expect(kinds(tableAt(d.blocks))).toBe('HHB-B')
      d.close()
      again.close()
    })
})

describe('a row put in below the last header row is a row of the body', () => {
  const ONE: Row[] = [[true, 'Team', 'Q1'], [false, 'a', '1'], [false, 'b', '2']]
  const ONLY: Row[] = [[true, 'Team', 'Q1']]
  const paste = (d: Awaited<ReturnType<typeof load>>, pa: string, html: string) =>
    d.ed.pasteRich(caret(pa), { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
  /** which rows are header rows: in the model, and in the file */
  const heads = (t: Table) => t.rows.map((r) => (r.header ? 'H' : '-')).join('')
  const inFile = (xml: string) => [...xml.matchAll(/<w:tr[ >].*?<\/w:tr>/gs)].map((m) => (m[0].includes('<w:tblHeader') ? 'H' : '-')).join('')
  type D = Awaited<ReturnType<typeof load>>
  const op = (at: string, kind: 'rowAbove' | 'rowBelow') => (d: D) => {
    d.ed.input.sel = () => caret(at)
    d.ed.tableOp(kind)
  }
  for (const [name, rows, act, want] of [
    ['below the one header row', ONE, op('0.0.0.0', 'rowBelow'), 'H---'],
    ['above the first row of the body', ONE, op('0.1.0.0', 'rowAbove'), 'H---'],
    ['above the header row: one more header row', ONE, op('0.0.0.0', 'rowAbove'), 'HH--'],
    ['below the first of two: one more', TWO, op('0.0.0.0', 'rowBelow'), 'HHH---'],
    ['above the second of two: one more', TWO, op('0.1.0.0', 'rowAbove'), 'HHH---'],
    ['below the second of two', TWO, op('0.1.0.0', 'rowBelow'), 'HH----'],
    ['Tab in the last cell of a table of one row', ONLY, (d) => ((d.ed.input.sel = () => caret('0.0.1.0')), d.ed.tab(caret('0.0.1.0'), false)), 'H-'],
    ['cells pasted over a table of one row', ONLY, (d) => paste(d, '0.0.0.0', '<table><tr><td>x</td></tr><tr><td>y</td></tr><tr><td>z</td></tr></table>'), 'H--'],
    ['as a tracked change', ONE, (d) => (d.ed.setTracking(true), op('0.0.0.0', 'rowBelow')(d)), 'H---'],
  ] as [string, Row[], (d: D) => void, string][])
    test(name, async () => {
      const d = await open(rows)
      act(d)
      await d.settle()
      expect(heads(tableAt(d.blocks))).toBe(want)
      expect(inFile(await d.xml())).toBe(want)
      const again = await d.reopen()
      expect(heads(tableAt(again.blocks))).toBe(want)
      expect(looks(tableAt(d.blocks))).toEqual(looks(tableAt(again.blocks)))
      d.ed.undo()
      await d.settle()
      expect(heads(tableAt(d.blocks))).toBe(rows.map(([h]) => (h ? 'H' : '-')).join(''))
      expect(inFile(await d.xml())).toBe(rows.map(([h]) => (h ? 'H' : '-')).join(''))
      d.ed.redo()
      await d.settle()
      expect(inFile(await d.xml())).toBe(want)
      d.close()
      again.close()
    })

  test('the new row stays one: rows put in beside it, the header row deleted', async () => {
    const d = await open(ONE)
    op('0.0.0.0', 'rowBelow')(d)
    await d.settle()
    op('0.1.0.0', 'rowBelow')(d)
    await d.settle()
    op('0.1.0.0', 'rowAbove')(d)
    await d.settle()
    expect(inFile(await d.xml())).toBe('H-----')
    d.ed.input.sel = () => caret('0.0.0.0')
    d.ed.tableOp('delRow')
    await d.settle()
    expect(inFile(await d.xml())).toBe('-----')
    expect(heads(tableAt(d.blocks))).toBe('-----')
    d.close()
  })

  test('in a room, on both copies', async () => {
    const hub = new CollabHub()
    const src = await bareDocx(table(ONE) + para('z'), { styles: STYLE })
    const copies = await Promise.all(
      ['Ann', 'Bob'].map(async (name) => {
        const x = await load(src)
        registerHost(x.client, 'docx', { editor: x.ed, st: x.st } as any)
        return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'h', user: { name } }) }
      }),
    )
    const [a, b] = copies
    const same = async () => {
      for (let [i, end] = [0, Date.now() + 5000]; Date.now() < end; i++) {
        await new Promise<void>((r) => setImmediate(r))
        if (i > 20 && copies.every((c) => !c.collab.pending && !c.ed.busy && c.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) break
      }
      const files = [inFile(await a.xml()), inFile(await b.xml())]
      expect(files[1]).toBe(files[0])
      expect([a, b].map((c) => heads(tableAt(c.blocks)))).toEqual(files)
      expect(await b.client.direct('collab.digest')).toEqual(await a.client.direct('collab.digest'))
      return files[0]
    }
    await same()
    a.ed.input.lastSel = caret('0.0.0.0')
    a.ed.tableOp('rowBelow')
    expect(await same()).toBe('H---')
    // both at once
    a.ed.tableOp('rowBelow')
    b.ed.input.lastSel = caret('0.0.0.0')
    b.ed.tableOp('rowBelow')
    expect(await same()).toMatch(/^H-+$/)
    a.ed.undo()
    expect(await same()).toMatch(/^H-+$/)
    for (const c of copies) (c.collab.close(), c.close())
  })
})
