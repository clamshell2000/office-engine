import { afterEach, describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { startCollab, type Collab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { runsText, type RRun } from '../src/react/edit/rich'
import { wordDocx } from './comments-builder'
import { bareDocx, para, wordPart } from './docx-builder'

/**
 * A change of a table's structure keeps the source of every row and cell that is still there: content controls, a row's
 * own table properties, bookmarks, the kind of each width, ids (#166, #295). What is new is made from what it was made
 * beside, without that one's ids, bookmarks or tracked changes.
 */

const clients: DocumentClient[] = []
const rooms: Collab[] = []
afterEach(() => {
  for (const c of rooms.splice(0)) c.close()
  for (const c of clients.splice(0)) c.destroy()
})

async function editor(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}
type Open = Awaited<ReturnType<typeof editor>>

async function settle(ed: DocxEditor) {
  for (let i = 0; ed.busy && i < 2000; i++) await Bun.sleep(1)
  expect(ed.busy).toBe(false)
}

const words = (b: Block): string => (b.t === 'p' ? runsText(b.runs as RRun[]) : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => c.blocks.map(words).join('/')).join('|')).join(';')}]` : '')
const order = (blocks: Block[]): string => blocks.filter((b) => b.t !== 'sect').map(words).join(' ')

const xmlOf = async (saved: Blob) =>
  new TextDecoder().decode(await (await ZipArchive.open(new BlobSource(saved))).bytes('word/document.xml'))
const tableOf = (xml: string) => xml.slice(xml.indexOf('<w:tbl>'), xml.lastIndexOf('</w:tbl>') + 8)

/** saves; the file opened again must show what the editor shows. Its table */
async function saved(x: Open): Promise<string> {
  await settle(x.ed)
  const file = await x.client.call('save')
  expect(order((await editor(file)).st.blocks)).toBe(order(x.st.blocks))
  return tableOf(await xmlOf(file))
}

/** the caret goes into cell `ri`, `ci` of the table at block 1 (there is no page to have it) */
function caret(x: Open, ri = 0, ci = 0) {
  const sel = { a: { pa: `1.${ri}.${ci}.0`, o: 0 }, f: { pa: `1.${ri}.${ci}.0`, o: 0 } }
  x.ed.input.sel = () => sel
}
function op(x: Open, kind: Parameters<DocxEditor['tableOp']>[0], ri = 0, ci = 0) {
  caret(x, ri, ci)
  x.ed.tableOp(kind)
}
function merge(x: Open, a: [number, number], b: [number, number]) {
  x.ed.input.sel = () => ({ a: { pa: `1.${a[0]}.${a[1]}.0`, o: 0 }, f: { pa: `1.${b[0]}.${b[1]}.0`, o: 0 } })
  expect(x.ed.mergeCells()).toBe(true)
}

const tc = (body: string, pr = '', w = '<w:tcW w:w="1000" w:type="dxa"/>') => `<w:tc><w:tcPr>${w}${pr}</w:tcPr>${body}</w:tc>`
const tr = (cells: string, pr = '', attrs = '') => `<w:tr${attrs}>${pr}${cells}</w:tr>`
const tbl = (rows: string, cols = 2) => `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="1000"/>'.repeat(cols)}</w:tblGrid>${rows}</w:tbl>`
const open = async (table: string) => editor(await bareDocx(para('before') + table + para('after')))
const control = (xml: string, tag: string) => `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/></w:sdtPr><w:sdtContent>${xml}</w:sdtContent></w:sdt>`
const mark = (id: number, xml = '') => `<w:bookmarkStart w:id="${id}" w:name="b${id}"/>${xml}<w:bookmarkEnd w:id="${id}"/>`
const count = (xml: string, what: string | RegExp) => xml.split(what).length - 1

/** the table of #295 */
const formats = (() => {
  const PCT = '<w:tcW w:w="2500" w:type="pct"/>'
  const AUTO = '<w:tcW w:w="0" w:type="auto"/>'
  const first = tr(
    tc(para('a'), '', PCT) + tc(para('b'), '<w:cellMerge w:id="8" w:author="A" w:vMerge="rest"/>', AUTO),
    '<w:tblPrEx><w:shd w:val="clear" w:fill="FF0000"/></w:tblPrEx><w:trPr><w:cantSplit/><w:ins w:id="7" w:author="A"/></w:trPr>',
    ' xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" w14:paraId="0000AAAA"',
  )
  return `<w:bookmarkStart w:id="1" w:name="rows"/>${first}<w:bookmarkEnd w:id="1"/>${tr(tc(para('c'), '', PCT) + tc(para('d'), '', AUTO))}`
})()
const rowsOf = (xml: string) => xml.match(/<w:tr[ >].*?<\/w:tr>/g)!

describe('a row inserted', () => {
  test('the rows of the file come out as they were: tblPrEx, bookmarks, widths, ids (#295)', async () => {
    const x = await open(tbl(formats))
    const was = await saved(x)
    op(x, 'rowBelow')
    const now = await saved(x)
    const [first, added, last] = rowsOf(now)
    expect([first, last]).toEqual(rowsOf(was))
    expect(now).toContain(`<w:bookmarkStart w:id="1" w:name="rows"/>${first}<w:bookmarkEnd w:id="1"/>`)
    // the new one has the formats of the row it was made beside, and none of its ids or changes
    expect(added).toContain('<w:tblPrEx>')
    expect(added).toContain('<w:trPr><w:cantSplit/></w:trPr>')
    expect(added).toContain('<w:tcW w:w="2500" w:type="pct"/>')
    expect(added).toContain('<w:tcW w:w="0" w:type="auto"/>')
    expect(added).not.toMatch(/paraId|w:id=|cellMerge|<w:ins/)
    // undone: the table of the file
    x.ed.undo()
    expect(await saved(x)).toBe(was)
  })

  test('its paragraph does not take the tracked mark of the one it was made from', async () => {
    const tracked = '<w:p><w:pPr><w:rPr><w:ins w:id="5" w:author="A"/></w:rPr></w:pPr><w:r><w:t>a</w:t></w:r></w:p>'
    const x = await open(tbl(tr(tc(tracked)), 1))
    op(x, 'rowBelow')
    expect(count(await saved(x), 'w:id="5"')).toBe(1)
  })

  test('the content controls around paragraphs, cells and rows stay (#166)', async () => {
    const rows = [
      tr(tc(control(para('a'), 'para')) + control(tc(para('b')), 'cell')),
      control(tr(tc(para('c')) + tc(para('d'))), 'row'),
      tr(tc(para('e')) + tc(para('f'))),
    ]
    const x = await open(tbl(rows.join('')))
    op(x, 'rowBelow', 2)
    const now = await saved(x)
    expect(now).toStartWith(tableOf(await xmlOf(await bareDocx(tbl(rows.join(''))))).slice(0, -8))
    expect(count(now, '<w:sdt>')).toBe(3)
  })

  test('between a control and what follows, the new row is in neither; inside a control of two rows, in it', async () => {
    const x = await open(tbl(control(tr(tc(para('a'))) + tr(tc(para('b'))), 'two') + tr(tc(para('c'))), 1))
    op(x, 'rowBelow', 0)
    op(x, 'rowBelow', 2)
    const now = await saved(x)
    const [before, after] = now.split('</w:sdtContent></w:sdt>')
    expect(rowsOf(before).length).toBe(3)
    expect(rowsOf(after).length).toBe(2)
  })
})

describe('columns, deletions and merges', () => {
  test('a column added: controls stay, a percentage shrinks with its column, auto stays auto', async () => {
    const x = await open(tbl(formats))
    op(x, 'colRight', 0, 1)
    const now = await saved(x)
    // two columns of 1000 twips become three of 667 (the two of the file) and 667
    expect(count(now, '<w:tcW w:w="1668" w:type="pct"/>')).toBe(2)
    expect(count(now, '<w:tcW w:w="0" w:type="auto"/>')).toBe(4)
    expect(now).toContain('<w:tblPrEx>')
    expect(now).toContain('<w:bookmarkStart w:id="1" w:name="rows"/>')
    expect(count(now, 'w:id="8"')).toBe(1)
  })

  test('a row or a column deleted: the marks between stay, the control left empty goes', async () => {
    const x = await open(tbl(control(tr(mark(1) + tc(para('a')) + tc(para('b'))), 'gone') + tr(tc(para('c')) + control(tc(para('d')), 'kept'))))
    op(x, 'delRow', 0)
    let now = await saved(x)
    expect(now).not.toContain('w:val="gone"')
    expect(now).toContain('<w:bookmarkStart w:id="1" w:name="b1"/><w:bookmarkEnd w:id="1"/>')
    expect(now).toContain('w:val="kept"')
    op(x, 'delCol', 0, 0)
    now = await saved(x)
    expect(now).toContain('w:val="kept"')
    expect(now).toContain('w:name="b1"')
  })

  test('cells merged: the paragraphs bring their controls and bookmarks; split again and undone', async () => {
    const x = await open(tbl(tr(tc(para('a')) + tc(mark(1, control(para('b') + para('c'), 'inner')))) + tr(tc(para('d')) + tc(para('e')))))
    const was = await saved(x)
    merge(x, [0, 0], [0, 1])
    const now = await saved(x)
    expect(count(now, '<w:sdt>')).toBe(1)
    expect(now).toMatch(/>a<.*<w:bookmarkStart w:id="1"[^>]*><w:sdt>.*>b<.*>c<.*<\/w:sdt><w:bookmarkEnd w:id="1"\/><\/w:tc>/)
    expect(rowsOf(now)[1]).toBe(rowsOf(was)[1])
    x.ed.undo()
    expect(await saved(x)).toBe(was)
  })

  test('the first row of merged cells deleted: the cell moves down with what it holds; a merge of the file split', async () => {
    const merged = tr(tc(control(para('a'), 'top'), '<w:vMerge w:val="restart"/>') + tc(para('b'))) + tr(tc('<w:p/>', '<w:vMerge/><w:cellIns w:id="4" w:author="A"/>') + tc(para('c')))
    const x = await open(tbl(merged))
    op(x, 'delRow', 0)
    const now = await saved(x)
    expect(now).toContain('w:val="top"')
    expect(now).not.toContain('vMerge')
    const y = await open(tbl(merged))
    caret(y)
    expect(y.ed.unmergeCell()).toBe(true)
    const split = await saved(y)
    expect(split).toContain('w:val="top"')
    expect(count(split, 'w:id="4"')).toBe(1)
    expect(split).not.toContain('vMerge')
  })
})

describe('merge marks the editor shows no merge by', () => {
  const cont = '<w:vMerge/>'

  test('a `vMerge` that nothing above restarts goes: a merge made above it does not take it in', async () => {
    const x = await open(tbl(tr(tc(para('a')) + tc(para('b'))) + tr(tc(para('c')) + tc(para('d'))) + tr(tc(para('e')) + tc(para('hidden'), cont))))
    merge(x, [0, 1], [1, 1])
    const now = await saved(x)
    expect(rowsOf(now)[2]).not.toContain('vMerge')
    expect(count(now, 'w:vMerge')).toBe(2)
  })

  test('a merge of the file that begins with a `continue` is written as one that begins, with a row put above it', async () => {
    const x = await open(tbl(tr(tc(para('a')) + tc(para('b'), cont)) + tr(tc(para('c')) + tc('<w:p/>', cont))))
    op(x, 'rowAbove')
    let now = await saved(x)
    expect(rowsOf(now)[1]).toContain('<w:vMerge w:val="restart"/>')
    expect(rowsOf(now)[0]).not.toContain('vMerge')
    merge(x, [0, 1], [1, 1])
    now = await saved(x)
    expect(rowsOf(now)[0]).toContain('<w:vMerge w:val="restart"/>')
    expect(count(now, 'w:val="restart"')).toBe(1)
  })

  test('`hMerge`, which the editor does not show: a column deleted leaves none to hide a cell', async () => {
    const x = await open(tbl(tr(tc(para('a'), '<w:hMerge w:val="restart"/>') + tc(para('b'), '<w:hMerge/>')) + tr(tc(para('c')) + tc(para('d')))))
    op(x, 'delCol', 0, 0)
    expect(await saved(x)).not.toContain('hMerge')
  })
})

describe('repeating sections', () => {
  const W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"'
  const sdt = (id: number, pr: string, xml: string) => `<w:sdt><w:sdtPr><w:id w:val="${id}"/>${pr}</w:sdtPr><w:sdtContent>${xml}</w:sdtContent></w:sdt>`
  const item = (id: number, text: string) => sdt(id, `<w15:repeatingSectionItem ${W15}/>`, tr(tc(para(text))))
  const section = (binding = '') => tbl(sdt(5, `${binding}<w15:repeatingSection ${W15}/>`, item(6, 'one') + item(7, 'two')) + tr(tc(para('tail'))), 1)

  test('a row made beside an item is an item of the section, with an id of its own', async () => {
    const x = await open(section())
    op(x, 'rowAbove', 0)
    op(x, 'rowBelow', 1)
    op(x, 'rowBelow', 3)
    op(x, 'rowBelow', 5)
    const now = await saved(x)
    // five rows in the section, each in an item of its own; the one made beside the row after the section is after it
    expect(count(now, 'repeatingSectionItem')).toBe(5)
    const ids = [...now.matchAll(/<w:id w:val="(\d+)"\/>/g)].map((m) => m[1])
    expect(new Set(ids).size).toBe(6)
    const [inside, after] = now.split('</w:sdtContent></w:sdt></w:sdtContent></w:sdt>')
    expect(rowsOf(inside).length).toBe(5)
    expect(rowsOf(after).length).toBe(2)
    expect(await saved(x)).toBe(now)
  })

  test('a row made beside the one after the section is not', async () => {
    const x = await open(section())
    op(x, 'rowAbove', 2)
    expect(count(await saved(x), 'repeatingSectionItem')).toBe(2)
  })

  test('a section bound to data gives up its controls when it gets or loses a row, or the data would undo that', async () => {
    const bound = section('<w15:dataBinding w:xpath="/a/b" w:storeItemID="{0}"/>')
    for (const kind of ['rowBelow', 'delRow'] as const) {
      const x = await open(bound)
      op(x, kind)
      expect(await saved(x)).not.toContain('<w:sdt>')
    }
    const x = await open(bound)
    op(x, 'colRight')
    expect(count(await saved(x), '<w:sdt>')).toBe(3)
  })
})

describe('what goes with what is deleted', () => {
  test('a cell that moves down keeps its own control and takes none of the one it replaces', async () => {
    for (const top of [(x: string) => control(x, 'top'), (x: string) => x]) {
      const x = await open(tbl(tr(top(tc(para('a'), '<w:vMerge w:val="restart"/>')) + tc(para('b'))) + tr(control(tc('<w:p/>', '<w:vMerge/>'), 'bottom') + tc(para('c')))))
      op(x, 'delRow', 0)
      const now = await saved(x)
      expect(now).not.toContain('w:val="bottom"')
      expect(count(now, 'w:val="top"')).toBe(count(top(''), 'w:val="top"'))
    }
  })

  test('no end of a range stands alone: with none of its text left it goes, else a bookmark is around what is left (#1261)', async () => {
    const start = '<w:bookmarkStart w:id="1" w:name="m"/>'
    const end = '<w:bookmarkEnd w:id="1"/>'
    const inPara = (before: string, after = '') => `<w:p>${before}<w:r><w:t>x</w:t></w:r>${after}</w:p>`
    const around = /<w:bookmarkStart w:id="1" w:name="m"\/><w:r>(?:<w:rPr>.*?<\/w:rPr>)?<w:t[^>]*>x<\/w:t><\/w:r><w:bookmarkEnd w:id="1"\/>/
    const cases: [string, Parameters<DocxEditor['tableOp']>[0], number, number, boolean?][] = [
      // starts between cells, ends in a paragraph of the column that goes
      [tbl(tr(tc(para('a')) + start + tc(inPara('', end))) + tr(tc(para('c')) + tc(para('d')))), 'delCol', 0, 1],
      // starts in a paragraph of the row that goes, ends between rows
      [tbl(tr(tc(inPara(start))) + end + tr(tc(para('c'))), 1), 'delRow', 0, 0],
      // starts in a paragraph of the row that goes, ends in one that stays
      [tbl(tr(tc(inPara(start))) + tr(tc(inPara('', end))), 1), 'delRow', 0, 0, true],
      [tbl(tr(tc(inPara(start))) + tr(tc(inPara('', end))), 1), 'delRow', 1, 0, true],
    ]
    for (const [table, kind, ri, ci, left] of cases) {
      const x = await open(table)
      op(x, kind, ri, ci)
      if (left) expect(await saved(x)).toMatch(around)
      else expect(await saved(x)).not.toContain('bookmark')
    }
    // a table deleted, the other end after it
    const x = await editor(await bareDocx(para('before') + tbl(tr(tc(inPara(start))), 1) + inPara('', end)))
    op(x, 'delTable')
    await settle(x.ed)
    expect(await xmlOf(await x.client.call('save'))).toMatch(around)
  })

  test('a range a merge turns round, its end now before its start, keeps its name, empty, where it starts', async () => {
    const start = '<w:bookmarkStart w:id="1" w:name="m"/>'
    const end = '<w:bookmarkEnd w:id="1"/>'
    // it starts in the second column of the first row and ends in the first column of the second, which moves up past it
    const x = await open(tbl(tr(tc(para('a')) + tc(`<w:p>${start}<w:r><w:t>b</w:t></w:r></w:p>`)) + tr(tc(`<w:p><w:r><w:t>c</w:t></w:r>${end}</w:p>`) + tc(para('d')))))
    merge(x, [0, 0], [1, 0])
    const now = await saved(x)
    expect(now).toContain(start + end)
    expect(count(now, 'w:id="1"')).toBe(2)
  })

  test('a bookmark of some columns covers its rows whole once columns are put in or taken out', async () => {
    const table = tbl(tr(tc('<w:p><w:bookmarkStart w:id="1" w:name="m" w:colFirst="1" w:colLast="1"/><w:r><w:t>a</w:t></w:r></w:p>') + tc(para('b'))) + '<w:bookmarkEnd w:id="1"/>' + tr(tc(para('c')) + tc(para('d'))))
    for (const [kind, kept] of [['rowBelow', true], ['colLeft', false], ['colRight', false]] as const) {
      const x = await open(table)
      op(x, kind)
      const now = await saved(x)
      expect(now).toContain('w:name="m"')
      expect(now.includes('w:colFirst="1" w:colLast="1"')).toBe(kept)
    }
  })
})

describe('what a save numbers is found by its element, not by how it is spelled', () => {
  const W15 = 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"'
  const item = `<w:sdt><w:sdtPr><w:id w:val="6"/><w15:repeatingSectionItem ${W15}/></w:sdtPr><w:sdtContent>${tr(tc(para('one')))}</w:sdtContent></w:sdt>`
  const section = tbl(`<w:sdt><w:sdtPr><w:id w:val="5"/><w15:repeatingSection ${W15}/></w:sdtPr><w:sdtContent>${item}</w:sdtContent></w:sdt>`, 1)
  const PNG = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))

  test('a text, an attribute value, a field instruction and a comment spelled as the placeholders stay as written', async () => {
    const said = 'set dp:1.5 bar, id="tc:7", "sdt:new"'
    const file = [
      `<w:p><w:r><w:t>${said}</w:t></w:r></w:p>`,
      `<w:p><w:hyperlink w:anchor="x" w:tooltip="sdt:new dp:1.5"><w:r><w:t>link</w:t></w:r></w:hyperlink></w:p>`,
      `<w:p><w:fldSimple w:instr=' QUOTE "sdt:new" dp:1.5 '><w:r><w:t>field</w:t></w:r></w:fldSimple></w:p>`,
      `<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> QUOTE "sdt:new" id="tc:7" </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>`,
      '<w:p><!--<w:id w:val="sdt:new"/><wp:docPr id="dp:1.5" name="x"/><w:ins w:id="tc:7">--></w:p>',
    ]
    const x = await editor(await bareDocx(para('before') + section + file.join('') + para('last')))
    op(x, 'rowBelow')
    await settle(x.ed)
    // (a tracked change and a new picture, so that every pass has something to number)
    const last = x.st.blocks[x.st.blocks.length - 1].t === 'p' ? x.st.blocks.length - 1 : x.st.blocks.length - 2
    const { pid } = x.st.blocks[last] as { pid: number }
    const { rid } = await x.client.call('docx.image', PNG.slice().buffer, 'png')
    await x.client.call('docx.edit', { anchor: pid, list: [{ pid, from: pid, parts: [[{ text: 'new', tc: { k: 'ins', id: 'tc:', author: 'A' } }, { obj: 'image', rid, w: 10, h: 10, alt: 'dp:9.9' }]] }] })
    const now = await xmlOf(await x.client.call('save'))
    for (const p of file) expect(now).toContain(p)
    expect(now).toContain('descr="dp:9.9"')
    expect(now).toMatch(/<wp:docPr id="7001" name="Picture 7001"/)
    expect(now).toMatch(/<w:ins w:id="\d+" w:author="A">/)
    expect([...now.replace(/<!--.*?-->/g, '').matchAll(/<w:id w:val="([^"]*)"/g)].map((m) => m[1])).toEqual(['5', '6', '7'])
  })

  test('a new control keeps clear of the ids of the controls in headers', async () => {
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const header = wordPart('hdr', `<w:sdt><w:sdtPr><w:id w:val="7"/></w:sdtPr><w:sdtContent>${para('head')}</w:sdtContent></w:sdt>`)
    const x = await editor(
      await bareDocx(para('before') + section + para('after'), {
        files: { 'word/header1.xml': header },
        rels: `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>`,
        types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
      }),
    )
    op(x, 'rowBelow')
    expect(await saved(x)).toContain('<w:id w:val="8"/>')
  })
})

describe('marks that are not between a start and an end of their own', () => {
  test('the marks of a continuation cell that is written over are there once, in a control or not; split too', async () => {
    const marks = '<w:bookmarkStart w:id="3" w:name="k"/><w:permStart w:id="9" w:edGrp="everyone"/><w:commentRangeStart w:id="3"/><w:p/><w:permEnd w:id="9"/><w:bookmarkEnd w:id="3"/>'
    for (const around of [(x: string) => control(x, 'bottom'), (x: string) => x]) {
      for (const split of [false, true]) {
        const body = (ref: (id: number) => string) =>
          para('before') +
          tbl(tr(tc(para('a'), '<w:vMerge w:val="restart"/>') + tc(para('b'))) + tr(around(tc(marks, '<w:vMerge/>')) + tc(`<w:p><w:r><w:t>c</w:t></w:r><w:commentRangeEnd w:id="3"/>${ref(3)}</w:p>`))) +
          para('after')
        const x = await editor(await wordDocx({ body }))
        if (split) {
          caret(x)
          x.ed.unmergeCell()
        } else op(x, 'delRow', 0)
        const now = await saved(x)
        for (const mark of ['bookmarkStart', 'bookmarkEnd', 'permStart', 'permEnd', 'commentRangeStart', 'commentRangeEnd']) expect([split, mark, count(now, `<w:${mark} `)]).toEqual([split, mark, 1])
      }
    }
  })

  test('an id the file marks more than one range with is not paired: a bookmark far from the table stays whole', async () => {
    const start = '<w:bookmarkStart w:id="5" w:name="m"/>'
    const end = '<w:bookmarkEnd w:id="5"/>'
    const far = `<w:p>${start}<w:r><w:t>far</w:t></w:r>${end}</w:p>`
    const rows = tr(tc(`<w:p>${start}<w:r><w:t>a</w:t></w:r></w:p>`)) + tr(tc(`<w:p><w:r><w:t>b</w:t></w:r>${end}</w:p>`))
    const x = await editor(await bareDocx(para('before') + tbl(rows, 1) + far))
    op(x, 'delRow', 0)
    await settle(x.ed)
    expect(await xmlOf(await x.client.call('save'))).toContain(far)
  })
})

test('two who change one shared table save the same file, with its controls', async () => {
  const src = await bareDocx(para('before') + tbl(formats + tr(control(tc(para('e')), 'cell') + tc(para('f')))) + para('after'))
  const hub = new CollabHub()
  const copies = await Promise.all(
    ['ann', 'bob'].map(async (name) => {
      const x = await editor(src)
      x.ed.input.readSel = () => null
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      const collab = startCollab(x.client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name }, base: 0 })
      rooms.push(collab)
      return { ...x, collab }
    }),
  )
  const idle = async () => {
    for (let i = 0; i < 1000; i++) {
      await Bun.sleep(2)
      await Promise.all(copies.map((c) => c.collab.session.idle()))
      if (copies.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  await idle()
  const [ann, bob] = copies
  op(ann, 'rowBelow', 0)
  await idle()
  op(bob, 'colRight', 2, 1)
  await idle()
  const files = await Promise.all(copies.map(async (c) => xmlOf(await c.client.call('save'))))
  expect(files[1]).toBe(files[0])
  expect(await bob.client.call('collab.digest')).toBe(await ann.client.call('collab.digest'))
  expect(files[0]).toContain('w:val="cell"')
  expect(files[0]).toContain('<w:tblPrEx>')
  expect(count(files[0], 'w14:paraId="0000AAAA"')).toBe(1)
})

// (the writer's own time: the editor's work around it, which grows with the square of a table's rows, would hide it)
test('the time the writer takes to change a table grows as the table does', async () => {
  const change = async (n: number) => {
    const x = await open(tbl(Array.from({ length: n }, (_, i) => control(tr(tc(para(`a${i}`)) + control(tc(para('b')), 'c')), 'r')).join('')))
    let spent = 0
    const call = x.client.call.bind(x.client)
    x.client.call = (async (method: 'docx.table', arg: never) => {
      const from = performance.now()
      const answer = await call(method, arg)
      spent = performance.now() - from
      return answer
    }) as typeof x.client.call
    let best = Infinity
    for (let i = 0; i < 5; i++) {
      op(x, 'rowBelow')
      await settle(x.ed)
      best = Math.min(best, spent)
    }
    return best
  }
  await change(100)
  const small = await change(500)
  // (eight times the rows: a walk through the table for every row of it would take sixty-four times as long; the
  // bound leaves room for a machine that is busy with other work)
  expect(await change(4000)).toBeLessThan(small * 40)
}, 120_000)
