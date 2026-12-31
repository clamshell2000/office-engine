/**
 * Line ends in the text of a part: a reader has one line feed for CR LF and for a CR alone (XML 1.0 §2.11), whatever
 * program wrote the file, and a return written `&#13;` is one of the text.
 */
import { describe, expect, test } from 'bun:test'
import { escText, parseRaw, rootEl, textContent } from '../src/core/raw'
import { paraSpec } from '../src/core/docx/spec'
import type { Block, Paragraph } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { decodeEntities, parseXml, SaxParser } from '../src/core/xml'
import { writeZip } from '../src/core/zipwrite'
import { bareDocx, para } from './docx-builder'
import { cell, openBook, unzip } from './xlsx-builder'

/** what a reader is told of `xml` given in the pieces `at` cuts it into, and the source it saw */
function read(xml: string, at: number[]) {
  let text = ''
  let raw = ''
  const p = new SaxParser({ open: () => {}, close: () => {}, text: (t) => void (text += t) }, (s) => void (raw += s))
  let from = 0
  for (const to of [...at, xml.length]) {
    p.write(xml.slice(from, to))
    from = to
  }
  p.end()
  return { text, raw }
}

describe('the text of a part', () => {
  const XML = '<?xml version="1.0"?>\r\n<a><b>one\r\ntwo\rthree\n\r\nfour&#13;\r\n&#13;&#10;</b><!--\r\n--><c><![CDATA[x\r\ny\r\r\n]]></c>\r\n</a>\r\n'
  const TEXT = 'one\ntwo\nthree\n\nfour\r\n\r\nx\ny\n\n\n'

  test('has a line feed for each line end, wherever the pieces of the file are cut; its source is passed on as it is', () => {
    expect(read(XML, [])).toEqual({ text: TEXT, raw: XML })
    for (let i = 1; i < XML.length; i++) for (const cut of [[i], [i, Math.min(i + 1, XML.length)]]) expect([cut, read(XML, cut)]).toEqual([cut, { text: TEXT, raw: XML }])
  })

  test('is the same in the other readers, and a return is written so that it is read again', () => {
    expect(parseXml('<a>x\r\ny\rz</a>')!.t).toBe('x\ny\nz')
    expect(textContent(rootEl(parseRaw('<a>x\r\ny\rz&#13;</a>'))!)).toBe('x\ny\nz\r')
    expect(decodeEntities('x\r\n&amp;\r')).toBe('x\n&\n')
    expect(decodeEntities(escText('a\r\nb\rc\n<'))).toBe('a\r\nb\rc\n<')
  })
})

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const PKG = 'http://schemas.openxmlformats.org/package/2006'

/** Item, `Unit⏎price`, Qty, `Line⏎total` (calculated) of three things on A1:D4; every line of every part ends with `eol` */
const orders = (eol: string, header = 'Unit\nprice', name = 'Unit_x000a_price') => {
  const line = `Orders[[#This Row],[${header}]]*Orders[[#This Row],[Qty]]`
  const row = (r: number, item: string, price: number, qty: number) => `<row r="${r}">${cell(`A${r}`, item)}${cell(`B${r}`, price)}${cell(`C${r}`, qty)}<c r="D${r}"><f>${line}</f></c>${r === 2 ? '<c r="F2"><f>SUM(Orders[Line\ntotal])</f></c>' : r === 4 ? '<c r="F4"><f>LEN(B1)</f></c><c r="G4"><f>LEN("a\nb")</f></c>' : ''}</row>`
  const parts: Record<string, string> = {
    '[Content_Types].xml': `<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/><Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
    'xl/workbook.xml': `<workbook xmlns="${NS}" xmlns:r="${REL}"><sheets><sheet name="Orders 1" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    'xl/_rels/workbook.xml.rels': `<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`,
    'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
    'xl/worksheets/sheet1.xml': `<worksheet xmlns="${NS}" xmlns:r="${REL}">\n<sheetData><row r="1">${cell('A1', 'Item')}${cell('B1', header)}${cell('C1', 'Qty')}${cell('D1', 'Line\ntotal')}</row>${row(2, 'Pen', 2.5, 10)}${row(3, 'Book', 8, 3)}${row(4, 'Bag', 20, 2)}</sheetData><tableParts count="1"><tablePart r:id="rId1"/></tableParts></worksheet>`,
    'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="Orders" displayName="Orders" ref="A1:D4" totalsRowShown="0"><autoFilter ref="A1:D4"/><tableColumns count="4"><tableColumn id="1" name="Item"/><tableColumn id="2" name="${name}"/><tableColumn id="3" name="Qty"/><tableColumn id="4" name="Line_x000a_total"><calculatedColumnFormula>${line}</calculatedColumnFormula></tableColumn></tableColumns></table>`,
  }
  return writeZip(new Map(Object.entries(parts).map(([k, v]) => [k, v.replace(/\n/g, eol)])), 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
}

describe('a table whose headers have two lines', () => {
  for (const [name, eol] of [['CR LF', '\r\n'], ['CR', '\r'], ['LF', '\n']]) {
    test(`computes from a file with ${name}, and so does what is saved of it`, async () => {
      const first = await openBook(await orders(eol))
      await first.engine.call('xlsx.addRow', [0, 'Orders'])
      await first.engine.call('xlsx.set', [0, [{ r: 4, c: 1, input: '2' }, { r: 4, c: 2, input: '3' }]])
      for (const o of [first, await openBook((await first.save()).blob)]) {
        const shown = await Promise.all([1, 2, 3, 4].map((r) => o.shown(0, r, 3)))
        expect([...shown, await o.shown(0, 1, 5), await o.shown(0, 3, 5), await o.shown(0, 3, 6)]).toEqual(['25', '24', '40', '6', '95', '10', '3'])
        expect(await o.formula(0, 1, 3)).toBe('=Orders[@[Unit\nprice]]*Orders[@Qty]')
        expect(((await o.engine.call('xlsx.cell', [0, 0, 1])) as { value: string }).value).toBe('Unit\nprice')
      }
    })
  }

  test('the column renamed is renamed in the formulas of the file too', async () => {
    const o = await openBook(await orders('\r\n'))
    await o.set(0, 'B1', 'Price')
    expect([await o.formula(0, 1, 3), await o.shown(0, 1, 3)]).toEqual(['=Orders[@Price]*Orders[@Qty]', '25'])
    expect(await (await o.save()).text('xl/tables/table1.xml')).toContain('Orders[[#This Row],[Price]]*Orders[[#This Row],[Qty]]')
  })

  // Excel writes the returns of a header `_x000D_`, in its formulas as well; `_x005F_x0041_` is the text "_x0041_"
  test('computes with a return in a header, spelled as Excel does in the header, the column and the formulas', async () => {
    let o = await openBook(await orders('\r\n', 'Unit_x000D_\nprice', 'Unit_x000D__x000a_price'))
    await o.set(0, 'H1', '=LEN("_x0041_")')
    await o.set(0, 'H3', '=1+\r\nLEN("a\r\nb")')
    await o.set(0, 'H2', '=MAX(Orders[Unit\r\nprice])')
    await o.engine.call('xlsx.addRow', [0, 'Orders'])
    await o.engine.call('xlsx.set', [0, [{ r: 4, c: 1, input: '2' }, { r: 4, c: 2, input: '3' }]])
    for (const again of [true, false]) {
      expect(await Promise.all([o.shown(0, 1, 3), o.shown(0, 4, 3), o.shown(0, 1, 5), o.shown(0, 3, 5), o.shown(0, 0, 7), o.shown(0, 1, 7), o.shown(0, 2, 7), o.formula(0, 2, 7)])).toEqual(['25', '6', '95', '11', '7', '20', '5', '=1+\nLEN("a\r\nb")'])
      if (!again) break
      const saved = await o.save()
      const sheet = await saved.text('xl/worksheets/sheet1.xml')
      expect(sheet).toContain('LEN("_x005F_x0041_")')
      expect(sheet).toContain('Orders[Unit_x000D_\nprice]')
      // (Excel opens no file with a return between the parts of a formula)
      expect(sheet).toContain('>1+\nLEN("a_x000D_\nb")<')
      expect(await saved.text('xl/tables/table1.xml')).toContain('name="Unit_x000D__x000a_price"')
      o = await openBook(saved.blob)
    }
    await o.set(0, 'B1', 'Price')
    expect(await (await o.save()).text('xl/tables/table1.xml')).toContain('Orders[[#This Row],[Price]]*Orders[[#This Row],[Qty]]')
  })

  // (Excel gives 95 and 30.5 for the two names)
  test('names and the formula of a totals row spell a return as the cells do', async () => {
    const names = '<definedNames><definedName name="Prices">Orders[Unit_x000D_\nprice]</definedName><definedName name="Text">LEN("_x005F_x0041_a_x000D_")</definedName></definedNames>'
    const parts = await unzip(await orders('\r\n', 'Unit_x000D_\nprice', 'Unit_x000D__x000a_price'))
    const all = new Map<string, string>()
    for (const n of ['[Content_Types].xml', '_rels/.rels', 'xl/workbook.xml', 'xl/_rels/workbook.xml.rels', 'xl/worksheets/_rels/sheet1.xml.rels', 'xl/worksheets/sheet1.xml', 'xl/tables/table1.xml']) all.set(n, await parts.text(n))
    const total = 'SUM(Orders[Unit_x000D_\nprice])/2'
    all.set('xl/workbook.xml', all.get('xl/workbook.xml')!.replace('</sheets>', `</sheets>${names}`))
    all.set('xl/worksheets/sheet1.xml', all.get('xl/worksheets/sheet1.xml')!.replace('</sheetData>', `<row r="5"><c r="B5"><f>${total}</f></c></row></sheetData>`))
    all.set('xl/tables/table1.xml', all.get('xl/tables/table1.xml')!.replace('ref="A1:D4" totalsRowShown="0"', 'ref="A1:D5" totalsRowCount="1"').replace(/(name="Unit_x000D__x000a_price")\/>/, `$1 totalsRowFunction="custom"><totalsRowFormula>${total}</totalsRowFormula></tableColumn>`))
    let o = await openBook(await writeZip(all, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'))
    await o.set(0, 'H1', '=SUM(Prices)')
    await o.set(0, 'H2', '=Text')
    for (const again of [true, false]) {
      expect(await Promise.all([o.shown(0, 0, 7), o.shown(0, 1, 7), o.shown(0, 4, 1)])).toEqual(['30.5', '9', '15.25'])
      if (!again) break
      // (the same formula once more says nothing new)
      await o.set(0, 'B5', '=SUM(Orders[Unit\r\nprice])/2')
      const saved = await o.save()
      expect(await saved.text('xl/tables/table1.xml')).toBe(all.get('xl/tables/table1.xml')!)
      o = await openBook(saved.blob)
    }
    await o.set(0, 'B5', '=MAX(Orders[Unit\r\nprice])*2')
    await o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 0, name: 'Sales' }])
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
    const last = await o.save()
    expect(await last.text('xl/tables/table1.xml')).toContain('MAX(Orders[Unit_x000D_\nprice])*2')
    const listed = await last.text('xl/workbook.xml')
    expect(listed).toContain('>Orders[Unit_x000D_\nprice]<')
    expect(listed).toContain('>Orders2[Unit_x000D_\nprice]<')
    expect(listed).toContain('>LEN("_x005F_x0041_a_x000D_")<')
  })

  test('the fingerprint is that of the file with plain line ends', async () => {
    const digests = await Promise.all(['\r\n', '\n'].map(async (eol) => (await DocumentClient.open(await orders(eol), { worker: false })).direct('collab.digest')))
    expect(digests[0]).toBe(digests[1])
  })
})

test('a document with Windows line ends in its text is edited and saved as one with plain ones', async () => {
  const saved = await Promise.all(
    ['\r\n', '\n'].map(async (eol) => {
      const events: { event: string; data: any }[] = []
      const engine = new Engine((event, data) => events.push({ event, data }))
      await engine.open(await bareDocx(`${para('one\ntwo three')}<w:p><w:r><w:t>four\nfive</w:t></w:r></w:p>`.replace(/\n/g, eol)), {})
      await engine.call('docx.start', [])
      const [p] = events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data as Block[]).filter((b): b is Paragraph => b.t === 'p')
      expect(p.runs.map((r) => (r.t === 'text' ? r.text : '')).join('')).toBe('one\ntwo three')
      await engine.call('docx.edit', [{ anchor: p.pid, list: [paraSpec([{ ...p, runs: [...p.runs, { t: 'text', text: ' more', s: {} }], edited: true }])] }])
      return (await unzip((await engine.call('save', [])) as Blob)).text('word/document.xml')
    }),
  )
  expect(saved[0]).toContain('two three more')
  expect(saved[0].replace(/\r\n/g, '\n')).toBe(saved[1])
})
