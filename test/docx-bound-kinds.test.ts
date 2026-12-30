/** Bound lists, dates, check boxes and pictures: the text shown and the value kept are two forms of one value (#1254) */
import { afterEach, describe, expect, test } from 'bun:test'
import { docxToText } from '../src/react/file/text'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { BoundText } from '../src/core/docx/bound'
import { formOf } from '../src/core/docx/bound-values'
import { parseRaw, rootEl } from '../src/core/raw'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { bareDocx } from './docx-builder'
import { clients, openBlob, p, run } from './docx-holds'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const ITEM = '{11111111-2222-3333-4444-555555555555}'
const W14 = 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"'
const bind = (name: string) => `<w:dataBinding w:xpath="/d[1]/${name}[1]" w:storeItemID="${ITEM}"/>`
const control = (name: string, pr: string, content: string) => `<w:sdt><w:sdtPr><w:id w:val="${name.length + name.charCodeAt(0)}"/>${bind(name)}${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
const date = (name: string, shown: string, format = 'd MMMM yyyy', lid = 'en-US', more = '') =>
  control(name, `<w:date w:fullDate="2026-05-04T00:00:00Z"><w:dateFormat w:val="${format}"/><w:lid w:val="${lid}"/>${more}</w:date>`, run(shown))
const SIZES = '<w:listItem w:displayText="Small" w:value="A5"/><w:listItem w:displayText="Large" w:value="A3"/>'
const list = (name: string, shown: string, kind = 'dropDownList') => control(name, `<w:${kind} w:lastValue="A5">${SIZES}</w:${kind}>`, run(shown))
const box = (name: string, shown: string) => control(name, `<w14:checkbox ${W14}><w14:checked w14:val="0"/><w14:checkedState w14:val="2612"/><w14:uncheckedState w14:val="2610"/></w14:checkbox>`, run(shown))

async function open(body: string, data: string, files: Record<string, string> = {}, rels = '') {
  const x = await openBlob(
    await bareDocx(body, {
      files: {
        'customXml/item1.xml': data,
        'customXml/itemProps1.xml': `<ds:datastoreItem ds:itemID="${ITEM}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>`,
        'customXml/_rels/item1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/customXmlProps" Target="itemProps1.xml"/></Relationships>`,
        ...files,
      },
      rels: `<Relationship Id="rIdX" Type="${R}/customXml" Target="../customXml/item1.xml"/>${rels}`,
    }),
  )
  const saved = async () => {
    const zip = await ZipArchive.open(new BlobSource((await x.client.call('save')) as Blob))
    const [item, doc] = await Promise.all(['customXml/item1.xml', 'word/document.xml'].map((n) => zip.text(n)))
    return { item, body: doc }
  }
  return { ...x, saved, shown: () => docxToText(x.st.blocks).trimEnd() }
}

const value = (xml: string, name: string) => new RegExp(`<${name}>([^<]*)</${name}>`).exec(xml)?.[1]

describe('a bound date, list and check box (#1254)', () => {
  const BODY = p(date('until', '4 May 2026')) + p(list('size', 'Small')) + p(box('paid', '☐'))
  const DATA = '<d><until>2026-05-04</until><size>A5</size><paid>false</paid></d>'

  test('what is typed is saved as the value its place keeps, and the control says it too', async () => {
    const x = await open(BODY, DATA)
    await x.over('May', 'June', 0)
    await x.over('Small', 'Large', 1)
    await x.over('☐', '☒', 2)
    const s = await x.saved()
    expect([value(s.item, 'until'), value(s.item, 'size'), value(s.item, 'paid')]).toEqual(['2026-06-04', 'A3', 'true'])
    expect(s.body).toContain('w:fullDate="2026-06-04T00:00:00Z"')
    expect(s.body).toContain('w:lastValue="A3"')
    expect(s.body).toContain('w14:checked w14:val="1"')
    expect(s.body.match(/dataBinding/g)).toHaveLength(3)
    for (let i = 0; i < 3; i++) x.ed.undo()
    await x.settle()
    const back = await x.saved()
    expect([value(back.item, 'until'), value(back.item, 'size'), value(back.item, 'paid')]).toEqual(['2026-05-04', 'A5', 'false'])
    expect(back.body).toContain('w:fullDate="2026-05-04T00:00:00Z"')
  })

  test('the value is shown when the file is opened, in the form of the control; a text that already stands for it stays', async () => {
    const x = await open(p(date('until', 'long ago')) + p(date('until', '04/05/2026', 'dd/MM/yyyy', 'en-GB')) + p(date('until', '?', "dddd d. MMMM yyyy 'r.'", 'pl-PL')) + p(list('size', 'Small')) + p(list('size', 'Huge', 'comboBox')) + p(box('paid', '☐')), '<d><until>2027-01-09T00:00:00Z</until><size>A3</size><paid>1</paid></d>')
    expect(x.shown().split('\n')).toEqual(['9 January 2027', '09/01/2027', 'sobota 9. stycznia 2027 r.', 'Large', 'Large', '☒'])
    const again = await open(p(date('until', '4 may 2026')), DATA)
    expect(again.shown()).toBe('4 may 2026')
  })

  test('the form storeMappedDataAs names', async () => {
    const of = (mapped: string) => date('until', '4 May 2026', 'd MMMM yyyy', 'en-US', `<w:storeMappedDataAs w:val="${mapped}"/>`)
    for (const [mapped, had, now] of [['dateTime', '2026-05-04T00:00:00Z', '2026-06-04T00:00:00Z'], ['date', '2026-05-04', '2026-06-04'], ['text', '4 May 2026', '4 June 2026']]) {
      const x = await open(p(of(mapped)), `<d><until>${had}</until></d>`)
      await x.over('May', 'June', 0)
      expect(value((await x.saved()).item, 'until')).toBe(now)
    }
  })

  test('a text that stands for no value: the control is bound no more, and the value stays', async () => {
    const x = await open(BODY, DATA)
    await x.over('4 May 2026', 'next week', 0)
    await x.over('Small', 'Medium', 1)
    await x.over('☐', 'no', 2)
    const s = await x.saved()
    expect(s.item).toBe(DATA)
    expect(s.body).not.toContain('dataBinding')
    for (const text of ['next week', 'Medium', 'no']) expect(s.body).toContain(`>${text}</w:t>`)
  })

  test('a combo box takes any text as its value, and another control of the same value shows it in its own form', async () => {
    const x = await open(p(list('size', 'Small', 'comboBox')) + p(list('size', 'Small')), DATA)
    await x.over('Small', 'A letter', 0)
    const s = await x.saved()
    expect(value(s.item, 'size')).toBe('A letter')
    // (the list has no item for it)
    expect(s.body).toContain('>Small</w:t>')
    const y = await open(p(date('until', '4 May 2026')) + p(date('until', '05/04/2026', 'MM/dd/yyyy')), DATA)
    await y.over('4 May 2026', '1 July 2026', 0)
    expect((await y.saved()).body).toContain('>07/01/2026</w:t>')
  })

  test('a date no one can read and a format of a thousand parts neither throw nor hang', async () => {
    const x = await open(p(date('until', 'x', 'd'.repeat(5000))) + p(date('until', 'y', 'dMdMdMdMdMdMdMdMdMdMdMdMdMdMdMdM')) + p(date('until', 'z', 'yyyy', 'not a language!')), DATA)
    await x.over('y', '1'.repeat(90), 1)
    expect(value((await x.saved()).item, 'until')).toBe('2026-05-04')
  })

  test('a picture put in a bound picture control is its value', async () => {
    const png = (n: number) => String.fromCharCode(137, 80, 78, 71, n)
    const drawing = (rid: string) => `<w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><wp:docPr id="1" name="P"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="${rid}"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
    const x = await open(p(control('logo', '<w:picture/>', drawing('rIdP'))) + p(run('end')), '<d><logo>AAAA</logo></d>', { 'word/media/image1.png': png(1) }, `<Relationship Id="rIdP" Type="${R}/image" Target="media/image1.png"/>`)
    expect(value((await x.saved()).item, 'logo')).toBe('AAAA')

    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource((await x.client.call('save')) as Blob)))
    const main = 'word/document.xml'
    const bound = (await BoundText.read(pkg, await pkg.rels(main)))!
    bound.item(await pkg.text(main), 0)
    pkg.setPart('word/media/image2.png', new Uint8Array([137, 80, 78, 71, 2]))
    const rid = await pkg.addRel(main, `${R}/image`, 'word/media/image2.png')
    pkg.setPart(main, (await pkg.text(main)).replace('r:embed="rIdP"', `r:embed="${rid}"`))
    await bound.save(pkg, main)
    expect(value(await pkg.text('customXml/item1.xml'), 'logo')).toBe(btoa(png(2)))
  })
})

const form = (format: string, lid = 'en-US') => formOf('date', rootEl(parseRaw(`<w:date><w:dateFormat w:val="${format}"/><w:lid w:val="${lid}"/></w:date>`))!)

describe('date pictures (#1254)', () => {
  test('capital D and Y are day and year', () => {
    expect(form('DD/MM/YYYY', 'en-GB').shown('2026-09-04')).toBe('04/09/2026')
  })

  test('a letter that is not known leaves the text of the file', () => {
    expect(form('yyyy年M月d日(aaa)', 'ja-JP').shown('2026-09-04')).toBeUndefined()
  })

  test('a Chinese month beside its 月 does not say it twice', () => {
    expect(form('yyyy年MMMMd日', 'zh-CN').shown('2026-09-04')).toBe('2026年九月4日')
  })

  test('a format of many spaces does not take for ever over a text that fails it', () => {
    // (each space of the format once tried every share of the spaces of the text: seconds with seven, hours with ten)
    const start = performance.now()
    expect(form(`d${' '.repeat(7)}yyyy`).stored(`1${' '.repeat(80)}x`, '2026-01-01')).toBeUndefined()
    expect(performance.now() - start).toBeLessThan(1000)
  }, 60_000)

  test('a year of two digits keeps its century when the day or the month is changed', () => {
    expect(form('d/M/yy').stored('5/9/26', '1926-09-04')).toBe('1926-09-05')
    expect(form('d/M/yy').stored('5/9/55', '2055-09-04')).toBe('2055-09-05')
    // (another year: as Word takes two digits)
    expect(form('d/M/yy').stored('4/9/27', '1926-09-04')).toBe('2027-09-04')
  })

  test.each([
    ['d MMMM yyyy', 'vi-VN', '4 Tháng Chín 2026', true],
    ['d MMMM yyyy', 'vi-VN', '4 Tháng Mười Hai 2026', false],
    ['d MMMM yyyy', 'es-ES', '4 sep 2026', true],
    ['d MMMM yyyy', 'es-ES', 'viernes, 4 de sep. de 2026', true],
    ['d MMMM yyyy', 'es-ES', 'lunes, 4 de sep. de 2026', false],
    ['d MMMM yyyy', 'es-ES', '4 March 2026', false],
    ['d MMMM yyyy', 'es-ES', '5 sep 2026', false],
    ['d MMMM yyyy', 'es-ES', '4 sep 2025', false],
    ['d MMMM yyyy', 'es-ES', '4 sep 2026 12:00', false],
    ['dd/MM/yyyy', 'en-GB', '09/04/2026', false],
    ['d MMMM yyyy', 'en-US', 'next week', false],
  ])('%s in %s: whether "%s" says 4 September 2026', (format, lid, text, says) => {
    expect(form(format, lid).says!(text, '2026-09-04')).toBe(says)
  })

  test('a text of the file that says the day in other words stays; one that says another day does not', async () => {
    const data = '<d><until>2026-09-04</until><day>2026-09-04</day></d>'
    const x = await open(p(date('until', '4 Tháng Chín 2026', 'd MMMM yyyy', 'vi-VN')) + p(date('day', '5 Tháng Chín 2026', 'd MMMM yyyy', 'vi-VN')), data)
    const [kept, replaced] = x.shown().split('\n')
    expect(kept).toBe('4 Tháng Chín 2026')
    expect(replaced).not.toBe('5 Tháng Chín 2026')
    const s = await x.saved()
    expect(s.item).toBe(data)
    expect(s.body).toContain('>4 Tháng Chín 2026</w:t>')
    expect(s.body.match(/dataBinding/g)).toHaveLength(2)
  })

  test('what is typed counts though a control of another kind shows that text for the value', async () => {
    const x = await open(p(control('until', '<w:text/>', run('x'))) + p(date('until', 'y')), '<d><until>2026-09-04</until></d>')
    expect(x.shown().split('\n')).toEqual(['2026-09-04', '4 September 2026'])
    await x.over('2026-09-04', '4 September 2026', 0)
    expect(value((await x.saved()).item, 'until')).toBe('4 September 2026')
  })
})

describe('a picture that the item part has no room for (#1254)', () => {
  test('is not written: the control stays bound, and the part is read again', async () => {
    const png = (n: number) => String.fromCharCode(137, 80, 78, 71, n)
    const drawing = `<w:r><w:drawing><wp:inline><wp:extent cx="952500" cy="952500"/><wp:docPr id="1" name="P"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rIdP"/></pic:blipFill><pic:spPr/></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
    // (room for the four characters that are there, not for the eight of the new picture)
    const data = `<d><logo>AAAA</logo><more>${'x'.repeat(4_000_000 - 40)}</more></d>`
    const x = await open(p(control('logo', '<w:picture/>', drawing)) + p(run('end')), data, { 'word/media/image1.png': png(1) }, `<Relationship Id="rIdP" Type="${R}/image" Target="media/image1.png"/>`)
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource((await x.client.call('save')) as Blob)))
    const main = 'word/document.xml'
    const bound = (await BoundText.read(pkg, await pkg.rels(main)))!
    bound.item(await pkg.text(main), 0)
    pkg.setPart('word/media/image2.png', new Uint8Array(30))
    const rid = await pkg.addRel(main, `${R}/image`, 'word/media/image2.png')
    pkg.setPart(main, (await pkg.text(main)).replace('r:embed="rIdP"', `r:embed="${rid}"`))
    await bound.save(pkg, main)
    expect(value(await pkg.text('customXml/item1.xml'), 'logo')).toBe('AAAA')
    expect(await pkg.text(main)).toContain('dataBinding')
  })
})

describe('in a room (#1254)', () => {
  test('what one typed is the value in the file each of them saves', async () => {
    const hub = new CollabHub()
    const src = await (await open(p(date('until', '4 May 2026')) + p(list('size', 'Small')), '<d><until>2026-05-04</until><size>A5</size></d>')).client.call('save')
    const join = async (name: string) => {
      const x = await openBlob(src as Blob)
      registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
      return { ...x, collab: startCollab(x.client, { transport: new MemoryTransport(hub), room: 'r', user: { name } }) }
    }
    const [ann, bob] = [await join('Ann'), await join('Bob')]
    const settle = async () => {
      for (let i = 0; i < 500; i++) {
        await new Promise((r) => setTimeout(r, 3))
        await Promise.all([ann, bob].map((c) => c.collab.session.idle()))
        if ([ann, bob].every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && ann.collab.session.rev === bob.collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    await settle()
    await ann.over('May', 'June', 0)
    await bob.over('Small', 'Large', 1)
    await settle()
    for (const c of [ann, bob]) {
      const zip = await ZipArchive.open(new BlobSource((await c.client.call('save')) as Blob))
      const item = await zip.text('customXml/item1.xml')
      expect([value(item, 'until'), value(item, 'size')]).toEqual(['2026-06-04', 'A3'])
    }
    for (const c of [ann, bob]) c.collab.close()
  })
})
