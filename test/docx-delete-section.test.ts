/**
 * A section break inside what is deleted goes with it, as in Word: the text before it is then of the section after it.
 * By the keys, suggesting (it goes when accepted), in a room, and in what is saved, headers and footers included.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { DocxDocument } from '../src/core/docx/parser'
import { readDocx } from '../src/core/docx/layout'
import { sectionsOf } from '../src/core/docx/sections'
import { opBackspace, opDelete, opDeleteForward } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para, table, wordPart } from './docx-builder'
import { bodyOf, closeAll, line, load, room, settle, shape } from './docx-copies'

afterEach(closeAll)

const WIDE = '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>'
const TALL = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>'
/** a paragraph a section ends with */
const ends = (text: string, sectPr: string) => para(text, `<w:sectPr>${sectPr}</w:sectPr>`)
/** upright, a wide section of two lines, upright again */
const three = () => bareDocx(para('first') + ends('contents', TALL) + para('figures') + ends('', WIDE) + para('remarks'), { sectPr: TALL })

type Doc = Awaited<ReturnType<typeof load>>
const caret = (pa: number, o: number): Sel => ({ a: { pa: String(pa), o }, f: { pa: String(pa), o } })
const range = (a: number, ao: number, f: number, fo: number): Sel => ({ a: { pa: String(a), o: ao }, f: { pa: String(f), o: fo } })
/** the widths of the pages of the sections of what is saved */
const pages = async (d: Doc) => {
  const file = (await d.client.call('save')) as Blob
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(file)))
  const { blocks, meta } = await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
  return sectionsOf(blocks, meta!).map((s) => s.page.w)
}
const saved = async (d: Doc) => shape(await bodyOf((await d.client.call('save')) as Blob))

describe('a section break in what is deleted', () => {
  test('goes with it: the wide section and its page', async () => {
    const d = await load(await three())
    expect(line(d)).toBe('first contents § figures  § remarks')
    // from the start of the wide section to the start of the text after it
    opDelete(d.ed, range(3, 0, 6, 0))
    expect(line(d)).toBe('first contents § remarks')
    expect(await saved(d)).toBe('first| contents| remarks|')
    expect(await pages(d)).toEqual([612, 612])
    d.ed.undo()
    expect(line(d)).toBe('first contents § figures  § remarks')
    expect(await pages(d)).toEqual([612, 792, 612])
  })

  test('two of them in one selection; the body keeps its own section', async () => {
    const d = await load(await three())
    opDelete(d.ed, range(1, 3, 6, 3))
    expect(line(d)).toBe('first conarks')
    expect(await pages(d)).toEqual([612])
  })

  test('the text before takes the section after it, not the one it had', async () => {
    const d = await load(await three())
    // upright "contents" joined into the wide section
    opDelete(d.ed, range(1, 4, 3, 0))
    expect(line(d)).toBe('first contfigures  § remarks')
    expect(await pages(d)).toEqual([792, 612])
  })

  test('Delete in the empty paragraph that carries one, Backspace after it, Delete before it', async () => {
    const a = await load(await three())
    opDeleteForward(a.ed, caret(4, 0))
    expect(line(a)).toBe('first contents § figures remarks')
    expect(await pages(a)).toEqual([612, 612])

    const b = await load(await three())
    opBackspace(b.ed, caret(6, 0))
    expect(line(b)).toBe('first contents § figures remarks')
    expect(await pages(b)).toEqual([612, 612])
    opBackspace(b.ed, caret(3, 0))
    expect(line(b)).toBe('first contentsfigures remarks')

    const c = await load(await three())
    opDeleteForward(c.ed, caret(1, 8))
    expect(line(c)).toBe('first contentsfigures  § remarks')
    expect(await pages(c)).toEqual([792, 612])
  })

  test('a table last before the break', async () => {
    const d = await load(await bareDocx(para('one') + table([['cell']]) + ends('', WIDE) + para('two'), { sectPr: TALL }))
    opDeleteForward(d.ed, caret(2, 0))
    expect(await pages(d)).toEqual([612])
    expect(await saved(d)).toBe('one| [ cell| ] two|')
    d.ed.undo()
    // and with the table in the selection, from its cell over the break
    opDelete(d.ed, { a: { pa: '1.0.0.0', o: 0 }, f: { pa: '4', o: 0 } })
    expect(await pages(d)).toEqual([612])
  })

  test('select all and Delete leaves one section', async () => {
    const d = await load(await bareDocx(ends('one', WIDE) + table([['cell']]) + ends('two', WIDE) + para('three'), { sectPr: TALL }))
    d.ed.selectAll()
    opDelete(d.ed, d.ed.all()!)
    expect(await pages(d)).toEqual([612])
  })

  test('the first section goes: the headers it gave to the ones after stay', async () => {
    const hdr = '<w:headerReference w:type="default" r:id="rIdH1"/>'
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const blob = await bareDocx(ends('one', hdr + WIDE) + ends('two', WIDE) + para('three'), {
      sectPr: TALL,
      files: { 'word/header1.xml': wordPart('hdr', para('the header')) },
      rels: `<Relationship Id="rIdH1" Type="${R}/header" Target="header1.xml"/>`,
      types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
    })
    // the pages on screen, which go by the blocks: the header is of the section that is first now
    const before = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
    const shown = await readDocx(await DocxDocument.open(before, (await before.mainPart()).path))
    const rest = shown.blocks.slice(shown.blocks.findIndex((b) => b.t === 'sect') + 1)
    expect(sectionsOf(rest, shown.meta!).map((s) => s.hf.header)).toEqual(['rIdH1', 'rIdH1'])
    const d = await load(blob)
    opDelete(d.ed, range(0, 0, 2, 0))
    const xml = await bodyOf((await d.client.call('save')) as Blob)
    expect(xml.match(/r:id="rIdH1"/g)?.length).toBe(1)
    expect(xml.indexOf('rIdH1')).toBeLessThan(xml.lastIndexOf('<w:sectPr'))
    const pkg = new OpcPackage(await ZipArchive.open(new BlobSource((await d.client.call('save')) as Blob)))
    const read = await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path))
    expect(sectionsOf(read.blocks, read.meta!).map((s) => s.hf.header)).toEqual(['rIdH1', 'rIdH1'])
  })
})

// (sections of the same paper without headers of their own have the same XML: which break is left is not told by it)
test('a header of a deleted section stays where the section left looks like one that went', async () => {
  const hdr = '<w:headerReference w:type="default" r:id="rIdH1"/>'
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const d = await load(
    await bareDocx(ends('cover', TALL) + ends('report', hdr + TALL) + para('annex'), {
      sectPr: TALL,
      files: { 'word/header1.xml': wordPart('hdr', para('the header')) },
      rels: `<Relationship Id="rIdH1" Type="${R}/header" Target="header1.xml"/>`,
      types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
    }),
  )
  opDelete(d.ed, range(0, 0, 4, 0))
  expect(line(d)).toBe('annex')
  expect(await bodyOf((await d.client.call('save')) as Blob)).toContain('r:id="rIdH1"')
})

describe('suggesting', () => {
  const suggest = async (src: Blob) => {
    const d = await load(src)
    d.ed.tracking = true
    return d
  }

  test('the break stands until the deletion is accepted, and goes then', async () => {
    const d = await suggest(await three())
    opDelete(d.ed, range(3, 0, 6, 0))
    expect(line(d)).toBe('first contents § figures  § remarks')
    await d.ed.reviewAll(true)
    expect(line(d)).toBe('first contents § remarks')
    expect(await pages(d)).toEqual([612, 612])
    d.ed.undo()
    expect(line(d)).toBe('first contents § figures  § remarks')
  })

  test('rejected, everything is as it was', async () => {
    const d = await suggest(await three())
    opDelete(d.ed, range(3, 0, 6, 0))
    await d.ed.reviewAll(false)
    expect(line(d)).toBe('first contents § figures  § remarks')
    expect(await pages(d)).toEqual([612, 792, 612])
  })

  test('Delete in the empty paragraph that carries a break', async () => {
    const d = await suggest(await three())
    opDeleteForward(d.ed, caret(4, 0))
    await d.ed.reviewAll(true)
    expect(line(d)).toBe('first contents § figures remarks')
    expect(await pages(d)).toEqual([612, 612])
  })
})

describe('in a room', () => {
  test('one deletes the section while another types in it: every copy the same', async () => {
    const { copies, atOnce } = await room(await three())
    const [a, b] = copies
    await atOnce([a, () => opDelete(a.ed, range(3, 0, 6, 0))], [b, () => b.ed.replace(['3'], [b.ed.withRuns(b.ed.para('3')!, [{ t: 'text', text: 'figures typed' }])], caret(3, 0), { label: 'type' })])
    await settle(a, b)
    expect(line(b)).toBe(line(a))
    expect(await saved(b)).toBe(await saved(a))
    expect(await pages(a)).toEqual([612, 612])
  })

  test('accepted by one, the other has no break either', async () => {
    const { copies } = await room(await three())
    const [a, b] = copies
    a.ed.tracking = true
    opDelete(a.ed, range(3, 0, 6, 0))
    await settle(a, b)
    await b.ed.reviewAll(true)
    await settle(a, b)
    expect(line(a)).toBe(line(b))
    expect(await saved(a)).toBe(await saved(b))
    expect(await pages(a)).toEqual([612, 612])
  })
})
