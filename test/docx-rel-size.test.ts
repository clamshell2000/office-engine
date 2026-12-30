/**
 * Sizes and places said as a share of the page (`wp14:sizeRelH`, `sizeRelV`, `pctPosHOffset`): made of the page of the
 * section the object stands in, with what a group or a text box holds scaled to that, and gone once it is resized here.
 */
import { describe, expect, test } from 'bun:test'
import { OpcPackage } from '../src/core/opc'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { DocxDocument } from '../src/core/docx/parser'
import { readDocx } from '../src/core/docx/layout'
import { placeFloat } from '../src/core/docx/layout/place'
import { fitBlocks, shareOf } from '../src/core/docx/rel-size'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { DEFAULT_PAGE } from '../src/core/docx/types'
import { bareDocx, para } from './docx-builder'

const NS = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:wpg="http://schemas.microsoft.com/office/word/2010/wordprocessingGroup" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
const E = 12700
const xfrm = (x: number, y: number, w: number, h: number, child = '') => `<a:xfrm><a:off x="${x * E}" y="${y * E}"/><a:ext cx="${w * E}" cy="${h * E}"/>${child}</a:xfrm>`
const wsp = (x: number, y: number, w: number, h: number, text: string) =>
  `<wps:wsp><wps:cNvSpPr/><wps:spPr>${xfrm(x, y, w, h)}<a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>${para(text)}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>`
const share = (w: string, h: string, from = ['margin', 'page']) => `<wp14:sizeRelH relativeFrom="${from[0]}"><wp14:pctWidth>${w}</wp14:pctWidth></wp14:sizeRelH><wp14:sizeRelV relativeFrom="${from[1]}"><wp14:pctHeight>${h}</wp14:pctHeight></wp14:sizeRelV>`
/** an anchored drawing of 100 × 50 pt */
const anchor = (graphic: string, sizes: string, pos = '<wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH>') =>
  `<w:p><w:r><w:drawing><wp:anchor ${NS} distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>${pos}<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${100 * E}" cy="${50 * E}"/><wp:wrapTopAndBottom/><wp:docPr id="1" name="o"/><a:graphic><a:graphicData uri="x">${graphic}</a:graphicData></a:graphic>${sizes}</wp:anchor></w:drawing></w:r></w:p>`
const box = wsp(0, 0, 100, 50, 'inside')
const group = `<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr>${xfrm(0, 0, 100, 50, `<a:chOff x="0" y="0"/><a:chExt cx="${100 * E}" cy="${50 * E}"/>`)}</wpg:grpSpPr>${wsp(0, 0, 50, 25, 'one')}${wsp(50, 25, 50, 25, 'two')}</wpg:wgp>`

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  return { client, st, ed }
}
const body = async (file: Blob) => (await ZipArchive.open(new BlobSource(file))).text('word/document.xml')

/** letter paper with margins of 1 inch: 468 pt of text, 792 high */
const open = async (body: string, sectPr?: string) => {
  const blob = await bareDocx(body, sectPr ? { sectPr } : {})
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  return { blob, input: await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)) }
}
const object = (blocks: Block[], at = 0) => (blocks[at] as Paragraph).runs[0] as Extract<Inline, { t: 'box' }>
const landscape = '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/>'

describe('a size as a share of the page', () => {
  test('is made of the margin or the page, and the frame of its text goes with it', async () => {
    const { input } = await open(anchor(box, share('100000', '50000')))
    const x = object(input.blocks)
    expect([x.w, x.h]).toEqual([468, 396])
    expect(x.frames![0].box.w).toBeCloseTo((468 * 4) / 3, 0)
    expect(x.frames![0].box.h).toBeCloseTo((396 * 4) / 3, 0)
    expect(x.drawing!.box.w).toBeCloseTo((468 * 4) / 3, 0)
  })

  test('each relativeFrom', () => {
    const page = { ...DEFAULT_PAGE, ml: 72, mr: 36, mt: 54, mb: 18 }
    expect(['margin', 'page', 'leftMargin', 'rightMargin', 'insideMargin', 'outsideMargin'].map((f) => shareOf(page, f, true))).toEqual([504, 612, 72, 36, 72, 36])
    expect(['margin', 'page', 'topMargin', 'bottomMargin', 'insideMargin', 'outsideMargin'].map((f) => shareOf(page, f, false))).toEqual([720, 792, 54, 18, 54, 18])
  })

  test('0 says none: the extent is the size', async () => {
    const x = object((await open(anchor(box, share('0', '0')))).input.blocks)
    expect([x.w, x.h]).toEqual([100, 50])
  })

  test('the section the anchor is in', async () => {
    const wide = `<w:p><w:pPr><w:sectPr>${landscape}</w:sectPr></w:pPr></w:p>`
    const { input } = await open(anchor(box, share('100000', '50000')) + wide + anchor(box, share('100000', '50000')))
    expect([object(input.blocks).w, object(input.blocks).h]).toEqual([720, 306])
    expect([object(input.blocks, input.blocks.length - 1).w, object(input.blocks, input.blocks.length - 1).h]).toEqual([468, 396])
  })

  test('what a group holds is scaled with it', async () => {
    const x = object((await open(anchor(group, share('100000', '50000')))).input.blocks)
    expect(x.frames!.map((f) => [f.box.x, f.box.y, f.box.w, f.box.h].map(Math.round))).toEqual([[0, 0, 312, 264], [312, 264, 312, 264]])
  })

  test('another page resizes it again, and what a cell holds too', async () => {
    const { input } = await open(anchor(box, share('50000', '50000', ['page', 'page'])))
    const next = fitBlocks(input.blocks, { ...DEFAULT_PAGE, w: 400, h: 600 })
    expect([object(next).w, object(next).h]).toEqual([200, 300])
    expect(fitBlocks(next, { ...DEFAULT_PAGE, w: 400, h: 600 })).toBe(next)
  })

  test('a position as a share of its frame', async () => {
    const pos = '<wp:positionH relativeFrom="page"><mc:AlternateContent><mc:Choice Requires="wp14"><wp14:pctPosHOffset>25000</wp14:pctPosHOffset></mc:Choice><mc:Fallback><wp:posOffset>0</wp:posOffset></mc:Fallback></mc:AlternateContent></wp:positionH>'
    const x = object((await open(anchor(box, '', pos))).input.blocks)
    expect(x.fl!.xPct).toBe(0.25)
    // (px: a quarter of 612 pt)
    expect(placeFloat(x.fl!, x.w, x.h, 0, 100, 0, DEFAULT_PAGE).x).toBeCloseTo(204)
  })

  test('a picture resized here keeps the size given: the share is taken out of the file', async () => {
    const png = Uint8Array.from(atob('iVBORw0KGgoAAAANSUhEUgAAAAIAAAACCAIAAAD91JpzAAAAFklEQVR4nGP8z8DAwMDAxMDAwMDAAAANHQEDasKb6QAAAABJRU5ErkJggg=='), (c) => c.charCodeAt(0))
    const pic = `<pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:blipFill><a:blip r:embed="rImg"/></pic:blipFill><pic:spPr>${xfrm(0, 0, 100, 50)}</pic:spPr></pic:pic>`
    const blob = await bareDocx(anchor(pic, share('100000', '50000')) + para('end'), {
      files: { 'word/media/p.png': png },
      rels: '<Relationship Id="rImg" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/p.png"/>',
    })
    const d = await load(blob)
    const x = (d.st.blocks[0] as Paragraph).runs[0] as Extract<Inline, { t: 'img' }>
    expect(x.fl!.size).toEqual({ w: [1, 'margin'], h: [0.5, 'page'] })
    // (not resized: saved as it is, its shares in it)
    const kept = await body(await d.client.call('save'))
    expect(kept).toContain('wp14:pctWidth')
    d.ed.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 1 } }
    d.ed.setImageSize(200, 100)
    do await new Promise((r) => setTimeout(r, 2))
    while (d.ed.busy)
    const file = await d.client.call('save')
    expect(await body(file)).not.toContain('sizeRel')
    expect(await body(file)).toContain(`<wp:extent cx="${200 * E}" cy="${100 * E}"/>`)
    const again = await load(file)
    const y = (again.st.blocks[0] as Paragraph).runs[0] as Extract<Inline, { t: 'img' }>
    expect([y.w, y.h, y.fl!.size]).toEqual([200, 100, undefined])
    d.client.destroy()
    again.client.destroy()
  })
})
