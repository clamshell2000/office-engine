/** A text box linked to a cell (`textlink="$A$1"`) shows what the cell shows, on screen and in the pages (#1157) */
import { expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { rowsToXlsx } from '../src/core/convert'
import { ZipArchive } from '../src/core/zip'
import { BlobSource } from '../src/core/source'
import { rebuildZip } from '../src/core/zipwrite'
import type { SheetDrawing } from '../src/core/xlsx/drawings'
import type { SlideEl } from '../src/core/pptx/types'

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const XDR = 'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const EMU = 9525
const corner = (tag: string, c: number, r: number) => `<xdr:${tag}><xdr:col>${c}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${r}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`
const anchor = (body: string, row: number) => `<xdr:twoCellAnchor>${corner('from', 3, row)}${corner('to', 6, row + 3)}${body}<xdr:clientData/></xdr:twoCellAnchor>`
const sp = (id: number, link: string, text: string) =>
  `<xdr:sp macro="" textlink="${link}"><xdr:nvSpPr><xdr:cNvPr id="${id}" name="Box ${id}"/><xdr:cNvSpPr/></xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${100 * EMU}" cy="${40 * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>` +
  `<xdr:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p><a:pPr algn="ctr"/><a:fld id="{00000000-0000-4000-8000-000000000001}" type="TxLink"><a:rPr lang="en-US" sz="2000" b="1"/><a:t>${text}</a:t></a:fld></a:p></xdr:txBody></xdr:sp>`

async function open(anchors: string) {
  const base = await rowsToXlsx([['old', 'b'], ['c', 'd']], 'Data')
  const zip = await ZipArchive.open(new BlobSource(base))
  const head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
  const sheet = await zip.text('xl/worksheets/sheet1.xml')
  const files = new Map<string, string>([
    ['xl/worksheets/_rels/sheet1.xml.rels', `${head}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/drawing" Target="../drawings/drawing1.xml"/></Relationships>`],
    ['xl/drawings/drawing1.xml', `${head}<xdr:wsDr ${XDR}>${anchors}</xdr:wsDr>`],
    ['xl/worksheets/sheet1.xml', sheet.replace('</worksheet>', `<drawing xmlns:r="${R}" r:id="rId1"/></worksheet>`)],
    ['[Content_Types].xml', (await zip.text('[Content_Types].xml')).replace('</Types>', '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')],
  ])
  const engine = new Engine(() => {})
  await engine.open(await rebuildZip(zip, files, 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'), {})
  await engine.call('xlsx.load', [0])
  const call = (m: string, ...a: unknown[]) => engine.call(m as never, a as never) as Promise<any>
  const els = async (signs?: object) => ((await call('xlsx.drawings', 0, signs)) as SheetDrawing[]).flatMap((d) => d.els!)
  const texts = async (signs?: object) => (await els(signs)).map((e) => textOf(e))
  const set = (c: number, input: string) => call('xlsx.set', 0, [{ r: 0, c, input }], { locale: 'en-US' })
  return { call, els, texts, set }
}

const textOf = (el: SlideEl) => (el.t === 'shape' ? (el.text?.paras.map((p) => p.runs.map((r) => r.text).join('')).join('/') ?? '') : '')

test('the box shows the cell, with the look its own text had', async () => {
  const o = await open(anchor(sp(2, '$A$1', 'saved'), 0))
  expect(await o.texts()).toEqual(['old'])
  await o.set(0, 'new')
  const [el] = await o.els()
  const para = (el as SlideEl & { t: 'shape' }).text!.paras[0]
  expect([textOf(el), para.algn, para.runs[0].b, Math.round(para.runs[0].sz)]).toEqual(['new', 'center', true, 20])
  const pages = JSON.stringify(await o.call('pages.svg'))
  expect([pages.includes('new'), pages.includes('saved')]).toEqual([true, false])
})

test('a number as the cell writes it, with the signs of who reads; an empty cell empties the box', async () => {
  const o = await open(anchor(sp(2, '$A$1', 'saved'), 0))
  await o.set(0, '1234.5')
  await o.call('xlsx.format', 0, { r0: 0, c0: 0, r1: 0, c1: 0 }, { numFmt: '#,##0.00' })
  expect(await o.texts()).toEqual(['1,234.50'])
  expect(await o.texts({ decimal: ',', group: '.' })).toEqual(['1.234,50'])
  await o.set(0, '')
  expect(await o.texts()).toEqual([''])
})

test('links to another sheet and inside a group; a link that names no cell keeps the text of the file', async () => {
  const group = `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="20" name="Group"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>${sp(3, 'Data!$B$1', 'saved')}${sp(4, '$Z$99', 'saved')}</xdr:grpSp>`
  const o = await open(anchor(group, 0) + anchor(sp(5, '#REF!', 'was'), 4) + anchor(sp(6, 'NoSuch!$A$1', 'other'), 8) + anchor(sp(7, '', 'own'), 12))
  expect(await o.texts()).toEqual(['b', '', 'was', 'other', 'own'])
})

test('a row inserted above moves the link with the cell', async () => {
  const o = await open(anchor(sp(2, '$A$1', 'saved'), 3))
  await o.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 })
  expect(await o.texts()).toEqual(['old'])
})
