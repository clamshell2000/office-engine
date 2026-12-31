/**
 * What is done to shapes that are only selected: a turned one flipped (#1642), copies over all shapes (#1644)
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { Box, ShapeOp, SlideModel } from '../src/core/pptx/types'
import { DocumentClient } from '../src/core/worker/client'
import { flipBox } from '../src/react/pptx/shapes'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const SLIDE = 'ppt/slides/slide1.xml'
const PX = 9525
const xf = ([x, y, w, h]: number[], attrs = '', ch?: number[]) =>
  `<a:xfrm${attrs}><a:off x="${x * PX}" y="${y * PX}"/><a:ext cx="${w * PX}" cy="${h * PX}"/>${ch ? `<a:chOff x="${ch[0] * PX}" y="${ch[1] * PX}"/><a:chExt cx="${ch[2] * PX}" cy="${ch[3] * PX}"/>` : ''}</a:xfrm>`
interface Spec {
  body?: string
  fit?: string
  made?: string
  attrs?: string
}
const sp = (id: number, at: number[], { body = '', fit = '<a:spAutoFit/>', made, attrs }: Spec = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}">${made ? `<a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="${made}"/></a:ext></a:extLst>` : ''}</p:cNvPr><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xf(at, attrs)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr${body}>${fit}</a:bodyPr><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>S${id}</a:t></a:r></a:p></p:txBody></p:sp>`

/** the sample with `shapes` alone on its first slide */
function deck(shapes: string, after = '') {
  const z = { ...SAMPLE }
  const xml = strFromU8(z[SLIDE])
  z[SLIDE] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + shapes + after + xml.slice(xml.indexOf('</p:spTree>')))
  return new Blob([zipSync(z) as Uint8Array<ArrayBuffer>])
}
const ABC = sp(2, [100, 100, 200, 60]) + sp(3, [140, 120, 200, 60]) + sp(4, [180, 140, 200, 60])

type Client = DocumentClient
const open = (b: Blob) => DocumentClient.open(b, { worker: false })
const shapes = async (c: Client, ...ops: ShapeOp[]) => (await c.call('pptx.shapes', 0, ops))!
const texts = (m: SlideModel) => m.els.flatMap((e) => (e.t === 'shape' && e.top !== undefined && e.text ? [e.text.paras[0].runs[0].text] : []))
const parts = async (c: Client) => unzipSync(new Uint8Array(await (await c.call('save')).arrayBuffer()))
const part = async (c: Client, name: RegExp) => strFromU8(Object.entries(await parts(c)).find(([n]) => name.test(n))![1])

describe('a shape flipped', () => {
  // (what PowerPoint saves after Flip Horizontal and Flip Vertical of shapes that stand so)
  test('is turned the other way, as in a mirror', () => {
    const b: Box = { x: 10, y: 20, w: 30, h: 40 }
    expect(flipBox(b, 'flipH')).toEqual({ ...b, flipH: true })
    expect(flipBox({ ...b, rot: 90 }, 'flipH')).toEqual({ ...b, rot: 270, flipH: true })
    expect(flipBox({ ...b, rot: 90 }, 'flipV')).toEqual({ ...b, rot: 270, flipV: true })
    expect(flipBox({ ...b, rot: 30, flipH: true }, 'flipH')).toEqual({ ...b, rot: 330, flipH: false })
    expect(flipBox({ ...b, rot: 200, flipV: true }, 'flipH')).toEqual({ ...b, rot: 160, flipV: true, flipH: true })
    expect(flipBox({ ...b, rot: -90 }, 'flipH').rot).toBe(90)
  })
  test('twice is as it was', () => {
    for (const rot of [0, 20, 90, 180, 315]) for (const side of ['flipH', 'flipV'] as const) expect(flipBox(flipBox({ x: 0, y: 0, w: 1, h: 1, rot }, side), side).rot).toBe(rot)
  })
})

describe('a copy of a shape', () => {
  test('is over all others; the copies of several stand to each other as those do', async () => {
    const c = await open(deck(ABC))
    expect(texts(await shapes(c, { op: 'duplicate', top: 2 }))).toEqual(['S2', 'S3', 'S4', 'S2'])
    // (the original stays where it was in the reading order, and Undo takes the copy)
    expect(texts((await c.call('pptx.undo', false))!.model!)).toEqual(['S2', 'S3', 'S4'])
    expect(texts(await shapes(c, ...[2, 3, 4].map((top): ShapeOp => ({ op: 'duplicate', top }))))).toEqual(['S2', 'S3', 'S4', 'S2', 'S3', 'S4'])
    c.destroy()
  })
  test('and a shape put in stand before the extension list of the slide', async () => {
    const c = await open(deck(ABC, '<p:extLst><p:ext uri="{x}"/></p:extLst>'))
    await shapes(c, { op: 'duplicate', top: 3 })
    await shapes(c, { op: 'insert', kind: 'rect', box: { x: 1, y: 2, w: 30, h: 40 } })
    expect((await part(c, /slides\/slide1\.xml$/)).replace(/[\s\S]*<\/p:sp>/, '')).toStartWith('<p:extLst><p:ext uri="{x}"/></p:extLst></p:spTree>')
    c.destroy()
  })
})
