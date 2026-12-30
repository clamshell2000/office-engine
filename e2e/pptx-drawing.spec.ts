/** What a slide's file says of lines, shadows and fills, looked at in the pixels of the page */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { decodePng } from '../src/core/draw/image'
import { png } from '../src/core/pptx/shadow'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const xfrm = (x: number, y: number, w: number, h: number, attrs = '') => `<a:xfrm${attrs}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm>`
const solid = (c: string) => `<a:solidFill><a:srgbClr val="${c}"/></a:solidFill>`
const sp = (id: number, spPr: string, more = '', attrs = '') => `<p:sp${attrs}><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${spPr}</p:spPr>${more}</p:sp>`
const prst = (name: string, av = '') => `<a:prstGeom prst="${name}"><a:avLst>${av}</a:avLst></a:prstGeom>`
const ln = (w: number, inner: string, attrs = '') => `<a:ln w="${emu(w)}"${attrs}>${solid('000000')}${inner}</a:ln>`

/** the sample's first slide with only these shapes, served to the page as a file of its own */
async function open(tree: string, edit?: (z: Record<string, Uint8Array>, xml: string) => string) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  let xml = strFromU8(z['ppt/slides/slide1.xml'])
  xml = xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + xml.slice(xml.indexOf('</p:spTree>'))
  z['ppt/slides/slide1.xml'] = strToU8(edit ? edit(z, xml) : xml)
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/drawing.pptx' }, { setup: (v) => v.page.route('**/gen/drawing.pptx', (r) => r.fulfill({ body: file })) })
  return v
}

/** the slide as pixels: `at(x, y)`, the color at a point of the slide, in the slide's px */
async function pixels(v: Awaited<ReturnType<typeof open>>) {
  const slide = v.page.locator('.de-slide-frame .de-slide').first()
  await slide.waitFor()
  await v.page.waitForFunction(() => !document.querySelector('[data-de-painting]'))
  const box = (await slide.boundingBox())!
  const wide = await slide.evaluate((el) => parseFloat((el.firstElementChild as HTMLElement).style.width))
  const png = await decodePng(new Uint8Array(await slide.screenshot()))
  const k = png.w / wide
  expect(box.width).toBeGreaterThan(100)
  return (x: number, y: number) => {
    const i = (Math.round(y * k) * png.w + Math.round(x * k)) * png.channels
    return [png.color[i], png.color[i + 1], png.color[i + 2]]
  }
}
const dark = (p: number[]) => p[0] + p[1] + p[2] < 200
const white = (p: number[]) => p[0] + p[1] + p[2] > 700

describe('lines of a slide', () => {
  test('a custom dash leaves its gaps, a pointed corner reaches past a round one, an arrow ends in a point', async () => {
    const line = (id: number, y: number, inner: string, attrs = '') => sp(id, xfrm(100, y, 400, 0) + prst('line') + ln(20, inner, attrs))
    // (80 px on, 60 off; then an arrow whose tip is at x = 500; then two triangles with their tops at y = 300)
    const tree =
      line(2, 100, '<a:custDash><a:ds d="400000" sp="300000"/></a:custDash>') +
      line(3, 200, '<a:tailEnd type="triangle"/>') +
      sp(4, xfrm(100, 300, 160, 140) + prst('triangle') + ln(20, '<a:miter lim="800000"/>')) +
      sp(5, xfrm(400, 300, 160, 140) + prst('triangle') + ln(20, '<a:round/>'))
    const v = await open(tree)
    const at = await pixels(v)
    expect(dark(at(140, 100))).toBe(true)
    expect(white(at(210, 100))).toBe(true)
    expect(dark(at(260, 100))).toBe(true)
    // beside the tip, where a line run to the end would show on both sides of the point
    expect(white(at(497, 193))).toBe(true)
    expect(white(at(497, 207))).toBe(true)
    expect(dark(at(480, 200))).toBe(true)
    // above the top of a triangle: the miter's point is 20 px out, the round corner 10
    expect(dark(at(180, 284))).toBe(true)
    expect(white(at(480, 284))).toBe(true)
    expect(v.errors).toEqual([])
  })
})

describe('shadows of a slide', () => {
  const black = '<a:srgbClr val="000000"/>'
  const rect = (id: number, x: number, effects: string, geom = 'rect', fill = solid('9DC3E6')) => sp(id, xfrm(x, 200, 200, 140) + prst(geom) + fill + `<a:effectLst>${effects}</a:effectLst>`)

  test('an inner shadow is on the side its direction names (#1345)', async () => {
    const inner = (dir: number) => `<a:innerShdw blurRad="0" dist="${emu(20)}" dir="${dir * 60000}">${black}</a:innerShdw>`
    const v = await open(rect(2, 100, inner(45)) + rect(3, 400, inner(270)))
    const at = await pixels(v)
    // 45°: right and bottom
    expect(dark(at(290, 270))).toBe(true)
    expect(dark(at(200, 330))).toBe(true)
    expect(dark(at(110, 270))).toBe(false)
    expect(dark(at(200, 210))).toBe(false)
    // 270°: top
    expect(dark(at(500, 210))).toBe(true)
    expect(dark(at(500, 330))).toBe(false)
    expect(v.errors).toEqual([])
  })

  test('a slanted shadow lies flat beside its shape; one of a picture fill, a picture and a text is scaled (#1389)', async () => {
    const flat = `<a:outerShdw sy="23000" kx="-1200000" algn="bl">${black}</a:outerShdw>`
    const double = `<a:outerShdw sy="-100000" algn="bl">${black}</a:outerShdw>`
    const text = '<p:txBody><a:bodyPr lIns="0" tIns="0"/><a:p><a:r><a:rPr lang="en-US" sz="7200" b="1"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:rPr><a:t>MMMM</a:t></a:r></a:p></p:txBody>'
    // (the text's shadow is moved 250 px down, where nothing else is)
    const moved = `<a:outerShdw dist="${emu(250)}" dir="5400000" sx="101000" algn="tl">${black}</a:outerShdw>`
    const v = await open(rect(2, 100, flat) + rect(3, 600, double) + sp(4, xfrm(300, 30, 300, 100) + prst('rect') + `<a:effectLst>${moved}</a:effectLst>`, text))
    const at = await pixels(v)
    // right of the rectangle's foot, where the slanted shadow leans out; not by its middle
    expect(dark(at(315, 325))).toBe(true)
    expect(dark(at(315, 260))).toBe(false)
    // mirrored below the foot
    expect(dark(at(700, 400))).toBe(true)
    // the text's own shape, in black, below the text
    const under = Array.from({ length: 200 }, (_, i) => at(302 + i, 325)).filter(dark).length
    expect(under).toBeGreaterThan(20)
    expect(under).toBeLessThan(190)
    expect(v.errors).toEqual([])
  })
})

/** a picture of four columns: red, green, blue, black, each 50 px wide */
async function columns() {
  const w = 200
  const rows = new Uint8Array(100 * (1 + w * 4))
  for (let y = 0; y < 100; y++) for (let x = 0; x < w; x++) rows.set([[255, 0, 0, 255], [0, 255, 0, 255], [0, 0, 255, 255], [0, 0, 0, 255]][(x / 50) | 0], y * (1 + w * 4) + 1 + x * 4)
  return png(w, 100, rows)
}
const IMAGE = '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/p.png"/>'
const withPicture = (bytes: Uint8Array, bg = '') => (z: Record<string, Uint8Array>, xml: string) => {
  z['ppt/media/p.png'] = bytes
  z['ppt/slides/_rels/slide1.xml.rels'] = strToU8(strFromU8(z['ppt/slides/_rels/slide1.xml.rels']).replace('</Relationships>', `${IMAGE}</Relationships>`))
  return xml.replace('<p:spTree>', `${bg}<p:spTree>`)
}

describe('fills of a slide', () => {
  test('a picture fill moved by a fifth of the box is moved by that (#1393)', async () => {
    const fill = (rect: string) => `<a:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect ${rect}/></a:stretch></a:blipFill>`
    const box = (id: number, x: number, rect: string, geom = 'rect') => sp(id, xfrm(x, 100, 200, 100) + prst(geom) + fill(rect))
    const v = await open(box(2, 100, 'l="20000" r="-20000"') + box(3, 400, 'l="-20000" r="20000"'), withPicture(await columns()))
    const at = await pixels(v)
    // moved right: nothing for 40 px, then red; a strip of the last column is left
    expect(white(at(136, 150))).toBe(true)
    expect(at(146, 150)).toEqual([255, 0, 0])
    expect(at(296, 150)).toEqual([0, 0, 0])
    // moved left: green begins 10 px in; the last 40 px are empty
    expect(at(405, 150)).toEqual([255, 0, 0])
    expect(at(415, 150)).toEqual([0, 255, 0])
    expect(white(at(568, 150))).toBe(true)
    expect(v.errors).toEqual([])
  })

  test('Slide background fill shows the background under the shape, turned or not (#1352)', async () => {
    const bg = '<p:bg><p:bgPr><a:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></a:blipFill><a:effectLst/></p:bgPr></p:bg>'
    // over the picture a white panel, and on it two windows onto the background, one turned and flipped
    const panel = sp(2, xfrm(0, 100, 960, 300) + prst('rect') + solid('FFFFFF'))
    const window = (id: number, x: number, attrs = '') => sp(id, xfrm(x, 200, 160, 80, attrs) + prst('rect'), '', ' useBgFill="1"')
    const v = await open(panel + window(3, 40) + window(4, 600, ' rot="5400000" flipV="1"'), withPicture(await columns(), bg))
    const at = await pixels(v)
    // the background's columns are 320 px wide: red at x < 320, blue from 640, black from 960
    expect(at(100, 240)).toEqual([255, 0, 0])
    // (the turned window spans 640 to 720 across and 160 to 320 down: blue there, as the background is)
    expect(at(660, 170)).toEqual([0, 0, 255])
    expect(at(710, 310)).toEqual([0, 0, 255])
    expect(white(at(620, 240))).toBe(true)
    expect(v.errors).toEqual([])
  })
})

describe('pictures and signs of a slide', () => {
  test('a picture that is only there as SVG is shown (#1398), and a square bullet has its color (#1399)', async () => {
    const svg = '<svg xmlns="http://www.w3.org/2000/svg" width="10" height="10"><rect width="10" height="10" fill="#000"/></svg>'
    const rel = '<Relationship Id="rIdS" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/i.svg"/>'
    const pic = `<p:pic><p:nvPicPr><p:cNvPr id="2" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip><a:extLst><a:ext uri="{96DAC541-7B7A-43D3-8B79-37D633B846F1}"><asvg:svgBlip xmlns:asvg="http://schemas.microsoft.com/office/drawing/2016/SVG/main" r:embed="rIdS"/></a:ext></a:extLst></a:blip><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(100, 100, 100, 100)}${prst('rect')}</p:spPr></p:pic>`
    const list = '<p:txBody><a:bodyPr lIns="0" tIns="0"/><a:p><a:pPr marL="457200" indent="-457200"><a:buClr><a:srgbClr val="903163"/></a:buClr><a:buFont typeface="Wingdings 2"/><a:buChar char="&#xF0A1;"/></a:pPr><a:r><a:rPr lang="en-US" sz="7200"/><a:t>item</a:t></a:r></a:p></p:txBody>'
    const v = await open(pic + sp(3, xfrm(300, 100, 400, 150) + prst('rect'), list), (z, xml) => {
      z['ppt/media/i.svg'] = strToU8(svg)
      z['ppt/slides/_rels/slide1.xml.rels'] = strToU8(strFromU8(z['ppt/slides/_rels/slide1.xml.rels']).replace('</Relationships>', `${rel}</Relationships>`))
      return xml
    })
    await v.page.locator('.de-slide-frame img').first().waitFor()
    await v.page.waitForFunction(() => Array.from(document.querySelectorAll<HTMLImageElement>('.de-slide-frame img')).every((i) => i.complete))
    const at = await pixels(v)
    expect(dark(at(150, 150))).toBe(true)
    // the bullet: no pixel of an emoji's black, some of the theme's plum
    const bullet = Array.from({ length: 30 * 40 }, (_, i) => at(300 + (i % 30), 120 + Math.floor(i / 30) * 2))
    expect(bullet.some((p) => Math.abs(p[0] - 0x90) < 8 && Math.abs(p[1] - 0x31) < 8 && Math.abs(p[2] - 0x63) < 8)).toBe(true)
    expect(bullet.some((p) => p[0] < 40 && p[1] < 40 && p[2] < 40)).toBe(false)
    expect(v.errors).toEqual([])
  })
})

describe('effects of a group (#1164)', () => {
  const rect = (id: number, x: number) => sp(id, xfrm(x, 200, 100, 100) + prst('rect') + solid('9DC3E6'))
  const group = (effects: string, inner: string, x = 100) =>
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${x}" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${emu(x)}" y="${emu(200)}"/><a:ext cx="${emu(200)}" cy="${emu(100)}"/><a:chOff x="${emu(x)}" y="${emu(200)}"/><a:chExt cx="${emu(200)}" cy="${emu(100)}"/></a:xfrm><a:effectLst>${effects}</a:effectLst></p:grpSpPr>${inner}</p:grpSp>`
  const shadow = (attrs = '') => `<a:outerShdw blurRad="0" dist="${emu(20)}" dir="5400000"${attrs}><a:srgbClr val="000000"/></a:outerShdw>`

  test('one shadow of the whole group, a halo around it, and a scaled shadow', async () => {
    // (two shapes with a gap between them; the third group's shadow is half as high again, from the bottom up)
    const tree = group(shadow(), rect(2, 100) + rect(3, 220)) + group(`<a:glow rad="${emu(16)}"><a:srgbClr val="FF0000"/></a:glow>`, rect(4, 400) + rect(5, 500), 400) + group(shadow(' sy="150000" algn="b"'), rect(6, 700) + rect(7, 800), 700)
    const v = await open(tree)
    const at = await pixels(v)
    expect(dark(at(150, 310))).toBe(true)
    expect(dark(at(270, 310))).toBe(true)
    expect(white(at(210, 310))).toBe(true)
    // the halo, left of the group and under it
    const [r, g] = at(396, 250)
    expect(r - g).toBeGreaterThan(40)
    expect(white(at(360, 250))).toBe(true)
    // 150 high, its bottom at the group's, then moved 20 down: from 170 to 320
    expect(dark(at(750, 180))).toBe(true)
    expect(dark(at(850, 310))).toBe(true)
    expect(white(at(750, 160))).toBe(true)
    // a press on a shape of the group still finds it
    expect(await v.page.locator('.de-slide-frame .de-slide').first().evaluate((el) => {
      const r = el.getBoundingClientRect()
      const k = r.width / parseFloat((el.firstElementChild as HTMLElement).style.width)
      return (document.elementFromPoint(r.left + 150 * k, r.top + 250 * k)?.closest('[data-top]') as HTMLElement | null)?.dataset.top
    })).toBe('100')
    expect(v.errors).toEqual([])
  })
})
