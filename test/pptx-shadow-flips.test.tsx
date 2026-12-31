/** Which way a shadow falls from a shape, a picture or a group that is flipped and turned, as PowerPoint draws it */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DrawItem, Matrix } from '../src/core/draw/types'
import { invert, multiply, rotate, translate } from '../src/core/draw/path'
import { FontBook } from '../src/core/font/book'
import { slidePage } from '../src/core/pptx/draw'
import { boundsOf } from '../src/core/pptx/group-fx'
import { shadowMatrix } from '../src/core/pptx/shadow'
import type { Box, SlideModel } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { SlideView } from '../src/react/pptx/Slide'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const EMU = 9525
const place = (attrs: string, more = '') => `<a:xfrm${attrs}><a:off x="${100 * EMU}" y="${100 * EMU}"/><a:ext cx="${200 * EMU}" cy="${100 * EMU}"/>${more}</a:xfrm>`
/** 10 px to the right and 5 down */
const cast = (more = '') => `<a:effectLst><a:outerShdw dist="${Math.round(Math.hypot(10, 5) * EMU)}" dir="${Math.round((Math.atan2(5, 10) * 180 * 60000) / Math.PI)}"${more}><a:srgbClr val="000000"/></a:outerShdw></a:effectLst>`
const sp = (attrs: string, fx: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="S"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${place(attrs)}<a:prstGeom prst="homePlate"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>${fx}</p:spPr></p:sp>`
const pic = (attrs: string, fx: string) =>
  `<p:pic><p:nvPicPr><p:cNvPr id="2" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${place(attrs)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fx}</p:spPr></p:pic>`
const grp = (attrs: string, fx: string, kid: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${place(attrs, `<a:chOff x="${100 * EMU}" y="${100 * EMU}"/><a:chExt cx="${200 * EMU}" cy="${100 * EMU}"/>`)}${fx}</p:grpSpPr>${kid}</p:grpSp>`

async function slide(tree: string): Promise<SlideModel> {
  const z = { ...SAMPLE }
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + xml.slice(xml.indexOf('</p:spTree>')))
  const engine = new Engine(() => {})
  await engine.open(new Blob([zipSync(z) as BlobPart]), { name: 'a.pptx' })
  return (await engine.call('pptx.slide', [0])) as SlideModel
}
/** where a point of the slide has its shadow: that of the shape, or of the group around it */
async function shadowOf(tree: string): Promise<Matrix> {
  const els = (await slide(tree)).els.filter((e) => e.top !== undefined)
  const [el] = els
  if (el.t !== 'shape' && el.t !== 'pic') throw new Error(el.t)
  const group = el.grpFx?.[0]
  const box: Box = group ? boundsOf(els, group.rot) : el.box
  const at = multiply(rotate(box.rot ?? 0, box.w / 2, box.h / 2), translate(box.x, box.y))
  return multiply(multiply(invert(at)!, shadowMatrix((group ?? el).shadow!, box)), at)
}
const shown = (m: SlideModel) => renderToStaticMarkup(<SlideView model={m} client={{} as DocumentClient} scale={1} live={false} />)
const rounded = (m: number[]) => m.map((v) => +v.toFixed(2) + 0)
const QUARTER = ' rot="5400000"'
const WAYS: [name: string, attrs: string, turning: [number, number]][] = [
  ['as it is', '', [10, 5]],
  ['flipH', ' flipH="1"', [-10, 5]],
  ['flipV', ' flipV="1"', [10, -5]],
  ['both', ' flipH="1" flipV="1"', [-10, -5]],
  // (mirrored first, then turned: x, y becomes -y, x)
  ['turned', QUARTER, [-5, 10]],
  ['flipH, turned', ` flipH="1"${QUARTER}`, [-5, -10]],
  ['flipV, turned', ` flipV="1"${QUARTER}`, [5, 10]],
]

describe('a shadow and flips', () => {
  for (const [what, make] of [
    ['a shape', (attrs: string, fx: string) => sp(attrs, fx)],
    ['a picture', (attrs: string, fx: string) => pic(attrs, fx)],
    ['a shape in a group', (attrs: string, fx: string) => grp(attrs, '', sp('', fx))],
    ['a group', (attrs: string, fx: string) => grp(attrs, fx, sp('', ''))],
  ] as const)
    test(`${what}: mirrored with it and turned; with rotWithShape="0" neither`, async () => {
      const got: Record<string, number[]> = {}
      const want: Record<string, number[]> = {}
      for (const [name, attrs, to] of WAYS) {
        got[name] = rounded((await shadowOf(make(attrs, cast()))).slice(4))
        got[`${name}, still`] = rounded((await shadowOf(make(attrs, cast(' rotWithShape="0"')))).slice(4))
        want[name] = to
        want[`${name}, still`] = [10, 5]
      }
      expect(got).toEqual(want)
    })

  test('a flip of the shape in a flipped group takes that of the group back', async () => {
    expect(rounded((await shadowOf(grp(' flipH="1"', '', sp(' flipH="1"', cast())))).slice(4))).toEqual([10, 5])
  })

  test('a scaled and slanted one is mirrored whole, about the middle of its shape', async () => {
    const slanted = cast(' sx="80000" sy="50000" kx="1200000" ky="600000" algn="bl"')
    const plain = await shadowOf(sp('', slanted))
    for (const [attrs, x, y] of [[' flipH="1"', -1, 1], [' flipV="1"', 1, -1], [' flipH="1" flipV="1"', -1, -1]] as const) {
      const mirror: Matrix = [x, 0, 0, y, x < 0 ? 400 : 0, y < 0 ? 300 : 0]
      const want = rounded(multiply(multiply(mirror, plain), mirror))
      expect(rounded(await shadowOf(sp(attrs, slanted)))).toEqual(want)
      expect(rounded(await shadowOf(grp(attrs, slanted, sp('', ''))))).toEqual(want)
    }
    // (its point is the middle of the lower edge when the file names none: of the upper one, upside down)
    const [, , , d, , f] = await shadowOf(sp(' flipV="1"', cast(' sy="50000"')))
    expect(+(d * 100 + f).toFixed(2)).toBe(95)
  })

  test('an inner shadow is mirrored with its shape, whatever the turn (which comes after)', async () => {
    const inner = cast().replace(/outerShdw/g, 'innerShdw')
    for (const make of [(attrs: string) => sp(attrs, inner), (attrs: string) => pic(attrs, inner), (attrs: string) => grp(attrs, '', sp('', inner))]) {
      const got: Record<string, unknown> = {}
      for (const [name, attrs] of WAYS) {
        const [el] = (await slide(make(attrs))).els.filter((e) => e.top !== undefined)
        const at = (el.t === 'shape' || el.t === 'pic') && el.effects?.inner
        got[name] = at && rounded([at.dx, at.dy])
      }
      expect(got).toEqual({ 'as it is': [10, 5], flipH: [-10, 5], flipV: [10, -5], both: [-10, -5], turned: [10, 5], 'flipH, turned': [-10, 5], 'flipV, turned': [10, -5] })
    }
    // (what lies outside the far side is moved in: the other way)
    expect(shown(await slide(sp(' flipH="1"', inner)))).toContain('<feOffset dx="10" dy="-5"')
  })

  test('a turned group: the same on the page and in a PDF, moved or slanted', async () => {
    // (mirrored, then turned by a quarter: 10 px to the left are 10 up, 5 down are 5 to the left)
    const m = await slide(grp(` flipH="1"${QUARTER}`, cast(), sp('', '')))
    expect(shown(m)).toContain('drop-shadow(-5px -10px ')
    const box = { x: 100, y: 100, w: 200, h: 100 }
    const near = (b: Box) => Object.fromEntries(Object.entries(b).map(([k, v]) => [k, +Number(v).toFixed(6)]))
    expect(near(boundsOf(m.els.filter((e) => e.grpFx), 90))).toEqual({ ...box, rot: 90 })
    // a slanted one is of a copy in a box that is turned as the group is
    expect(shown(await slide(grp(QUARTER, cast(' sy="50000"'), sp('', ''))))).toMatch(/<div style="position:absolute;left:100px;top:100px;width:200px;height:100px;transform:rotate\(90deg\);pointer-events:none">/)
    const page = await slidePage(m, { fonts: new FontBook([]), part: async () => null })
    const drawn = (page.items[0] as Extract<DrawItem, { t: 'group' }>).items.find((it) => it.t === 'group')
    // (the group's space in the slide's: turned about 200, 150)
    expect(drawn?.t === 'group' && rounded(drawn.transform!)).toEqual([0, 1, -1, 0, 250, 50])
  })

  test('on the page and in a PDF', async () => {
    const m = await slide(sp(' flipH="1"', cast()))
    expect(shown(m)).toContain('drop-shadow(-10px 5px ')
    const flat = (items: DrawItem[]): DrawItem[] => items.flatMap((it) => (it.t === 'group' ? [it, ...flat(it.items)] : [it]))
    const page = await slidePage(m, { fonts: new FontBook([]), part: async () => null })
    expect(flat(page.items).some((it) => it.t === 'group' && it.transform?.map((v) => +v.toFixed(1) + 0).join() === '1,0,0,1,-10,5')).toBe(true)
  })
})
