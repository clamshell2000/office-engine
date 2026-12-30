/** A group's shadow, glow and soft edges, of what it shows as one picture (#1164) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { slidePage } from '../src/core/pptx/draw'
import type { SlideModel } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { SlideView } from '../src/react/pptx/Slide'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const e = (px: number) => px * 9525
const xfrm = (x: number, y: number, w: number, h: number, more = '', ch = '') => `<a:xfrm${more}><a:off x="${e(x)}" y="${e(y)}"/><a:ext cx="${e(w)}" cy="${e(h)}"/>${ch}</a:xfrm>`
const same = (x: number, y: number, w: number, h: number) => `<a:chOff x="${e(x)}" y="${e(y)}"/><a:chExt cx="${e(w)}" cy="${e(h)}"/>`
const rect = (id: number, x: number) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="R${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(x, 0, 100, 100)}<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></p:spPr></p:sp>`
const group = (id: number, place: string, fx: string, inner: string) => `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${place}${fx}</p:grpSpPr>${inner}</p:grpSp>`
const SHADOW = `<a:effectLst><a:outerShdw dist="${e(10)}" dir="0"><a:srgbClr val="FF0000"/></a:outerShdw></a:effectLst>`
const GLOW = `<a:effectLst><a:glow rad="${e(5)}"><a:srgbClr val="0000FF"/></a:glow></a:effectLst>`

async function open(shapes: string) {
  const z = { ...SAMPLE }
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + shapes + xml.slice(xml.indexOf('</p:spTree>')))
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
  return { z, model: (await engine.call('pptx.slide', [0])) as SlideModel }
}

const nested = group(2, xfrm(0, 0, 300, 100, '', same(0, 0, 300, 100)), SHADOW, group(3, xfrm(0, 0, 200, 100, '', same(0, 0, 200, 100)), GLOW, rect(4, 0) + rect(5, 100)) + rect(6, 200)) + rect(7, 400)

test('each element says which groups with effects hold it, the outermost first (#1164)', async () => {
  const { model } = await open(nested)
  const [a, b, c, out] = model.els
  expect(a.grpFx!.map((g) => [!!g.shadow, !!g.effects])).toEqual([[true, false], [false, true]])
  expect(b.grpFx!.map((g) => g.key)).toEqual(a.grpFx!.map((g) => g.key))
  expect(c.grpFx!.map((g) => g.key)).toEqual([a.grpFx![0].key])
  expect(out.grpFx).toBeUndefined()
  // (the shapes have none of their own)
  expect([a, b, c].map((el) => el.t === 'shape' && (el.shadow ?? el.effects))).toEqual([undefined, undefined, undefined])
})

test('a direction that turns with the group is turned with it (#1164)', async () => {
  const turned = (attrs: string, fx: string) => group(2, xfrm(0, 0, 200, 100, ' rot="5400000" flipH="1"', same(0, 0, 200, 100)), fx.replace('<a:outerShdw', `<a:outerShdw${attrs}`), rect(4, 0) + rect(5, 100))
  for (const [attrs, dx, dy] of [['', 0, 10], [' rotWithShape="0"', 10, 0]] as const) {
    const sh = (await open(turned(attrs, SHADOW))).model.els[0].grpFx![0].shadow!
    expect([Math.round(sh.dx) + 0, Math.round(sh.dy) + 0]).toEqual([dx, dy])
  }
})

test('the screen puts what a group with effects shows in one element (#1164)', async () => {
  const { model } = await open(nested)
  const html = renderToStaticMarkup(<SlideView model={model} client={{} as DocumentClient} scale={1} live={false} />)
  expect(html.match(/class="de-grpfx"/g)?.length).toBe(2)
  expect(html.match(/drop-shadow\(10px 0px/g)?.length).toBe(1)
  expect(html.match(/<filter id="gfx/g)?.length).toBe(1)
})

test('a slanted shadow of a group is of a copy that names no element (#1164)', async () => {
  const slant = SHADOW.replace('<a:outerShdw', '<a:outerShdw sy="50000"')
  const { model } = await open(group(2, xfrm(0, 0, 200, 100, '', same(0, 0, 200, 100)), slant, rect(4, 0) + rect(5, 100)))
  const html = renderToStaticMarkup(<SlideView model={model} client={{} as DocumentClient} scale={1} live={false} />)
  expect(html.match(/de-cast/g)?.length).toBe(1)
  expect(html.match(/data-top=/g)?.length).toBe(2)
})

test('the PDF casts one shadow of the whole group (#1164)', async () => {
  const { z, model } = await open(group(2, xfrm(0, 0, 200, 100, '', same(0, 0, 200, 100)), SHADOW, rect(4, 0) + rect(5, 100)))
  const page = await slidePage(model, { fonts: new FontBook([]), part: async (n) => z[n] ?? null, onWarning: () => undefined })
  const fills: string[] = []
  const walk = (items: DrawItem[]) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items)
      else if (it.t === 'path' && it.fill?.t === 'color') fills.push(`${it.fill.color.r},${it.fill.color.g}`)
    }
  }
  walk(page.items)
  // both shapes of the shadow lie under both shapes: none falls on its neighbour
  expect(fills.filter((c) => c !== '255,255')).toEqual(['255,0', '255,0', '0,255', '0,255'])
})

test('nested groups with shadows are written in proportion to their number, and no deeper than eight (#1164)', async () => {
  const slant = SHADOW.replace('<a:outerShdw', '<a:outerShdw sy="50000"')
  const sizes = async (depth: number) => {
    let tree = rect(4, 0)
    for (let i = 0; i < depth; i++) tree = group(10 + i, '', slant, tree)
    const { z, model } = await open(tree)
    const page = await slidePage(model, { fonts: new FontBook([]), part: async (n) => z[n] ?? null, onWarning: () => undefined })
    const count = (items: DrawItem[]): number => items.reduce((n, it) => n + 1 + (it.t === 'group' ? count(it.items) : 0), 0)
    const html = renderToStaticMarkup(<SlideView model={model} client={{} as DocumentClient} scale={1} live={false} />)
    return { levels: model.els[0].grpFx!.length, pdf: count(page.items), html: html.length }
  }
  const [four, eight, deep] = [await sizes(4), await sizes(8), await sizes(12)]
  expect(eight.pdf).toBeLessThan(4 * four.pdf)
  expect(eight.html).toBeLessThan(4 * four.html)
  expect([four.levels, eight.levels, deep.levels]).toEqual([4, 8, 8])
})
