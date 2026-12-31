/** A group's shadow, glow and soft edges, of what it shows as one picture (#1164) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { slidePage } from '../src/core/pptx/draw'
import { castEls } from '../src/core/pptx/group-fx'
import { png } from '../src/core/pptx/shadow'
import type { SlideModel } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { SlideView, type SlideEditing } from '../src/react/pptx/Slide'
import { data, dgmFrame, drawing, DRAWING, node, rel } from './smartart-builder'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const e = (px: number) => px * 9525
const xfrm = (x: number, y: number, w: number, h: number, more = '', ch = '') => `<a:xfrm${more}><a:off x="${e(x)}" y="${e(y)}"/><a:ext cx="${e(w)}" cy="${e(h)}"/>${ch}</a:xfrm>`
const same = (x: number, y: number, w: number, h: number) => `<a:chOff x="${e(x)}" y="${e(y)}"/><a:chExt cx="${e(w)}" cy="${e(h)}"/>`
const rect = (id: number, x: number) => `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="R${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(x, 0, 100, 100)}<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></p:spPr></p:sp>`
const group = (id: number, place: string, fx: string, inner: string) => `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${place}${fx}</p:grpSpPr>${inner}</p:grpSp>`
const SHADOW = `<a:effectLst><a:outerShdw dist="${e(10)}" dir="0"><a:srgbClr val="FF0000"/></a:outerShdw></a:effectLst>`
const GLOW = `<a:effectLst><a:glow rad="${e(5)}"><a:srgbClr val="0000FF"/></a:glow></a:effectLst>`

async function open(shapes: string, more: Record<string, Uint8Array> = {}, rels = '') {
  const z = { ...SAMPLE, ...more }
  if (rels) z['ppt/slides/_rels/slide1.xml.rels'] = strToU8(strFromU8(z['ppt/slides/_rels/slide1.xml.rels']).replace('</Relationships>', `${rels}</Relationships>`))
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

test('a direction that turns with the group is mirrored and turned with it (#1164)', async () => {
  const turned = (attrs: string, fx: string) => group(2, xfrm(0, 0, 200, 100, ' rot="5400000" flipH="1"', same(0, 0, 200, 100)), fx.replace('<a:outerShdw', `<a:outerShdw${attrs}`), rect(4, 0) + rect(5, 100))
  // (in the group's own space; on the slide 10 px up, and 10 to the right)
  for (const [attrs, dx, dy, css] of [['', -10, 0, '0px -10px'], [' rotWithShape="0"', 0, -10, '10px 0px']] as const) {
    const { model } = await open(turned(attrs, SHADOW))
    const { shadow, rot } = model.els[0].grpFx![0]
    expect([Math.round(shadow!.dx) + 0, Math.round(shadow!.dy) + 0, rot]).toEqual([dx, dy, 90])
    expect(html(model)).toContain(`drop-shadow(${css} `)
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

/** effects in one list */
const list = (...fx: string[]) => `<a:effectLst>${fx.join('')}</a:effectLst>`
const BLACK = `<a:outerShdw dist="${e(10)}" dir="0"><a:srgbClr val="000000"/></a:outerShdw>`
const RED = BLACK.replace('000000', 'FF0000')
const HALO = `<a:glow rad="${e(6)}"><a:srgbClr val="0000FF"/></a:glow>`
const SOFT = `<a:softEdge rad="${e(5)}"/>`
const INNER = `<a:innerShdw dist="${e(4)}" dir="0"><a:srgbClr val="0000FF"/></a:innerShdw>`
const all = same(0, 0, 200, 100)
const over = (fx: string, inner: string, id = 2) => group(id, xfrm(0, 0, 200, 100, '', all), fx, inner)
const withFx = (fx: string, id = 4, x = 0) => rect(id, x).replace('</p:spPr>', `${fx}</p:spPr>`)
const letters = (id: number, t: string, fill = '') =>
  rect(id, 100).replace(/<a:solidFill>.*<\/a:solidFill>/, fill && `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>`).replace('</p:sp>', `<p:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p></p:txBody></p:sp>`)
const html = (model: SlideModel, editing?: SlideEditing) => renderToStaticMarkup(<SlideView model={model} client={{} as DocumentClient} scale={1} live={false} editing={editing} />)
const count = (s: string, what: string) => s.split(what).length - 1
/** the elements that begin with `tag`, each to its end */
const elements = (s: string, tag: string) =>
  [...s.matchAll(new RegExp(tag, 'g'))].map(({ index }) => {
    let deep = 0
    for (const x of s.slice(index).matchAll(/<(\/?)div\b/g)) if ((deep += x[1] ? -1 : 1) === 0) return s.slice(index, index + x.index)
    return s.slice(index)
  })
const flat = (items: DrawItem[]): DrawItem[] => items.flatMap((it) => (it.t === 'group' ? [it, ...flat(it.items)] : [it]))
/** what a PDF has of the slide's shapes, the page under them left out */
async function drawn({ z, model }: { z: Record<string, Uint8Array>; model: SlideModel }) {
  const page = await slidePage(model, { fonts: new FontBook([]), part: async (n) => z[n] ?? null, onWarning: () => undefined })
  return flat((page.items[0] as Extract<DrawItem, { t: 'group' }>).items.slice(1))
}
/** how many of `items` are painted in the color `c`, as `r,g,b` */
const painted = (items: DrawItem[], c: string) => items.filter((x) => x.t === 'path' && x.fill?.t === 'color' && `${x.fill.color.r},${x.fill.color.g},${x.fill.color.b}` === c).length
/** the sample's slide with a chart: the chart in a group with `fx`, between two shapes */
async function charted(fx: string) {
  const z = { ...SAMPLE }
  const name = Object.keys(z).find((p) => /slides\/_rels/.test(p) && strFromU8(z[p]).includes('charts/chart1.xml'))!.replace('_rels/', '').replace('.rels', '')
  const xml = strFromU8(z[name])
  const frame = /<p:graphicFrame[\s\S]*?<\/p:graphicFrame>/.exec(xml)![0]
  z[name] = strToU8(xml.replace(frame, over(fx, rect(90, 0) + frame + rect(91, 100), 80)))
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
  const model = (await engine.call('pptx.slide', [Number(/slide(\d+)/.exec(name)![1]) - 1])) as SlideModel
  return { z, model: { ...model, els: model.els.filter((el) => el.grpFx) } }
}

test('an inner shadow is not drawn of a group (#1164)', async () => {
  expect((await open(over(list(INNER), rect(4, 0)))).model.els[0].grpFx).toBeUndefined()
  expect(Object.keys((await open(over(list(HALO, INNER), rect(4, 0)))).model.els[0].grpFx![0].effects!)).toEqual(['glow'])
  expect((await open(withFx(list(INNER)))).model.els[0]).toHaveProperty('effects.inner')
})

test('the shadows of what a group holds are not in its shadow and its glow, their glows are (#1164)', async () => {
  for (const inner of [withFx(list(RED)) + rect(5, 100), group(3, xfrm(0, 0, 200, 100, '', all), list(RED), rect(4, 0)) + rect(5, 100)]) {
    const deck = await open(over(list(BLACK, HALO), inner))
    const shown = html(deck.model)
    // one copy for the shadow and one for the glow, each of both shapes and with no red in it, under the shapes
    const copies = elements(shown, '<div class="de-cast"')
    expect(copies.map((c) => [count(c, 'class="de-el"'), count(c.toLowerCase(), '#ff0000'), count(c, 'data-top')])).toEqual([[2, 0, 0], [2, 0, 0]])
    expect(count(shown.toLowerCase(), '#ff0000')).toBe(1)
    expect(shown.lastIndexOf('de-cast')).toBeLessThan(shown.indexOf('data-top='))
    expect(shown.slice(shown.indexOf('de-grpfx')).slice(0, 100)).not.toContain('filter')
    // the PDF has as much of the group's shadow as where nothing in it has one
    expect(painted(await drawn(deck), '0,0,0')).toBe(painted(await drawn(await open(over(list(BLACK, HALO), rect(4, 0) + rect(5, 100)))), '0,0,0'))
  }
  const lit = withFx(list(HALO)) + group(3, xfrm(0, 0, 200, 100, '', all), list(HALO), rect(5, 100))
  expect(html((await open(over(list(BLACK), lit))).model)).not.toContain('de-cast')
  const [copy] = elements(html((await open(over(list(BLACK.replace('dist', 'sy="50000" dist')), lit))).model), '<div class="de-cast"')
  expect(count(copy.toLowerCase(), 'flood-color="#0000ff"')).toBe(2)
  const plain = painted(await drawn(await open(over(list(BLACK), rect(4, 0)))), '0,0,0')
  expect(painted(await drawn(await open(over(list(BLACK), withFx(list(HALO))))), '0,0,0')).toBeGreaterThan(plain)
  expect(painted(await drawn(await open(over(list(BLACK), over(list(HALO), rect(4, 0), 3)))), '0,0,0')).toBeGreaterThan(plain)
})

test('in a group with soft edges no shadow of what it holds is drawn, its own is (#1164)', async () => {
  const inner = withFx(list(RED, HALO)) + group(3, xfrm(0, 0, 200, 100, '', all), list(RED), rect(5, 100))
  const deck = await open(over(list(SOFT, BLACK), inner))
  expect(deck.model.els.map((el) => ['shadow' in el, 'effects' in el, el.grpFx?.length])).toEqual([[false, true, 1], [false, false, 1]])
  expect([count(html(deck.model), 'drop-shadow('), count(html(deck.model), 'de-cast')]).toEqual([1, 0])
  expect(painted(await drawn(deck), '255,0,0')).toBe(0)
  // a group around it with no soft edges leaves the others theirs
  const { model } = await open(over(list(BLACK), over(list(SOFT), withFx(list(RED)), 3) + withFx(list(RED), 5, 100)))
  expect(model.els.map((el) => 'shadow' in el)).toEqual([false, true])
})

test('a chart casts nothing and does not glow, keeps its edges, and stays in its place (#1164)', async () => {
  const deck = await charted(list(BLACK, HALO))
  const shown = html(deck.model)
  expect([count(shown, 'class="de-cast"'), count(shown, '<img')]).toEqual([2, 1])
  for (const copy of elements(shown, '<div class="de-cast"')) expect([count(copy, 'class="de-el"'), count(copy, 'blob:')]).toEqual([2, 0])
  // in the PDF, what lies under the first shape: the slide's background and a shadow of the two shapes alone
  const items = (await drawn(await charted(list(BLACK)))).flatMap((x) => (x.t === 'group' ? [] : x.t === 'path' && x.fill?.t === 'color' ? [x.fill.color.r + x.fill.color.g + x.fill.color.b] : [-1]))
  expect(items.slice(items.indexOf(0), items.indexOf(255))).toEqual([0, 0])
  const soft = elements(html((await charted(list(SOFT))).model), '<div class="de-grpfx"')
  expect(soft.map((s) => [count(s, '<img'), /^[^>]*filter:/.test(s)])).toEqual([[0, true], [1, false], [0, true]])
})

test('SmartArt in a group casts as shapes do: a shadow in it is not in that of the group (#1164)', async () => {
  const deck = async (fx: string, of: string) => {
    const parts = { 'ppt/diagrams/data1.xml': strToU8(data('rDr1')), 'ppt/diagrams/drawing1.xml': strToU8(drawing(node('one', 0).replace('</dsp:spPr>', `${fx}</dsp:spPr>`))) }
    return html((await open(over(list(of), dgmFrame(3, 'rDm1')), parts, rel('rDm1', 'diagramData', '../diagrams/data1.xml') + rel('rDr1', DRAWING, '../diagrams/drawing1.xml'))).model)
  }
  const plain = await deck('', BLACK)
  expect([count(plain, 'de-cast'), count(plain, 'drop-shadow(')]).toEqual([0, 1])
  const red = await deck(list(RED), BLACK)
  const [copy] = elements(red, '<div class="de-cast"')
  expect([count(copy, '>one<'), count(copy.toLowerCase(), '#ff0000'), count(red.toLowerCase(), '#ff0000')]).toEqual([1, 0, 1])
  expect(count((await deck(list(RED), SOFT)).toLowerCase(), '#ff0000')).toBe(0)
})

test('soft edges are off while any text of the group is typed, which they may take away (#1164)', async () => {
  const outlined = letters(7, 'outlined').replace('</p:spPr>', `<a:ln w="${e(1)}"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></p:spPr>`)
  const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="8" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(0, 100, 100, 40).replace(/a:xfrm/g, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="${e(100)}"/></a:tblGrid><a:tr h="${e(40)}"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:rPr lang="en-US"/><a:t>cell</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  const { model } = await open(over(list(SOFT), rect(4, 0) + letters(5, 'bare') + letters(6, 'filled', '00FF00') + outlined + table) + rect(9, 400).replace('</p:sp>', '<p:txBody><a:bodyPr/><a:p><a:r><a:t>out</a:t></a:r></a:p></p:txBody></p:sp>'))
  const typing = (sid: number, cell?: [number, number]) => {
    const el = model.els.find((x) => 'sid' in x && x.sid === sid)
    const shown = html(model, { sid, cell, text: el?.t === 'table' ? el.rows[0].cells[0].text! : (el as { text: SlideEditing['text'] }).text, edit: { root: () => undefined } as unknown as SlideEditing['edit'] })
    return /<div class="de-grpfx" style="([^"]*)"/.exec(shown)![1].includes('filter:url(')
  }
  expect([typing(5), typing(6), typing(7), typing(8, [0, 0]), typing(9)]).toEqual([false, false, false, false, true])
})

test('a copy for the shadow has the same elements while the group has, so that a key draws again only what it changed (#1164)', async () => {
  const { model } = await open(over(list(BLACK), withFx(list(RED)) + rect(5, 50) + rect(6, 100)))
  const typed = model.els.map((el, i) => (i === 1 ? { ...el } : el))
  const [a, b, inner] = [castEls(model.els, 1), castEls(typed, 1), castEls(model.els, 0)]
  expect(a.map((el, i) => el === b[i])).toEqual([true, false, true])
  expect(a.map((el, i) => el === inner[i])).toEqual([false, false, false])
})

test('in the PDF a group casts no darker where its shapes overlap, and its letters and pictures cast what they show (#1164)', async () => {
  const blurred = BLACK.replace('dist', `blurRad="${e(8)}" dist`)
  // (each ring of the blur is drawn whole and then made fainter)
  const items = await drawn(await open(over(list(blurred), rect(4, 0) + rect(5, 50))))
  expect(items.filter((x) => x.t === 'path' && x.fill?.t === 'color' && x.fill.color.g === 0).every((x) => x.t === 'path' && x.fill?.t === 'color' && x.fill.color.a === 1)).toBe(true)
  const glowing = (await drawn(await open(over(list(HALO), letters(5, 'bare'))))).filter((x) => x.t === 'text')
  expect(glowing.filter((x) => x.t === 'text' && x.echo && (x.outline?.width ?? 0) > 0).length).toBeGreaterThan(0)
  // the letters' shadow is as thin as they are, and paler the wider its blur: rings of them would be a dark band
  const cast = async (blur: number) => {
    const all = await drawn(await open(over(list(BLACK.replace('dist', `blurRad="${e(blur)}" dist`)), letters(5, 'bare'))))
    return all.flatMap((x) => (x.t === 'text' && x.echo ? [[x.outline?.width ?? 0, +x.fill.a.toFixed(2)]] : []))
  }
  const [[, sharp], [, near], [, far]] = [...(await cast(0)), ...(await cast(8)), ...(await cast(16))]
  expect([(await cast(16)).length, (await cast(16))[0][0], sharp]).toEqual([1, 0, 1])
  expect(near).toBeLessThan(1)
  expect(far).toBeCloseTo(near / 2, 1)
  // half of this picture is transparent
  const bytes = new Uint8Array(await png(2, 2, new Uint8Array([0, 255, 0, 0, 255, 0, 0, 0, 0, 0, 255, 0, 0, 255, 0, 0, 0, 0])))
  const pic = `<p:pic><p:nvPicPr><p:cNvPr id="6" name="P"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdZ"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(0, 0, 50, 50)}<a:prstGeom prst="rect"/></p:spPr></p:pic>`
  const deck = await open(over(list(blurred), pic), { 'ppt/media/z.png': bytes }, rel('rIdZ', 'image', '../media/z.png'))
  const all = await drawn(deck)
  expect([all.filter((x) => x.t === 'image').length, painted(all, '0,0,0')]).toEqual([2, 0])
})

test('groups in groups, each with a shadow and a glow, are not some times as much to draw at every level (#1164)', async () => {
  const sizes: number[] = []
  let tree = rect(4, 0)
  for (let i = 0; i < 6; i++) sizes.push((await drawn(await open((tree = over(list(BLACK, HALO), tree, 10 + i))))).length)
  expect(sizes[5]).toBeLessThan(15 * sizes[1])
})
