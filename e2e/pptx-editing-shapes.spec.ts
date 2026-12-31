/**
 * Shapes changed while they are only selected: a turned one flipped, a comment on one that moves (#1642, #1646)
 */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { DocComment } from '../src/core/comments'
import type { Box, SlideModel } from '../src/core/pptx/types'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const LONG = 'Our plan for the next quarter is to open two stores, hire four people and cut the time to deliver an order by half.'
interface Spec {
  body?: string
  fit?: string
  xfrm?: string
  geom?: string
  text?: string
}
const sp = (id: number, [x, y, w, h]: number[], { body = '', fit = '<a:spAutoFit/>', xfrm = '', geom = 'rect', text = LONG }: Spec = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${xfrm}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="DDEEFF"/></a:solidFill></p:spPr>` +
  `<p:txBody><a:bodyPr${body}>${fit}</a:bodyPr><a:lstStyle/><a:p>${text ? `<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r>` : '<a:endParaRPr lang="en-US"/>'}</a:p></p:txBody></p:sp>`

const open = async (shapes: string) => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.replace(/(<p:grpSpPr[^>]*\/>|<\/p:grpSpPr>)[\s\S]*<\/p:spTree>/, (_, pr) => `${pr}${shapes}</p:spTree>`))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/shapes.pptx', editable: true, onSave: true, me: 'Ann' }, { setup: (v) => v.page.route('**/gen/shapes.pptx', (r) => r.fulfill({ body: file })) })
  await shape(v, 2).waitFor({ state: 'attached' })
  return v
}
const shape = (v: Viewer, id: number) => v.page.locator(`.de-slide-frame[data-slide="1"] [data-top="${id}"]`)
/** clicks the edge of a shape: it is selected, its text not edited */
const select = async (v: Viewer, id: number, middle = false) => {
  const b = (await shape(v, id).first().boundingBox())!
  await v.page.mouse.click(b.x + b.width / 2, b.y + (middle ? b.height / 2 : 1))
  if (await v.page.locator('.de-txt-edit').count()) await v.page.keyboard.press('Escape')
  await v.page.locator('.de-shape-sel').first().waitFor()
}
const css = (id: number) => `.de-slide-frame[data-slide="1"] [data-top="${id}"]`
const saved = async (v: Viewer) => {
  const { engine } = await openFile((await v.save()).bytes)
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  return { box: (id: number): Box => model.els.find((e) => e.top === id)!.box, comments: (await engine.call('comments.list', [])) as DocComment[] }
}

test('a turned arrow points the other way when it is flipped, as in a mirror', async () => {
  const v = await open(sp(2, [300, 200, 200, 80], { geom: 'rightArrow', xfrm: ' rot="5400000"', text: '', fit: '' }) + sp(3, [600, 200, 200, 80], { geom: 'rightArrow', xfrm: ' rot="1800000"', text: '', fit: '' }))
  await select(v, 2, true)
  await v.pick('Rotate', 'Flip horizontally')
  await v.page.waitForFunction(() => /270|-90/.test(document.querySelector<HTMLElement>('.de-slide-frame[data-slide="1"] [data-top="2"]')!.style.transform))
  await select(v, 3, true)
  await v.pick('Rotate', 'Flip vertically')
  await v.page.waitForFunction(() => /330|-30/.test(document.querySelector<HTMLElement>('.de-slide-frame[data-slide="1"] [data-top="3"]')!.style.transform))
  const re = await saved(v)
  expect([re.box(2), re.box(3)]).toMatchObject([{ x: 300, y: 200, rot: 270, flipH: true }, { x: 600, y: 200, rot: 330, flipV: true }])
  expect(v.errors).toEqual([])
})

test('a comment made on a shape goes with it, and Undo brings it back', async () => {
  const v = await open(sp(2, [80, 120, 300, 60], { text: 'Sales' }) + sp(3, [80, 300, 300, 60], { text: 'Hiring' }))
  await select(v, 2)
  await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+Alt+KeyM' : 'Control+Alt+KeyM')
  await v.page.locator('.de-cm-draft textarea').fill('Too low')
  await v.page.locator('.de-cm-draft textarea').press('ControlOrMeta+Enter')
  const pin = v.page.locator('.de-cm-pin')
  await pin.waitFor()
  const off = async () => {
    const [p, s] = [(await pin.boundingBox())!, (await shape(v, 2).boundingBox())!]
    return [Math.round(p.x - s.x), Math.round(p.y - s.y)]
  }
  const was = await off()
  const s = (await shape(v, 2).boundingBox())!
  // (its edge, beside the handle in the middle of that)
  await v.page.mouse.move(s.x + s.width / 4, s.y + 1)
  await v.page.mouse.down()
  await v.page.mouse.move(s.x + s.width / 4 + 60, s.y + 120, { steps: 5 })
  await v.page.mouse.up()
  await v.page.waitForFunction(() => document.querySelector<HTMLElement>('.de-slide-frame[data-slide="1"] [data-top="2"]')!.offsetTop > 200)
  await v.page.waitForTimeout(300)
  expect(await off()).toEqual(was)
  const re = await saved(v)
  const at = re.comments[0].at as { x: number; y: number; on: { shape: number } }
  expect(at.on.shape).toBe(2)
  expect([Math.round(at.x - re.box(2).x), Math.round(at.y - re.box(2).y)]).toEqual([300, 28])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForTimeout(300)
  expect(await off()).toEqual(was)
  expect(v.errors).toEqual([])
})

test('with several shapes selected a comment is made on the last one', async () => {
  const v = await open(sp(2, [80, 120, 300, 60], { text: 'Sales' }) + sp(3, [80, 300, 300, 60], { text: 'Hiring' }))
  await select(v, 2)
  const b = (await shape(v, 3).boundingBox())!
  await v.page.keyboard.down('Shift')
  await v.page.mouse.click(b.x + b.width / 2, b.y + 1)
  await v.page.keyboard.up('Shift')
  await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+Alt+KeyM' : 'Control+Alt+KeyM')
  await v.page.locator('.de-cm-draft textarea').fill('This one')
  await v.page.locator('.de-cm-draft textarea').press('ControlOrMeta+Enter')
  await v.page.locator('.de-cm-pin').waitFor()
  const at = (await saved(v)).comments[0].at as { x: number; y: number; on: { shape: number } }
  expect([at.on.shape, Math.round(at.x), Math.round(at.y)]).toEqual([3, 380, 328])
  expect(v.errors).toEqual([])
})

test('the comment of a shape that is cut and pasted, or of a group that is ungrouped, stays where it is', async () => {
  const group = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="4" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${emu(80)}" y="${emu(320)}"/><a:ext cx="${emu(300)}" cy="${emu(80)}"/><a:chOff x="${emu(80)}" y="${emu(320)}"/><a:chExt cx="${emu(300)}" cy="${emu(80)}"/></a:xfrm></p:grpSpPr>${sp(5, [80, 320, 140, 80], { text: 'One' })}${sp(6, [240, 320, 140, 80], { text: 'Two' })}</p:grpSp>`
  const v = await open(sp(2, [80, 120, 300, 60], { text: 'Sales' }) + group)
  const pins = async () => (await v.page.locator('.de-cm-pin').all()).reduce(async (all, p) => [...(await all), ((b) => [Math.round(b.x), Math.round(b.y)])((await p.boundingBox())!)], Promise.resolve([] as number[][]))
  for (const id of [2, 4]) {
    await select(v, id)
    await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+Alt+KeyM' : 'Control+Alt+KeyM')
    await v.page.locator('.de-cm-draft textarea').fill(`On ${id}`)
    await v.page.locator('.de-cm-draft textarea').press('ControlOrMeta+Enter')
    await v.page.locator('.de-cm-draft').waitFor({ state: 'detached' })
  }
  await v.page.waitForFunction(() => document.querySelectorAll('.de-cm-pin').length === 2)
  const was = await pins()
  await v.page.keyboard.press('Escape')
  await select(v, 2)
  await v.page.keyboard.press('ControlOrMeta+x')
  await v.page.waitForFunction((css) => !document.querySelector(css), css(2))
  await v.page.waitForTimeout(250)
  expect(await pins()).toEqual(was)
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.page.waitForFunction(() => /Sales/.test(document.querySelector('.de-slide-frame[data-slide="1"]')!.textContent!))
  await v.page.waitForTimeout(250)
  expect(await pins()).toEqual(was)
  await select(v, 4)
  await v.page.keyboard.press('ControlOrMeta+Shift+g')
  await v.page.waitForFunction((css) => !document.querySelector(css), css(4))
  await v.page.waitForTimeout(250)
  expect(await pins()).toEqual(was)
  // (and in the file: on the slide, at the top right corner of where the shape and the group were)
  const places = (await saved(v)).comments.map((c) => c.at as { x: number; y: number; on?: unknown }).sort((a, b) => a.y - b.y)
  expect(places.map((p) => [Math.round(p.x), Math.round(p.y), p.on])).toEqual([[380, 148, undefined], [380, 348, undefined]])
  expect(v.errors).toEqual([])
})
