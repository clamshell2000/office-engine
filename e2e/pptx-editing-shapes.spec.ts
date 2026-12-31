/**
 * Shapes changed while they are only selected: a turned one flipped (#1642)
 */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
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
  const b = (await shape(v, id).boundingBox())!
  await v.page.mouse.click(b.x + b.width / 2, b.y + (middle ? b.height / 2 : 1))
  if (await v.page.locator('.de-txt-edit').count()) await v.page.keyboard.press('Escape')
  await v.page.locator('.de-shape-sel').first().waitFor()
}
const saved = async (v: Viewer) => {
  const { engine } = await openFile((await v.save()).bytes)
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  return { box: (id: number): Box => model.els.find((e) => e.top === id)!.box }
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
