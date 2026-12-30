/** Lines of small text on a slide, and the size a box of it shrinks by (#1265) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const para = (text: string, sz: number) => `<a:p><a:r><a:rPr lang="en-US" sz="${sz}"/><a:t>${text}</a:t></a:r></a:p>`
const box = (id: number, x: number, y: number, h: number, body: string, paras: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="T${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${x * 9525}" y="${y * 9525}"/><a:ext cx="${300 * 9525}" cy="${h * 9525}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square">${body}</a:bodyPr><a:lstStyle/>${paras}</p:txBody></p:sp>`
const cell = (sz: number) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${para('Cell', sz)}</a:txBody><a:tcPr marL="0" marR="0" marT="0" marB="0"/></a:tc>`
const table = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="Tb"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${650 * 9525}" y="0"/><a:ext cx="1905000" cy="114300"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="1905000"/></a:tblGrid><a:tr h="114300">${cell(700)}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

async function open(...shapes: string[]) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + shapes.join('') + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/small.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/small.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('.de-ebar').waitFor()
  return v
}
const at = (v: Viewer, id: number) => v.page.locator(`.de-slide-frame[data-slide="1"] [data-top="${id}"]`)
/** the height of each paragraph of a box as laid out, unscaled */
const heights = (v: Viewer, id: number) => at(v, id).locator('.de-txt > div').evaluateAll((els) => els.map((e) => (e as HTMLElement).offsetHeight))

describe('small text on a slide', () => {
  test('its lines are as far apart as their size says, in a box, in the editor and in a table', async () => {
    const v = await open(box(10, 0, 0, 200, '', [700, 900, 1800].map((sz) => para('Line', sz)).join('')), table)
    // (1.2 times the size, in px: 4/3 px to the point)
    const want = [7, 9, 18].map((pt) => Math.round(pt * 1.2 * (4 / 3)))
    expect((await heights(v, 10)).map((h, i) => Math.abs(h - want[i]) <= 1)).toEqual([true, true, true])
    expect(await at(v, 30).locator('td').evaluate((td) => (td as HTMLElement).offsetHeight)).toBeLessThanOrEqual(13)
    await at(v, 10).click({ position: { x: 8, y: 6 } })
    await v.page.locator('.de-txt-edit').waitFor()
    expect((await heights(v, 10)).map((h, i) => Math.abs(h - want[i]) <= 1)).toEqual([true, true, true])
    expect(v.errors).toEqual([])
  })

  test('a letter typed in a box of small text that shrinks keeps the size that fits', async () => {
    const lines = Array.from({ length: 12 }, (_, i) => para(`Term ${i + 1}: the parties agree on this line`, 1200)).join('')
    const v = await open(box(10, 0, 0, 150, '<a:normAutofit fontScale="62500"/>', lines))
    await at(v, 10).click({ position: { x: 20, y: 6 } })
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.waitForFunction(() => document.activeElement?.classList.contains('de-txt-edit'))
    await v.page.keyboard.press('End')
    await v.page.keyboard.type('.')
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(700)
    const xml = strFromU8(unzipSync((await v.save()).bytes)['ppt/slides/slide1.xml'])
    const scale = Number(/fontScale="(\d+)"/.exec(xml)?.[1] ?? 100000)
    expect(scale).toBeGreaterThanOrEqual(55000)
    expect(v.errors).toEqual([])
  })
})
