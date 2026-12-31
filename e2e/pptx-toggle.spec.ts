/** Ctrl+B on slides makes text that is bold in part bold whole, a second press takes it off: boxes, tables, selected text (#1784) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const e = (px: number) => px * 9525
const run = (t: string, rPr = '') => `<a:r><a:rPr lang="en-US" sz="1800"${rPr}/><a:t>${t}</a:t></a:r>`
const sp = (id: number, y: number, runs: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${e(100)}" y="${e(y)}"/><a:ext cx="${e(400)}" cy="${e(60)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square"/><a:lstStyle/><a:p>${runs}</a:p></p:txBody></p:sp>`
const cell = (t: string) => `<a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${run(t)}</a:p></a:txBody><a:tcPr/></a:tc>`
/** (the header row is bold by the style of the table) */
const TABLE = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="4" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${e(100)}" y="${e(300)}"/><a:ext cx="${e(400)}" cy="${e(80)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="${e(200)}"/><a:gridCol w="${e(200)}"/></a:tblGrid><a:tr h="${e(40)}">${cell('Item')}${cell('Sum')}</a:tr><a:tr h="${e(40)}">${cell('Tea')}${cell('3')}</a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

async function open() {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  const tree = sp(2, 60, run('Bold', ' b="1"') + run(' then plain')) + sp(3, 160, run('plain')) + TABLE
  z['ppt/slides/slide1.xml'] = strToU8(`${xml.slice(0, xml.indexOf('<p:grpSpPr'))}<p:grpSpPr/>${tree}${xml.slice(xml.indexOf('</p:spTree>'))}`)
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/toggle.pptx', editable: true }, { setup: (v) => v.page.route('**/gen/toggle.pptx', (r) => r.fulfill({ body: file })) })
  await shape(v, 4).first().waitFor({ state: 'attached' })
  return v
}
const shape = (v: Viewer, id: number) => v.page.locator(`.de-slide-frame[data-slide="1"] [data-top="${id}"]`)
/** a click on the frame of the shape: 2 px in from its left side */
async function frame(v: Viewer, id: number, key?: 'Shift') {
  const b = (await shape(v, id).first().boundingBox())!
  if (key) await v.page.keyboard.down(key)
  await v.page.mouse.click(b.x + 2, b.y + b.height / 2)
  if (key) await v.page.keyboard.up(key)
}
/** the text of a shape as drawn, what is bold in brackets */
const drawn = (v: Viewer, id: number) =>
  shape(v, id).first().evaluate((el) => {
    let out = ''
    const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
    for (let n = walk.nextNode(); n; n = walk.nextNode()) {
      const t = n.textContent!.replace(/\u200b/g, '')
      if (t.trim()) out += Number(getComputedStyle(n.parentElement!).fontWeight) >= 600 ? `[${t}]` : t
    }
    return out.replaceAll('][', '')
  })
const shows = async (v: Viewer, id: number, text: string) => {
  for (let i = 0; i < 100 && (await drawn(v, id)) !== text; i++) await v.page.waitForTimeout(50)
  expect(await drawn(v, id)).toBe(text)
}
const pressed = (v: Viewer) => v.btn('Bold').getAttribute('aria-pressed')

test('a selected box that begins bold, and a table with a bold header row', async () => {
  const v = await open()
  await shows(v, 2, '[Bold] then plain')
  await frame(v, 2)
  await v.page.locator('.de-shape-sel').waitFor()
  expect(await pressed(v)).toBe('false')
  await v.page.keyboard.press('ControlOrMeta+b')
  await shows(v, 2, '[Bold then plain]')
  expect(await pressed(v)).toBe('true')
  await v.page.keyboard.press('ControlOrMeta+b')
  await shows(v, 2, 'Bold then plain')

  await shows(v, 4, '[ItemSum]Tea3')
  await frame(v, 4)
  await v.page.keyboard.press('ControlOrMeta+b')
  await shows(v, 4, '[ItemSumTea3]')
  await v.page.keyboard.press('ControlOrMeta+b')
  await shows(v, 4, 'ItemSumTea3')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.press('ControlOrMeta+z')
  await shows(v, 4, '[ItemSum]Tea3')
  expect(v.errors).toEqual([])
})

test('two boxes together, and the text of one that is being edited', async () => {
  const v = await open()
  await frame(v, 2)
  await frame(v, 3, 'Shift')
  await v.page.keyboard.press('ControlOrMeta+b')
  await shows(v, 2, '[Bold then plain]')
  await shows(v, 3, '[plain]')
  await v.page.keyboard.press('ControlOrMeta+z')
  await shows(v, 2, '[Bold] then plain')

  await shape(v, 2).first().getByText('then plain').click()
  await shape(v, 2).locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.btn('Bold').click()
  await shows(v, 2, '[Bold then plain]')
  expect(await pressed(v)).toBe('true')
  await v.btn('Bold').click()
  await shows(v, 2, 'Bold then plain')
  expect(v.errors).toEqual([])
})
