/** Delete on a placeholder with text leaves the empty one, selected; the next Delete takes it (#1741) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const sp = (id: number, ph: string, text: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr><p:ph${ph}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`

async function open() {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const at = 'ppt/slides/slide1.xml', rels = 'ppt/slides/_rels/slide1.xml.rels'
  const xml = strFromU8(z[at])
  z[at] = strToU8(`${xml.slice(0, xml.indexOf('<p:grpSpPr'))}<p:grpSpPr/>${sp(2, ' type="title"', 'Quarter results')}${sp(3, ' idx="1"', 'Revenue')}${xml.slice(xml.indexOf('</p:spTree>'))}`)
  // (Title and Content)
  z[rels] = strToU8(strFromU8(z[rels]).replace(/slideLayout\d+\.xml/, 'slideLayout2.xml'))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/holder.pptx', editable: true }, { setup: (v) => v.page.route('**/gen/holder.pptx', (r) => r.fulfill({ body: file })) })
  await slide(v).getByText('Revenue').waitFor()
  return v
}
const slide = (v: Viewer) => v.page.locator('.de-slide-frame[data-slide="1"]')
/** the shapes of the slide, and what is written in each: its text, or its prompt */
const shapes = (v: Viewer) => slide(v).locator('[data-top]').evaluateAll((els) => els.map((e) => (e.textContent ?? '').replace(/[\u200b•]/g, '') || e.querySelector('[data-placeholder]')?.getAttribute('data-placeholder')))
const until = async (v: Viewer, want: string[]) => {
  for (let i = 0; i < 100 && JSON.stringify(await shapes(v)) !== JSON.stringify(want); i++) await v.page.waitForTimeout(50)
  expect(await shapes(v)).toEqual(want)
}
/** into the text, and out of it: the placeholder is selected */
async function choose(v: Viewer, text: string) {
  await slide(v).getByText(text).click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('Escape')
  await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  await v.page.locator('.de-shape-sel').waitFor()
}

test('the content, then the title: the text goes, the prompt is there; Delete again takes it, Undo brings all back', async () => {
  const v = await open()
  await choose(v, 'Revenue')
  await v.page.keyboard.press('Delete')
  await until(v, ['Quarter results', 'Click to add text'])
  // (the empty one is selected)
  await v.page.locator('.de-shape-sel').waitFor()
  await v.page.keyboard.press('Delete')
  await until(v, ['Quarter results'])
  await choose(v, 'Quarter results')
  await v.page.keyboard.press('Backspace')
  await until(v, ['Click to add title'])
  for (let i = 0; i < 3; i++) await v.page.keyboard.press('ControlOrMeta+z')
  await until(v, ['Quarter results', 'Revenue'])
  expect(v.errors).toEqual([])
})

test('typing goes into the empty one that stays', async () => {
  const v = await open()
  await choose(v, 'Revenue')
  await v.page.keyboard.press('Delete')
  await until(v, ['Quarter results', 'Click to add text'])
  await v.page.locator('.de-shape-sel').waitFor()
  await v.page.keyboard.type('New')
  await until(v, ['Quarter results', 'New'])
  expect(v.errors).toEqual([])
})

test('cut and pasted back: one content, where it was', async () => {
  const v = await open()
  const box = await slide(v).locator('[data-top="3"]').boundingBox()
  await choose(v, 'Revenue')
  await v.page.keyboard.press('ControlOrMeta+c')
  // (a cut waits until the shapes are read)
  for (let i = 0; i < 40 && (await shapes(v)).includes('Revenue'); i++) {
    await v.page.keyboard.press('ControlOrMeta+x')
    await v.page.waitForTimeout(100)
  }
  await until(v, ['Quarter results', 'Click to add text'])
  await v.page.keyboard.press('ControlOrMeta+v')
  await until(v, ['Quarter results', 'Revenue'])
  expect(await slide(v).getByText('Revenue').locator('xpath=ancestor-or-self::*[@data-top]').boundingBox()).toEqual(box)
  expect(v.errors).toEqual([])
})
