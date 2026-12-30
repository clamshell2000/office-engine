/** A paragraph command of the slide editor after a triple click, or Shift+↓: the paragraph selected, not the next one */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const p = (text: string, pPr = '') => `<a:p>${pPr}${text && `<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r>`}</a:p>`
/** the sample's first slide with one text box, of these paragraphs */
function deck(paras: string): Buffer {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  const at = xml.indexOf('<p:grpSpPr')
  const box =
    '<p:grpSpPr/><p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="914400" y="914400"/><a:ext cx="6000000" cy="2400000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>' +
    `<p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody></p:sp>`
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, at) + box + xml.slice(xml.indexOf('</p:spTree>')))
  return Buffer.from(zipSync(z))
}

/** the text box open for editing */
const open = async (paras: string) => {
  const v = await viewer({ src: 'gen/triple.pptx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/triple.pptx', (r) => r.fulfill({ body: deck(paras) })) })
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-top="2"]').click({ position: { x: 20, y: 14 } })
  await v.page.locator('.de-txt-edit').waitFor()
  return v
}
const line = (v: Viewer, k: number) => v.page.locator(`.de-txt-edit [data-pa="${k}"]`)
const triple = async (v: Viewer, k: number) => {
  await line(v, k).click({ clickCount: 3, position: { x: 12, y: 8 } })
  // (the toolbar goes by the selection once the editor has followed it)
  await v.page.waitForFunction((t) => !!getSelection()!.toString() && t.includes(getSelection()!.toString().trim()), await line(v, k).innerText())
  await v.page.waitForTimeout(100)
}
/** what each paragraph of the saved slide says of its alignment, list and level */
const saved = async (v: Viewer) => {
  const { engine } = await openFile((await v.save()).bytes)
  const m = (await engine.call('pptx.slide', [0])) as { els: { t: string; sid?: number; text?: { paras: { algn?: string; buKind?: string; lvl?: number }[] } }[] }
  return m.els.find((e) => e.t === 'shape' && e.text?.paras.length)!.text!.paras.map((p) => [p.algn, p.buKind ?? 'none', p.lvl ?? 0].join(' '))
}
const PLAIN = 'left none 0'
const THREE = p('First paragraph') + p('Second paragraph') + p('Third paragraph')

test('after a triple click a paragraph command changes that paragraph alone (#820)', async () => {
  const v = await open(THREE)
  await triple(v, 0)
  await v.btn('Center').click()
  // (the same selection, kept by the first command)
  await v.btn('Numbered list').click()
  await v.btn('Increase indent').click()
  await triple(v, 1)
  await v.btn('Bulleted list').click()
  expect(await saved(v)).toEqual(['center number 1', 'left bullet 0', PLAIN])
  expect(v.errors).toEqual([])
})

test('Shift+↓ from the start of a line, upwards too, and Tab in a list item (#820)', async () => {
  const bullet = '<a:pPr marL="342900" indent="-342900"><a:buChar char="•"/></a:pPr>'
  const v = await open(p('First paragraph', bullet) + p('Second paragraph', bullet) + p('Third paragraph'))
  const start = (k: number) => line(v, k).click({ position: { x: 1, y: 8 } })
  await triple(v, 0)
  await v.page.keyboard.press('Tab')
  await start(2)
  await v.page.keyboard.press('Shift+ArrowUp')
  await v.page.waitForTimeout(100)
  await v.btn('Align right').click()
  expect(await saved(v)).toEqual(['left bullet 1', 'right bullet 0', PLAIN])
  expect(v.errors).toEqual([])
})

test('select all: every paragraph, an empty last one too, for one command after the other (#820)', async () => {
  const v = await open(p('One') + p('Two') + p(''))
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.waitForTimeout(100)
  await v.btn('Center').click()
  await v.btn('Increase indent').click()
  expect(await saved(v)).toEqual(['center none 1', 'center none 1', 'center none 1'])
  // the browser's own (Edit > Select All), which no key press tells of
  await line(v, 0).click()
  await v.page.evaluate(() => document.execCommand('selectAll'))
  await v.page.waitForTimeout(100)
  await v.btn('Decrease indent').click()
  expect(await saved(v)).toEqual(['center none 0', 'center none 0', 'center none 0'])
  // a triple click on the line before it: that line
  await triple(v, 1)
  await v.btn('Align right').click()
  expect(await saved(v)).toEqual(['center none 0', 'right none 0', 'center none 0'])
  expect(v.errors).toEqual([])
})

test('a triple click selects past a line break and a field, and the paragraph is replaced (#1316)', async () => {
  const run = (t: string) => `<a:r><a:rPr lang="en-US" sz="1800"/><a:t>${t}</a:t></a:r>`
  const v = await open(`<a:p>${run('Line one')}<a:br><a:rPr lang="en-US" sz="1800"/></a:br>${run('line two')}</a:p>` + `<a:p>${run('Slide ')}<a:fld id="{1}" type="slidenum"><a:rPr lang="en-US" sz="1800"/><a:t>1</a:t></a:fld>${run(' of it')}</a:p>` + p('Last paragraph'))
  for (const [k, text] of [
    [0, 'Line one line two'],
    [1, 'Slide 1 of it'],
  ] as const) {
    await line(v, k).click({ clickCount: 3, position: { x: 12, y: 8 } })
    await v.page.waitForFunction((t) => getSelection()!.toString().replace(/\s+/g, ' ').trim() === t, text)
    await v.page.waitForTimeout(600)
  }
  // (Shift and a click go on by whole paragraphs)
  await line(v, 2).click({ modifiers: ['Shift'], position: { x: 30, y: 8 } })
  await v.page.waitForFunction(() => /^Slide 1 of it\s+Last paragraph\s*$/.test(getSelection()!.toString()))
  await v.page.waitForTimeout(600)
  await line(v, 0).click({ clickCount: 3, position: { x: 12, y: 8 } })
  await v.page.waitForFunction(() => getSelection()!.toString().includes('two'))
  await v.page.keyboard.type('New')
  await v.page.waitForFunction(() => document.querySelector('.de-txt-edit [data-pa="0"]')?.textContent === 'New')
  expect(await line(v, 1).innerText()).toContain('of it')
  expect(v.errors).toEqual([])
})
