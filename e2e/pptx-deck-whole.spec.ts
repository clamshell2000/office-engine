/** A deck of one slide after a deletion (#1387), and a deck without slides (#1269). */
import { expect, test } from 'bun:test'
import { newFile } from '../src/core/blank'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { writeZip, type PartData } from '../src/core/zipwrite'
import { openFile, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

async function twoSlides() {
  const engine = new Engine(() => {})
  await engine.open(await newFile('pptx'), { name: 'a.pptx' })
  await engine.call('pptx.slides', [{ op: 'add', after: 0 }])
  return Buffer.from(await ((await engine.call('save', [])) as Blob).arrayBuffer())
}

/** a template: the masters and layouts, and no slide in the list */
async function noSlides() {
  const zip = await ZipArchive.open(new BlobSource(await newFile('pptx')))
  const out = new Map<string, PartData>()
  for (const e of zip.list()) if (!e.name.endsWith('/')) out.set(e.name, await zip.bytes(e.name))
  out.set('ppt/presentation.xml', (await zip.text('ppt/presentation.xml')).replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, ''))
  return Buffer.from(await (await writeZip(out)).arrayBuffer())
}

const open = async (file: Buffer, name: string, params: Record<string, boolean> = { editable: true }) => {
  const v = await viewer({ src: `gen/${name}.pptx`, onSave: true, ...params }, { setup: (v) => v.page.route(`**/gen/${name}.pptx`, (r) => r.fulfill({ body: file })), wait: false })
  await v.page.locator('.de-slide-inner, .de-noslides').first().waitFor()
  return v
}
const slides = (v: Viewer, n: number) => v.page.waitForFunction((n) => document.querySelector('.de-bar')?.textContent?.includes(` of ${n}`), n)

for (const how of ['key', 'menu', 'toolbar'] as const) {
  test(`Undo by the key brings back the second slide deleted by the ${how}`, async () => {
    const v = await open(await twoSlides(), 'two')
    await v.page.locator('.de-thumb').nth(1).waitFor()
    await v.page.locator('.de-thumb').nth(1).click()
    await slides(v, 2)
    if (how === 'key') await v.page.keyboard.press('Delete')
    else if (how === 'menu') {
      await v.page.locator('.de-thumb').nth(1).click({ button: 'right' })
      await v.page.getByRole('menuitem', { name: 'Delete slide' }).click()
    } else await v.pick('Slide', 'Delete slide')
    await slides(v, 1)
    expect(await v.page.locator('.de-thumb').count()).toBe(0)
    await v.page.keyboard.press('ControlOrMeta+z')
    await slides(v, 2)
    expect(v.errors).toEqual([])
  })
}

test('a template without slides opens, and its first slide is added', async () => {
  const v = await open(await noSlides(), 'none')
  await v.page.locator('.de-noslides').waitFor()
  // (the keys of the slides, a new slide among them, work on nothing)
  await v.page.locator('.de-scroll').focus()
  for (const key of ['F5', 'Shift+F5', 'ArrowRight', 'End', 'Delete', 'ControlOrMeta+a', 'ControlOrMeta+d']) await v.page.keyboard.press(key)
  expect(await v.page.locator('.de-present').count()).toBe(0)
  await v.page.locator('.de-noslides button').click()
  await slides(v, 1)
  await v.page.locator('.de-slide-frame[data-slide="1"] .de-slide-inner').waitFor()
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.locator('.de-noslides').waitFor()
  await v.page.keyboard.press('ControlOrMeta+Shift+z')
  await slides(v, 1)
  const { engine, info } = await openFile((await v.save()).bytes)
  expect(info.pptx!.count).toBe(1)
  const model = (await engine.call('pptx.slide', [0])) as { els: unknown[] }
  expect(model).toBeDefined()
  expect(v.errors).toEqual([])
})

test('a presentation without slides opens for reading, and says so', async () => {
  const v = await open(await noSlides(), 'read', {})
  await v.page.locator('.de-noslides').waitFor()
  expect(await v.page.locator('.de-noslides button').count()).toBe(0)
  expect(await v.page.locator('.de-present-btn').count()).toBe(0)
  expect(await v.page.locator('.de-noslides').innerText()).toContain('No slides')
  expect(v.errors).toEqual([])
})
