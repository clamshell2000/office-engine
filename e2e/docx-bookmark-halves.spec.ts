/** Enter before a heading: a link to it goes to its text, in the file that is saved too (#1261) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = (file: Uint8Array, editable: boolean) =>
  viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(file).toString('base64')}`, name: 'rules.docx', editable, ...(editable ? { onSave: true } : {}) }, { viewport: { width: 1200, height: 600 } })

/** whether a line of this text is in view */
const seen = (v: Viewer, text: string) =>
  v.page.evaluate((text) => {
    const line = [...document.querySelectorAll('.de-page-inner p, .de-page-inner [data-pa]')].find((p) => p.textContent!.replace(/[\u200b\n]/g, '') === text)
    const box = line?.getBoundingClientRect()
    return !!box && box.top >= 0 && box.bottom <= innerHeight
  }, text)

test('Enter before a heading, saved: the link to the heading goes to it, not to the empty lines above', async () => {
  const link = '<w:p><w:hyperlink w:anchor="_Ref1"><w:r><w:t>See the rules</w:t></w:r></w:hyperlink></w:p>'
  const head = '<w:p><w:bookmarkStart w:id="1" w:name="_Ref1"/><w:r><w:t>Safety rules</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>'
  const v = await open(new Uint8Array(await (await bareDocx(link + head + para('Wear a helmet.') + para('More.').repeat(60))).arrayBuffer()), true)
  await v.page.locator('.de-page-inner [data-pa="1"]').first().click({ position: { x: 12, y: 8 } })
  await v.page.keyboard.press('Home')
  // (more than a view of empty lines: the first of them and the heading are not seen together)
  for (let i = 0; i < 45; i++) await v.page.keyboard.press('Enter')
  const { bytes } = await v.save()
  const saved = await open(bytes, false)
  expect(await seen(saved, 'Safety rules')).toBe(false)
  await saved.page.locator('a', { hasText: 'See the rules' }).first().click()
  for (let i = 0; i < 60 && !(await seen(saved, 'Safety rules')); i++) await saved.page.waitForTimeout(50)
  expect(await seen(saved, 'Safety rules')).toBe(true)
  expect(saved.errors).toEqual([])
})
