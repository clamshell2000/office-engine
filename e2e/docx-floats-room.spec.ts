/** In a room, what somebody else types above a floating picture moves it on this screen, and changes nothing else */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { floatParts, floatPicture } from '../test/floats-fixtures'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 24_000 + Math.floor(Math.random() * 900)
const HTTP = `http://localhost:${PORT}`
let server: ReturnType<typeof Bun.spawn> | null = null
beforeAll(async () => {
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  for (let i = 0; i < 100; i++) {
    try {
      if ((await fetch(HTTP)).ok) return
    } catch {
      // not listening yet
    }
    await Bun.sleep(100)
  }
  throw new Error('no collaboration server')
})
afterAll(() => server?.kill())

/** where the floating picture is on its page, and the paragraphs' texts */
const state = (v: Viewer) =>
  v.page.evaluate(() => {
    const img = document.querySelector<HTMLElement>('.de-pages .de-float img')!
    const r = img.getBoundingClientRect()
    const p = img.closest<HTMLElement>('.de-page-inner')!.getBoundingClientRect()
    return { x: Math.round(r.x - p.x), y: Math.round(r.y - p.y), floats: document.querySelectorAll('.de-pages .de-float:not(.de-float-mark)').length, frames: document.querySelectorAll('.de-img-sel').length }
  })

test('a paragraph typed above by somebody else moves the picture down, and it stays one picture', async () => {
  const id = `f${Math.random().toString(36).slice(2, 8)}`
  const file = await bareDocx(para('first') + `<w:p>${floatPicture({ w: 3, h: 2, hRel: 'page', x: 14 })}<w:r><w:t>holds the picture</w:t></w:r></w:p>` + para('last'), await floatParts())
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: file, headers: { 'X-File-Name': 'a.docx' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'a.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true })
    await v.page.locator('.de-collab-live').waitFor()
    await v.page.locator('.de-pages .de-float img').first().waitFor()
    return v
  }
  const [ann, bob] = [await join('Ann'), await join('Bob')]
  await ann.page.waitForTimeout(500)
  const before = await state(ann)
  await bob.selectText('first', 'end')
  await bob.page.keyboard.press('Enter')
  await bob.page.keyboard.type('another line')
  await ann.page.locator('.de-pages [data-pa]', { hasText: 'another line' }).waitFor()
  await ann.page.waitForTimeout(500)
  const after = await state(ann)
  expect(after.x).toBe(before.x)
  expect(after.y - before.y).toBeGreaterThan(10)
  expect(after.floats).toBe(1)
  expect(after.frames).toBe(0)
  expect(await state(bob)).toEqual(after)
  expect(ann.errors).toEqual([])
  expect(bob.errors).toEqual([])
})
