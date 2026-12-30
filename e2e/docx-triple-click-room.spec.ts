/** In a room, paragraphs selected with three clicks stay the same ones when somebody adds a line above them (#1316, #1329) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 22_000 + Math.floor(Math.random() * 1000)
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

const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
// (a line break in it: the browser alone would end the selection there)
const two = (a: string, b: string) => `<w:p>${run(a)}<w:r><w:br/></w:r>${run(b)}</w:p>`

/** Ann and Bob in a room with one document; the workers are kept, to ask each for the digest of its copy */
async function pair(touch = false) {
  const id = `t${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: await bareDocx(para('First of it') + two('Second ', 'of it') + two('Third ', 'of it') + para('Fourth of it')), headers: { 'X-File-Name': 'a.docx' } })
  const join = async (user: string) => {
    const v = await viewer(
      { src: `${HTTP}/rooms/${id}/file?base=0`, name: 'a.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true },
      {
        viewport: { width: 1400, height: 800 },
        touch,
        setup: (v) =>
          v.page.addInitScript(() => {
            const kept: Worker[] = ((window as unknown as { kept: Worker[] }).kept = [])
            window.Worker = class extends Worker {
              constructor(...a: ConstructorParameters<typeof Worker>) {
                super(...a)
                kept.push(this)
              }
            }
          }),
      },
    )
    await v.page.locator('.de-collab-live').waitFor()
    return v
  }
  return [await join('Ann'), await join('Bob')] as const
}
const digest = (v: Viewer) =>
  v.page.evaluate(() =>
    Promise.all(
      (window as unknown as { kept: Worker[] }).kept.map(
        (w) =>
          new Promise<string>((done) => {
            const id = 9e8 + Math.floor(Math.random() * 1e6)
            w.addEventListener('message', (e) => e.data?.id === id && done(JSON.stringify(e.data.ok ? e.data.result : e.data)))
            w.postMessage({ id, method: 'collab.digest', args: [] })
          }),
      ),
    ),
  )
const place = async (v: Viewer, text: string) => {
  const b = (await v.page.locator('.de-page-inner [data-pa]', { hasText: text }).first().boundingBox())!
  return [b.x + 20, b.y + 8] as const
}
const selected = (v: Viewer) => v.page.evaluate(() => getSelection()!.toString().replace(/\u200b/g, '').trim().replace(/\s+/g, ' '))
const shows = async (v: Viewer, want: string) => {
  for (let k = 0; k < 60 && (await selected(v)) !== want; k++) await v.page.waitForTimeout(50)
  expect(await selected(v)).toBe(want)
}
/** Bob adds a line above what Ann has selected */
async function above(ann: Viewer, bob: Viewer) {
  await bob.selectText('First of it', 'end')
  await bob.page.keyboard.press('Enter')
  await bob.page.keyboard.type('above')
  await ann.page.waitForFunction(() => [...document.querySelectorAll('.de-page-inner [data-pa]')].some((e) => e.textContent!.includes('above')))
  await ann.page.waitForTimeout(300)
}
async function left(ann: Viewer, bob: Viewer, want: string[]) {
  await ann.page.keyboard.press('Delete')
  await bob.page.waitForFunction(() => !document.querySelector('.de-pages')!.textContent!.includes('Second'))
  await ann.page.waitForTimeout(500)
  for (const v of [ann, bob]) {
    expect((await docxParas((await v.save()).bytes)).map(paraText)).toEqual(want)
    expect(v.errors).toEqual([])
  }
  const of = await digest(ann)
  expect(of.length).toBeGreaterThan(0)
  expect(await digest(bob)).toEqual(of)
}

test('three clicks, Shift and a click, a line added above: Delete takes what was selected, and the line stays', async () => {
  const [ann, bob] = await pair()
  await ann.page.mouse.click(...(await place(ann, 'Second')), { clickCount: 3 })
  await ann.page.waitForTimeout(600)
  await ann.page.keyboard.down('Shift')
  await ann.page.mouse.click(...(await place(ann, 'Third')))
  await ann.page.keyboard.up('Shift')
  await shows(ann, 'Second of it Third of it')
  await above(ann, bob)
  await shows(ann, 'Second of it Third of it')
  await left(ann, bob, ['First of it', 'above', 'Fourth of it'])
})

test('the same with the button still held after the third press', async () => {
  const [ann, bob] = await pair()
  await ann.page.mouse.move(...(await place(ann, 'Second')))
  for (const clickCount of [1, 2, 3]) {
    await ann.page.mouse.down({ clickCount })
    if (clickCount < 3) await ann.page.mouse.up({ clickCount })
  }
  await shows(ann, 'Second of it')
  await above(ann, bob)
  await ann.page.mouse.up({ clickCount: 3 })
  await ann.page.waitForTimeout(300)
  await shows(ann, 'Second of it')
  await left(ann, bob, ['First of it', 'above', 'Third \nof it', 'Fourth of it'])
})

test('the same after three taps on a touch screen', async () => {
  const [ann, bob] = await pair(true)
  const at = await place(ann, 'Second')
  for (let k = 0; k < 3; k++) await ann.page.touchscreen.tap(...at)
  await shows(ann, 'Second of it')
  await above(ann, bob)
  await shows(ann, 'Second of it')
  await left(ann, bob, ['First of it', 'above', 'Third \nof it', 'Fourth of it'])
})
