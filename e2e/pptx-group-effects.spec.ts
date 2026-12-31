/** A group with a shadow, a glow or soft edges: what is no part of them, its text while it is typed and copied, and others at work on it (see also pptx-drawing.spec.ts) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { decodePng } from '../src/core/draw/image'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 23_000 + Math.floor(Math.random() * 1000)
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

const e = (px: number) => px * 9525
const xfrm = (x: number, y: number, w: number, h: number, more = '') => `<a:xfrm><a:off x="${e(x)}" y="${e(y)}"/><a:ext cx="${e(w)}" cy="${e(h)}"/>${more}</a:xfrm>`
const sp = (id: number, x: number, y: number, w: number, h: number, fill: string, t = '', fx = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(x, y, w, h)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fill ? `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill>` : ''}${fx && `<a:effectLst>${fx}</a:effectLst>`}</p:spPr>${t ? `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p></p:txBody>` : ''}</p:sp>`
const group = (fx: string, kids: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="10" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>${xfrm(200, 200, 300, 200, `<a:chOff x="${e(200)}" y="${e(200)}"/><a:chExt cx="${e(300)}" cy="${e(200)}"/>`)}<a:effectLst>${fx}</a:effectLst></p:grpSpPr>${kids}</p:grpSp>`
// 20 px to the right and as far down, black at 50 %, not blurred
const SHADOW = `<a:outerShdw dist="${Math.round(e(20) * Math.SQRT2)}" dir="2700000"><a:srgbClr val="000000"><a:alpha val="50000"/></a:srgbClr></a:outerShdw>`
/** red at the left and above, green at the right and below, over one another in the middle */
const PAIR = sp(2, 200, 200, 180, 120, 'FF0000', 'words') + sp(3, 320, 280, 180, 120, '00FF00')

function deck(tree: string) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + xml.slice(xml.indexOf('</p:spTree>')))
  return Buffer.from(zipSync(z))
}
const open = async (tree: string) => {
  const file = deck(tree)
  const v = await viewer({ src: 'gen/group.pptx', editable: true }, { setup: (v) => v.page.route('**/gen/group.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-top="10"]').first().waitFor({ state: 'attached' })
  return v
}
/** reads the colors of the first slide, by its own px (to the nearest ten) */
async function colors(v: Viewer) {
  const frame = v.page.locator('.de-slide-frame[data-slide="1"]')
  const px = await decodePng(new Uint8Array(await frame.screenshot()))
  const w = await v.page.evaluate(() => parseFloat(document.querySelector<HTMLElement>('.de-slide-frame[data-slide="1"] .de-slide-inner')!.style.width))
  return (x: number, y: number) => {
    const i = (Math.round((y * px.w) / w) * px.w + Math.round((x * px.w) / w)) * px.channels
    return [...px.color.slice(i, i + 3)].map((n) => Math.min(255, Math.round(n / 10) * 10))
  }
}
const point = async (v: Viewer, x: number, y: number) => {
  const box = (await v.page.locator('.de-slide-frame[data-slide="1"]').boundingBox())!
  const w = await v.page.evaluate(() => parseFloat(document.querySelector<HTMLElement>('.de-slide-frame[data-slide="1"] .de-slide-inner')!.style.width))
  return [box.x + (x * box.width) / w, box.y + (y * box.width) / w] as const
}
const MOD = process.platform === 'darwin' ? 'Meta' : 'Control'
const HALF = [130, 130, 130]
const WHITE = [255, 255, 255]

test('the shadow of a shape in the group is not in the shadow and the glow of the group, and lies over them', async () => {
  const red = `<a:outerShdw dist="${e(60)}" dir="5400000"><a:srgbClr val="FF0000"/></a:outerShdw>`
  const kids = sp(2, 200, 200, 180, 120, '0000FF', '', red) + sp(3, 400, 200, 100, 200, '00FF00')
  const v = await open(group(SHADOW, kids))
  let at = await colors(v)
  // under the blue one its own shadow, down to 380; the group's reaches to 340, 20 px further to the right
  for (const [x, y, c] of [[300, 350, [255, 0, 0]], [300, 390, WHITE], [390, 330, HALF], [390, 360, WHITE], [510, 300, HALF]] as const) expect(at(x, y)).toEqual([...c])
  const g = await open(group(`<a:glow rad="${e(20)}"><a:srgbClr val="FF00FF"/></a:glow>`, kids))
  at = await colors(g)
  expect(at(196, 260)[1]).toBeLessThan(100)
  for (const [x, y, c] of [[196, 360, WHITE], [300, 322, [255, 0, 0]], [300, 386, WHITE]] as const) expect(at(x, y)).toEqual([...c])
  // (with soft edges PowerPoint does not draw it at all)
  const s = await open(group(`<a:softEdge rad="${e(10)}"/>`, kids))
  at = await colors(s)
  expect([at(300, 260), at(300, 322), at(300, 350)]).toEqual([[0, 0, 255], WHITE, WHITE])
  for (const x of [v, g, s]) expect(x.errors).toEqual([])
})

test('a text that soft edges take away is seen while it is typed, one with a shadow of a copy has it as typed', async () => {
  const shot = async (v: Viewer) => {
    const at = await colors(v)
    let dark = 0
    for (let x = 205; x < 330; x++) for (let y = 335; y < 365; y++) if (at(x, y)[0] < 60) dark++
    return dark
  }
  const kids = sp(3, 200, 200, 300, 100, '00FF00') + sp(2, 200, 330, 300, 40, '', 'words')
  const v = await open(group(`<a:softEdge rad="${e(10)}"/>`, kids))
  expect(await shot(v)).toBe(0)
  await v.page.locator('.de-slide-frame[data-slide="1"] [data-sid="2"] .de-txt > div').click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowRight' : 'End')
  await v.page.keyboard.type(' and')
  expect(await shot(v)).toBeGreaterThan(20)
  await v.page.keyboard.press('Escape')
  await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  await v.page.waitForFunction(() => document.querySelector('.de-slide-frame[data-slide="1"] [data-sid="2"] .de-txt')?.textContent === 'words and')
  await v.page.keyboard.press('Escape')
  expect(await shot(v)).toBe(0)
  const c = await open(group(SHADOW.replace('dist=', 'sy="90000" dist='), kids))
  await c.page.locator('.de-slide-frame[data-slide="1"] [data-sid="2"] .de-txt > div').click()
  await c.page.locator('.de-txt-edit').waitFor()
  await c.page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowRight' : 'End')
  await c.page.keyboard.type(' and')
  await c.page.waitForFunction(() => document.querySelector('.de-slide-frame[data-slide="1"] .de-cast .de-txt')?.textContent === 'words and')
  for (const x of [v, c]) expect(x.errors).toEqual([])
})

test('a text with a shadow made of a copy is copied and read once', async () => {
  const v = await open(group(SHADOW.replace('dist=', 'sy="90000" dist='), sp(3, 200, 200, 300, 100, '00FF00') + sp(2, 200, 330, 300, 40, '', 'words')))
  expect(await v.page.locator('.de-slide-frame[data-slide="1"] .de-cast .de-txt').count()).toBe(1)
  const got = await v.page.locator('.de-scroll').evaluate((el) => {
    const r = document.createRange()
    r.selectNodeContents(el.querySelector('.de-slide-frame .de-slide-inner')!)
    getSelection()!.removeAllRanges()
    getSelection()!.addRange(r)
    const data = new DataTransfer()
    el.dispatchEvent(new ClipboardEvent('copy', { clipboardData: data, bubbles: true, cancelable: true }))
    return [data.getData('text/plain').trim(), data.getData('text/html').split('words').length - 1]
  })
  expect(got).toEqual(['words', 1])
  expect(v.errors).toEqual([])
})

test('a click between the shapes is for what lies there; the group is moved, taken apart and put together with its shadow', async () => {
  const v = await open(sp(5, 180, 180, 350, 260, 'FFFF00') + group(SHADOW, PAIR))
  const picked = () => v.page.evaluate(() => (document.querySelector('.de-shape-sel') as HTMLElement | null)?.style.left)
  await v.page.mouse.click(...(await point(v, 450, 230)))
  await v.page.locator('.de-shape-sel').waitFor()
  expect(await picked()).toBe('180px')
  const [x, y] = await point(v, 450, 370)
  await v.page.mouse.click(x, y)
  await v.page.waitForFunction(() => (document.querySelector('.de-shape-sel') as HTMLElement).style.left === '200px')
  const [x1, y1] = await point(v, 650, 470)
  await v.page.mouse.move(x, y)
  await v.page.mouse.down()
  await v.page.mouse.move((x + x1) / 2, y, { steps: 3 })
  await v.page.mouse.move(x1, y1, { steps: 3 })
  await v.page.mouse.up()
  await v.page.waitForFunction(() => [...document.querySelectorAll<HTMLElement>('.de-slide-frame[data-slide="1"] [data-top="10"]')].some((el) => Math.abs(parseFloat(el.style.left) - 400) < 2))
  await v.page.keyboard.press('Escape')
  expect((await colors(v))(710, 450)).toEqual(HALF)
  await v.page.mouse.click(x1, y1)
  await v.page.locator('.de-shape-sel').waitFor()
  await v.page.keyboard.press(`${MOD}+Shift+G`)
  await v.page.waitForFunction(() => !document.querySelector('.de-slide-frame[data-slide="1"] .de-grpfx'))
  await v.page.keyboard.press(`${MOD}+z`)
  await v.page.waitForFunction(() => !!document.querySelector('.de-slide-frame[data-slide="1"] .de-grpfx'))
  // (the list of slides shows it too)
  await v.page.waitForFunction(() => !!document.querySelector('.de-thumb .de-grpfx'))
  expect(v.errors).toEqual([])
})

/** the group in a room with Ann, who has the text of its first shape open with the caret at the end, and Bob */
async function room() {
  const id = `g${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: deck(group(SHADOW, PAIR)), headers: { 'X-File-Name': 'sample.pptx' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'shared.pptx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true })
    await v.page.locator('.de-slide-frame[data-slide="1"] .de-grpfx').waitFor({ state: 'attached' })
    return v
  }
  const [ann, bob] = [await join('Ann'), await join('Bob')]
  await ann.page.locator('.de-slide-frame[data-slide="1"] [data-sid="2"] .de-txt > div').click()
  await ann.page.locator('.de-txt-edit').waitFor()
  await ann.page.keyboard.press(process.platform === 'darwin' ? 'Meta+ArrowRight' : 'End')
  const apart = async () => {
    await bob.page.mouse.click(...(await point(bob, 450, 370)))
    await bob.page.locator('.de-shape-sel').waitFor()
    await bob.page.keyboard.press(`${MOD}+Shift+G`)
    await ann.page.waitForFunction(() => !document.querySelector('.de-slide-frame[data-slide="1"] .de-grpfx'))
    await ann.page.waitForTimeout(300)
  }
  const says = (v: Viewer, t: string) => v.page.waitForFunction((t) => document.querySelector('.de-slide-frame[data-slide="1"] [data-sid="2"] .de-txt')?.textContent === t, t)
  return { ann, bob, apart, says }
}

test('a text of the group stays open and is typed on when another takes the group apart', async () => {
  const { ann, bob, apart, says } = await room()
  await ann.page.keyboard.type(' and')
  await says(bob, 'words and')
  await apart()
  await ann.page.keyboard.type(' more')
  for (const v of [ann, bob]) await says(v, 'words and more')
  for (const v of [ann, bob]) expect(v.errors).toEqual([])
})

test('a composition ends where it began when another takes the group apart: what comes next is written there', async () => {
  for (const over of [false, true]) {
    const { ann, bob, apart, says } = await room()
    // "wor|ds", or "wo[rd]s"
    for (const key of ['ArrowLeft', over ? 'Shift+ArrowLeft' : 'ArrowLeft', ...(over ? ['Shift+ArrowLeft'] : [])]) await ann.page.keyboard.press(key)
    await ann.page.waitForTimeout(200)
    const ime = await ann.ctx.newCDPSession(ann.page)
    for (const text of ['に', 'にほ']) await ime.send('Input.imeSetComposition', { text, selectionStart: text.length, selectionEnd: text.length })
    await apart()
    await ime.send('Input.insertText', { text: '日本' })
    for (const v of [ann, bob]) await says(v, over ? 'wo日本s' : 'wor日本ds')
    for (const v of [ann, bob]) expect(v.errors).toEqual([])
  }
})
