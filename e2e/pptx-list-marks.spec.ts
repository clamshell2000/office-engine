/**
 * The marks of lists on a slide: the lines keep their distance however large a mark is (#1659), a mark stands at the start
 * of its indent however the text is aligned (#1787), and a number looks as its text (#1783); the same while it is edited
 */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { decodePng } from '../src/core/draw/image'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const RED = '<a:buClr><a:srgbClr val="FF0000"/></a:buClr>'
const DOT = '<a:buFont typeface="Arial"/><a:buChar char="•"/>'
const NUM = '<a:buAutoNum type="arabicPeriod"/>'
const size = (pct: number) => `<a:buSzPct val="${pct * 1000}"/>`
/** a box of 300 px with a list whose marks are red and hang 60 px */
const box = (id: number, x: number, y: number, mark: string, { a = '', line = '', r = '', texts = ['one', 'two', 'three'] } = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(300)}" cy="${emu(160)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0" anchor="t"/><a:lstStyle/>` +
  texts.map((t) => `<a:p><a:pPr marL="${emu(60)}" indent="${emu(-60)}" ${a}>${line}${RED}${mark}</a:pPr><a:r><a:rPr lang="en-US" sz="1800"${r}><a:solidFill><a:srgbClr val="000000"/></a:solidFill><a:latin typeface="Arial"/></a:rPr><a:t>${t}</a:t></a:r></a:p>`).join('') +
  '</p:txBody></p:sp>'
const open = (shapes: string) => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:cSld')) + '<p:cSld><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>' + shapes + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  return viewer({ src: 'gen/marks.pptx', editable: true }, { setup: (v) => v.page.route('**/gen/marks.pptx', (r) => r.fulfill({ body: file })) })
}

/** of shape `id`, px of the slide from its corner: where each paragraph's text begins and ends, its top, and the red of its mark beside it */
async function look(v: Viewer, id: number) {
  const got = await v.page.evaluate((id) => {
    const el = document.querySelector<HTMLElement>(`.de-slide-frame [data-top="${id}"]`)!
    const b = el.getBoundingClientRect()
    const k = b.width / el.offsetWidth
    const lines = [...el.querySelectorAll('.de-txt > div')].map((p) => {
      const r = document.createRange()
      r.selectNodeContents([...p.children].find((c) => !c.matches('.de-bul'))!)
      const q = r.getBoundingClientRect()
      return { left: (q.left - b.left) / k, right: (q.right - b.left) / k, top: (q.top - b.top) / k, height: q.height / k }
    })
    return { x: b.left, y: b.top, w: b.width, h: b.height, k, lines }
  }, id)
  const up = 40
  const shot = await decodePng(new Uint8Array(await v.page.screenshot({ clip: { x: got.x, y: got.y - up, width: got.w, height: got.h + up } })))
  const s = shot.w / got.w
  const marks = got.lines.map((l) => {
    let [from, to] = [Infinity, -Infinity]
    const row = (y: number) => Math.round((y * got.k + up) * s)
    for (let y = row(l.top); y < row(l.top + l.height); y++)
      for (let x = 0; x < shot.w; x++) {
        const i = (y * shot.w + x) * shot.channels
        if (shot.color[i] > 150 && shot.color[i + 1] < 90 && shot.color[i + 2] < 90) (from = Math.min(from, x)), (to = Math.max(to, x + 1))
      }
    return { from: from / s / got.k, to: to / s / got.k }
  })
  return { tops: got.lines.map((l) => l.top), lines: got.lines, marks }
}
const near = (got: number[], want: number[], by = 1.5) => {
  expect(got.length).toBe(want.length)
  got.forEach((x, i) => expect(Math.abs(x - want[i]), `${got.map((n) => n.toFixed(1))} for ${want.map((n) => n.toFixed(1))}`).toBeLessThan(by))
}
/** the shape looks the same while its text is edited */
async function edited(v: Viewer, id: number) {
  const before = await look(v, id)
  await v.page.locator(`.de-slide-frame [data-top="${id}"]`).getByText('one').click()
  await v.page.locator('.de-txt-edit').waitFor()
  const now = await look(v, id)
  near(now.tops, before.tops, 0.6)
  near(now.lines.map((l) => l.left), before.lines.map((l) => l.left), 0.6)
  near(now.marks.flatMap((m) => [m.from, m.to]), before.marks.flatMap((m) => [m.from, m.to]))
  await v.page.keyboard.press('Escape')
  await v.page.keyboard.press('Escape')
  await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
}

test('marks of 100, 200 and 400 percent, in lines of a percentage and of points: the lines are where those without marks are', async () => {
  const points = '<a:lnSpc><a:spcPts val="2400"/></a:lnSpc>'
  const v = await open([box(10, 20, 60, '<a:buNone/>'), box(11, 340, 60, size(100) + DOT), box(12, 660, 60, size(200) + DOT), box(13, 20, 300, size(400) + DOT), box(14, 340, 300, '<a:buNone/>', { line: points }), box(15, 660, 300, size(400) + NUM, { line: points })].join(''))
  const plain = (await look(v, 10)).tops
  for (const id of [11, 12, 13]) near((await look(v, id)).tops, plain, 0.6)
  near((await look(v, 15)).tops, (await look(v, 14)).tops, 0.6)
  await edited(v, 13)
  expect(v.errors).toEqual([])
})

test('a mark keeps the whole indent before a centered, right-aligned or right-to-left text', async () => {
  const v = await open([box(10, 20, 60, DOT), box(11, 340, 60, DOT, { a: 'algn="ctr"' }), box(12, 660, 60, NUM, { a: 'algn="r"' }), box(13, 20, 300, DOT, { a: 'algn="l" rtl="1"' }), box(14, 340, 300, DOT, { a: 'algn="r" rtl="1"' })].join(''))
  const gaps = async (id: number) => {
    const { lines, marks } = await look(v, id)
    return lines.map((l, i) => (id > 12 ? marks[i].to - l.right : l.left - marks[i].from))
  }
  const [left] = await gaps(10)
  expect(left).toBeGreaterThan(50)
  // (the edge of a small dot is not sharp, and a "1" begins further in than it)
  near(await gaps(11), [left, left, left], 3)
  near(await gaps(13), [left, left, left], 3)
  near(await gaps(14), [left, left, left], 3)
  near(await gaps(12), [left, left, left], 3)
  for (const id of [11, 12, 13]) await edited(v, id)
  expect(v.errors).toEqual([])
})

test('the number of a bold, slanted, struck-through item is drawn so, also as soon as the text is made bold', async () => {
  const v = await open(box(10, 20, 60, NUM, { r: ' b="1" i="1" strike="sngStrike"' }) + box(11, 340, 60, NUM))
  const style = () => v.page.evaluate(() => [...document.querySelectorAll('.de-slide-frame [data-top="10"] .de-bul, .de-slide-frame [data-top="11"] .de-bul')].map((e) => [getComputedStyle(e).fontWeight, getComputedStyle(e).fontStyle].join(' ')))
  expect(await style()).toEqual([...Array(3).fill('700 italic'), ...Array(3).fill('400 normal')])
  // the line goes through the number and the gap behind it, up to the text
  const { marks } = await look(v, 10)
  near(marks.flatMap((m) => [m.from, m.to]), [0, 60, 0, 60, 0, 60])
  await edited(v, 10)
  await v.page.locator('.de-slide-frame [data-top="11"]').getByText('one').click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.press('ControlOrMeta+b')
  await v.page.waitForFunction(() => [...document.querySelectorAll('.de-txt-edit [data-bul]')].every((p) => getComputedStyle(p, '::before').fontWeight === '700'))
  expect(v.errors).toEqual([])
})
