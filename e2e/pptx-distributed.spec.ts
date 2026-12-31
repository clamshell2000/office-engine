/** Distributed text of a slide (`algn="dist"`): every line fills the width of its box, letter by letter (#1748) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { decodePng } from '../src/core/draw/image'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const E = 9525
const S = '.de-slide-frame[data-slide="1"]'
const box = (id: number, y: number, paras: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${20 * E}" y="${y * E}"/><a:ext cx="${400 * E}" cy="${100 * E}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
  `<p:txBody><a:bodyPr wrap="square" lIns="0" rIns="0"/><a:lstStyle/>${paras}</p:txBody></p:sp>`
const para = (algn: string, text: string, more = '', mark = '') => `<a:p><a:pPr algn="${algn}"${more}>${mark}</a:pPr><a:r><a:rPr lang="en-US" sz="1800"><a:latin typeface="Arial"/></a:rPr><a:t>${text}</a:t></a:r></a:p>`

async function deck(boxes: string, params = {}): Promise<Viewer> {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const part = 'ppt/slides/slide1.xml'
  const xml = strFromU8(z[part])
  z[part] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + boxes + xml.slice(xml.indexOf('</p:spTree>')))
  const body = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/dist.pptx', name: 'dist.pptx', ...params }, { setup: (v) => v.page.route('**/gen/dist.pptx', (r) => r.fulfill({ body })).then(() => {}) })
  await v.page.locator(`${S} .de-txt`).first().waitFor()
  await v.page.evaluate(() => document.fonts.ready)
  return v
}

/** of each line of each paragraph: where its first letter begins and its last one ends, in px of the slide from the left of the box, and the gaps between its letters */
const lines = (v: Viewer) =>
  v.page.locator(`${S} .de-txt > div`).evaluateAll((paras) =>
    paras.map((p) => {
      const box = p.parentElement!.getBoundingClientRect()
      const k = box.width / 400
      const rows: { l: number; r: number; gaps: number[]; y: number }[] = []
      const range = document.createRange()
      const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      for (let n = walk.nextNode(); n; n = walk.nextNode()) {
        if (n.parentElement!.closest('.de-bul')) continue
        for (let i = 0; i < n.textContent!.length; i++) {
          if (!n.textContent![i].trim() || n.textContent![i] === '\u200b') continue
          range.setStart(n, i), range.setEnd(n, i + 1)
          const b = range.getBoundingClientRect()
          if (!b.width) continue
          const [l, r] = [(b.left - box.left) / k, (b.right - box.left) / k]
          const row = rows.at(-1)
          if (row && Math.abs(row.y - b.top) < b.height / 2) row.gaps.push(l - row.r), (row.r = r)
          else rows.push({ l, r, gaps: [], y: b.top })
        }
      }
      return rows.map((row) => [Math.round(row.l), Math.round(row.r)])
    }),
  )

test('each line fills the width, beside a mark too; justified text stays', async () => {
  const mark = ' marL="285750" indent="-285750"'
  const v = await deck(
    box(2, 10, para('dist', 'Annual report') + para('dist', 'North and south regions of the company, first half of the year')) +
      box(3, 130, para('dist', 'Annual report', mark, '<a:buChar char="•"/>') + para('dist', 'Report', mark, '<a:buAutoNum type="arabicPeriod"/>')) +
      box(4, 250, para('just', 'Annual report') + para('thaiDist', 'Annual report')),
  )
  const [one, two, dot, num, just, thai] = await lines(v)
  expect([one, two, dot, num]).toEqual([[[0, 400]], [[0, 400], [0, 400]], [[30, 400]], [[30, 400]]])
  expect(just[0][1]).toBeLessThan(200)
  expect(thai).toEqual(just)
  // (a number is not spread over its place)
  expect(await v.page.locator(`${S} .de-bul`).last().evaluate((b) => { const r = document.createRange(); r.selectNodeContents(b); return r.getBoundingClientRect().width / b.getBoundingClientRect().width })).toBeLessThan(0.8)
  // (the letter stands where the text begins: a browser puts a gap behind a mark in the line, inside the letter's own place)
  const at = (await v.page.locator(`${S} .de-bul`).first().boundingBox())!
  const k = (await v.page.locator(`${S} .de-txt`).first().boundingBox())!.width / 400
  const shot = await decodePng(new Uint8Array(await v.page.screenshot({ clip: { x: at.x + 28 * k, y: at.y, width: 22 * k, height: at.height } })))
  const inked = Array.from({ length: shot.w }, (_, x) => Array.from({ length: shot.h }, (_, y) => shot.color[(y * shot.w + x) * shot.channels] < 128).some(Boolean))
  expect(inked.indexOf(true) / inked.length).toBeLessThan(0.4)
  expect(v.errors).toEqual([])
})
