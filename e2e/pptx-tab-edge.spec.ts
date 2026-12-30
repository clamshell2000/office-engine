/** Text at a tab stop past the edge of a slide's box (#1340) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

/** (the box is 300 px wide, without insets) */
const para = (pos: number, algn: string, pPr = '', more = '') =>
  `<a:p><a:pPr algn="l" ${pPr}>${more}<a:tabLst><a:tab pos="${pos * 9525}" algn="${algn}"/></a:tabLst></a:pPr><a:r><a:rPr lang="en-US" sz="1400"/><a:t>Rent&#9;1,200</a:t></a:r></a:p>`
const box = (paras: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="10" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${300 * 9525}" cy="${200 * 9525}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr wrap="square" lIns="0" rIns="0"/><a:lstStyle/>${paras}</p:txBody></p:sp>`

async function open(shape: string) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + shape + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/tabs.pptx', editable: true }, { setup: (v) => v.page.route('**/gen/tabs.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('.de-ebar').waitFor()
  return v
}
const text = (v: Viewer) => v.page.locator('.de-slide-frame[data-slide="1"] [data-top="10"] .de-txt')
/** of each paragraph: how many lines it takes, and where its number ends, in the box's px */
const laid = (v: Viewer) =>
  text(v).evaluate((box) => {
    const all = box.getBoundingClientRect()
    const scale = all.width / (box as HTMLElement).offsetWidth
    return [...box.children].map((p) => {
      const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
      let end = 0
      for (let n = walk.nextNode(); n; n = walk.nextNode()) {
        const at = n.textContent!.indexOf('200')
        if (at < 0) continue
        const r = document.createRange()
        r.setStart(n, at)
        r.setEnd(n, at + 3)
        end = Math.round((r.getBoundingClientRect().right - all.left) / scale)
      }
      return { lines: Math.round((p as HTMLElement).offsetHeight / (14 * 1.2 * (4 / 3))), end }
    })
  })

describe('a tab stop past the edge of a box', () => {
  test('the text stays on the line of its word and ends at the edge, also while edited', async () => {
    const bullet = 'marL="228600" indent="-228600"'
    const v = await open(box(para(340, 'r') + para(340, 'ctr') + para(340, 'dec') + para(340, 'r', bullet, '<a:buChar char="•"/>') + para(250, 'r') + para(300, 'r')))
    const want = [300, 300, 300, 300, 250, 300].map((end) => ({ lines: 1, end }))
    const near = async () => (await laid(v)).map((p, i) => (Math.abs(p.end - want[i].end) <= 1 ? { ...p, end: want[i].end } : p))
    await v.page.waitForTimeout(300)
    expect(await near()).toEqual(want)
    await text(v).click({ position: { x: 8, y: 6 } })
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.waitForTimeout(300)
    expect(await near()).toEqual(want)
    expect(v.errors).toEqual([])
  })
})
