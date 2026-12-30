import { test, expect } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { png } from '../src/core/pptx/shadow'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

test('a picture with a slanted shadow is copied once, not with the copy its shadow is made of', async () => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  let xml = strFromU8(z['ppt/slides/slide1.xml'])
  const pic = '<p:pic><p:nvPicPr><p:cNvPr id="3" name="P" descr="thepic"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdZ"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm><a:off x="952500" y="952500"/><a:ext cx="762000" cy="762000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:effectLst><a:outerShdw dist="95250" dir="2700000" sy="50000" algn="bl"><a:srgbClr val="FF0000"/></a:outerShdw></a:effectLst></p:spPr></p:pic>'
  xml = xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + pic + '<p:sp><p:nvSpPr><p:cNvPr id="4" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="952500" y="2857500"/><a:ext cx="2857500" cy="571500"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:p><a:r><a:t>words</a:t></a:r></a:p></p:txBody></p:sp>' + xml.slice(xml.indexOf('</p:spTree>'))
  z['ppt/slides/slide1.xml'] = strToU8(xml)
  z['ppt/media/zz.png'] = new Uint8Array(await png(2, 2, new Uint8Array([0, 0, 0, 255, 255, 0, 0, 255, 255, 0, 0, 0, 255, 255, 0, 0, 255, 255])))
  z['ppt/slides/_rels/slide1.xml.rels'] = strToU8(strFromU8(z['ppt/slides/_rels/slide1.xml.rels']).replace('</Relationships>', '<Relationship Id="rIdZ" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/zz.png"/></Relationships>'))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/d.pptx' }, { setup: (v) => v.page.route('**/gen/d.pptx', (r) => r.fulfill({ body: file })) })
  await v.page.locator('.de-slide-frame img').first().waitFor()
  await v.page.waitForTimeout(800)
  const html = await v.page.locator('.de-scroll').evaluate((el) => {
    const r = document.createRange()
    r.selectNodeContents(el.querySelector('.de-slide-frame .de-slide-inner')!)
    getSelection()!.removeAllRanges()
    getSelection()!.addRange(r)
    const data = new DataTransfer()
    el.dispatchEvent(new ClipboardEvent('copy', { clipboardData: data, bubbles: true, cancelable: true }))
    return data.getData('text/html')
  })
  expect(html.split('<img').length - 1).toBe(1)
}, 80000)
