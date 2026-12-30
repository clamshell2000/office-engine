/** A text box sized as a share of the page (wp14:sizeRelH, sizeRelV): as large as that of the page it is on */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const NS = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"'
const E = 12700
const box = (text: string) =>
  `<w:r><w:drawing><wp:anchor ${NS} distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="margin"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${60 * E}" cy="${30 * E}"/><wp:wrapTopAndBottom/><wp:docPr id="1" name="o"/><a:graphic><a:graphicData uri="x"><wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${60 * E}" cy="${30 * E}"/></a:xfrm><a:prstGeom prst="rect"/></wps:spPr><wps:txbx><w:txbxContent>${para(text)}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic><wp14:sizeRelH relativeFrom="margin"><wp14:pctWidth>100000</wp14:pctWidth></wp14:sizeRelH><wp14:sizeRelV relativeFrom="margin"><wp14:pctHeight>25000</wp14:pctHeight></wp14:sizeRelV></wp:anchor></w:drawing></w:r>`

test('as large as the share of its page, and of another paper', async () => {
  const body = `<w:p>${box('cover words that need the whole width of the page to stand on one line')}</w:p>` + para('end')
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  const v = await viewer({ editable: true }, { wait: false, viewport: { width: 1200, height: 900 } })
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'case.docx', zoom: 1 }), b64)
  await v.ready('docx')
  /** waits until the box is this large (pt, at zoom 1 a pt is 4/3 px) */
  const size = (w: number, h: number) =>
    v.page.waitForFunction(
      ([w, h]) => {
        const b = document.querySelector('.de-page-body .de-tbox')?.getBoundingClientRect()
        return !!b && Math.abs(b.width * 0.75 - w) < 2 && Math.abs(b.height * 0.75 - h) < 2
      },
      [w, h],
      { timeout: 10_000 },
    )
  // (letter: 468 × 648 pt of text)
  await size(468, 162)
  await v.btn('Page setup').click()
  const dlg = v.page.locator('form[aria-label="Page setup"]')
  await dlg.getByText('Landscape').click()
  await dlg.getByRole('button', { name: 'Apply' }).click()
  await size(648, 117)
  await v.btn('Undo').click()
  await size(468, 162)
  expect(v.errors).toEqual([])
})
