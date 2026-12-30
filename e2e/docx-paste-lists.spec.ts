/** The numbered lists of a web page, copied and pasted: each begins at its own number (#1314) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer } from './harness'

useBrowser()

const PAGE = `<p>Morning</p><ol><li>Open the shop</li><li>Count the cash</li></ol>
<p>Evening</p><ol style="list-style-type:upper-roman"><li>Close the till</li><li>Lock the door</li></ol>
<p>Continued from step 7</p><ol start="8"><li>Order stock</li><li>Pay the bills</li></ol>`

test('copied in the browser and pasted: on the page, after Undo and Redo, and in the saved file', async () => {
  const b64 = Buffer.from(await (await bareDocx(para('Above') + para('') + para('Below'))).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
  await v.page.evaluate((html) => {
    const box = document.createElement('div')
    box.id = 'web-page'
    box.style.cssText = 'position:fixed;top:0;left:0;z-index:9999;background:#fff;user-select:text'
    box.innerHTML = html
    document.body.append(box)
    getSelection()!.selectAllChildren(box)
  }, PAGE)
  await v.page.keyboard.press('ControlOrMeta+c')
  await v.page.evaluate(() => document.getElementById('web-page')!.remove())
  await v.page.locator('.de-page-inner [data-pa="1"]').click()
  await v.page.keyboard.press('ControlOrMeta+v')
  const marks = () => v.page.evaluate(() => [...document.querySelectorAll('.de-page-inner .de-marker')].map((m) => m.textContent!.trim()))
  /** the numbers, once there are that many */
  const shown = async (n: number) => {
    await v.page.waitForFunction((n) => document.querySelectorAll('.de-page-inner .de-marker').length === n, n)
    return marks()
  }
  const want = ['1.', '2.', 'I.', 'II.', '8.', '9.']
  expect(await shown(6)).toEqual(want)
  await v.page.keyboard.press('ControlOrMeta+z')
  expect(await shown(0)).toEqual([])
  await v.page.keyboard.press('ControlOrMeta+Shift+z')
  expect(await shown(6)).toEqual(want)
  expect((await docxParas((await v.save()).bytes)).map((p) => `${p.marker?.text ?? '-'} ${paraText(p)}`)).toEqual([
    '- Above', '- Morning', '1. Open the shop', '2. Count the cash', '- Evening', 'I. Close the till', 'II. Lock the door', '- Continued from step 7', '8. Order stock', '9. Pay the bills', '- Below',
  ])
  expect(v.errors).toEqual([])
})
