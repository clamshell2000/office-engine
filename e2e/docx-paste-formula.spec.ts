/**
 * A sentence with a formula as KaTeX shows one, copied in the browser and pasted into a document: what the browser puts
 * on the clipboard has the MathML without its TeX (it is not drawn) and the second writing of it for the eye.
 */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const mathml = '<math xmlns="http://www.w3.org/1998/Math/MathML"><semantics><mrow><mi>S</mi><mo>=</mo><mi>π</mi><msup><mi>r</mi><mn>2</mn></msup></mrow><annotation encoding="application/x-tex">S = \\pi r^2</annotation></semantics></math>'
const PAGE = `<style>.katex-mathml{position:absolute;clip:rect(1px,1px,1px,1px);padding:0;border:0;height:1px;width:1px;overflow:hidden}</style>
<p>The area of a circle is <span class="katex"><span class="katex-mathml">${mathml}</span><span class="katex-html" aria-hidden="true"><span>S</span><span>=</span><span>π</span><span>r</span><span>2</span></span></span>, where r is the radius.</p>`

test('one formula, and no text of it beside it', async () => {
  const b64 = Buffer.from(await (await bareDocx(para(''))).arrayBuffer()).toString('base64')
  const v = await viewer({ editable: true }, { wait: false, viewport: { width: 1200, height: 900 } })
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'case.docx' }), b64)
  await v.ready('docx')
  await v.page.evaluate((html) => {
    const box = document.body.appendChild(document.createElement('div'))
    box.id = 'from'
    box.style.cssText = 'position:fixed;top:0;left:0;z-index:99999;background:#fff;user-select:text'
    box.innerHTML = html
    getSelection()!.selectAllChildren(box.querySelector('p')!)
  }, PAGE)
  await v.page.keyboard.press('ControlOrMeta+c')
  const copied = await v.page.evaluate(async () => {
    const [item] = await navigator.clipboard.read()
    return (await item.getType('text/html')).text()
  })
  expect(copied).toContain('<math')
  await v.page.evaluate(() => document.getElementById('from')!.remove())
  await v.page.locator('.de-page-body .de-p').first().click()
  await v.page.keyboard.press('ControlOrMeta+v')
  const line = v.page.locator('.de-page-body .de-p').first()
  await line.locator('math').waitFor()
  expect(await line.locator('math').count()).toBe(1)
  expect(await line.locator('math msup').count()).toBe(1)
  const text = await line.evaluate((p) => {
    const c = p.cloneNode(true) as HTMLElement
    c.querySelectorAll('math').forEach((m) => m.replaceWith('[formula]'))
    return c.textContent!.replace(/\s+/g, ' ').replace(/\u200b/g, '')
  })
  expect(text).toBe('The area of a circle is [formula], where r is the radius.')
  // (the TeX was not on the clipboard: the formula is read from what it shows)
  expect(copied).not.toContain('<annotation')
  expect(v.errors).toEqual([])
})
