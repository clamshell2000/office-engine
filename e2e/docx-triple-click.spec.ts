/** A paragraph command after a triple click, or Shift+↓: the paragraph selected, not the next one */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const serve = async (body: string, params = {}, parts = {}) => {
  const b64 = Buffer.from(await (await bareDocx(body, parts)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true, ...params }, { viewport: { width: 1400, height: 800 } })
}
const triple = (v: Viewer, text: string) => v.page.locator('.de-page-inner [data-pa]', { hasText: text }).first().click({ clickCount: 3, position: { x: 12, y: 8 } })

test('after a triple click, or Shift+↓, a paragraph command changes that paragraph alone (#341)', async () => {
  const v = await serve(para('Alpha one') + para('Bravo two') + para('Charlie three') + table([['cell a', 'cell b']]) + para(''))
  const aligned = () => v.page.evaluate(() => [...document.querySelectorAll('.de-page-inner [data-pa]')].map((e) => getComputedStyle(e).textAlign === 'center'))
  await triple(v, 'Alpha one')
  await v.btn('Center').click()
  await v.page.waitForTimeout(200)
  expect(await aligned()).toEqual([true, false, false, false, false, false])
  await v.selectText('Bravo two', 'start')
  await v.page.keyboard.press('Shift+ArrowDown')
  await v.btn('Bulleted list').click()
  await v.page.waitForTimeout(200)
  // one in a cell
  await triple(v, 'cell a')
  await v.page.waitForTimeout(150)
  await v.btn('Center').click()
  await v.page.waitForTimeout(200)
  expect(await aligned()).toEqual([true, false, false, true, false, false])
  const paras = await docxParas((await v.save()).bytes)
  expect(paras.filter((p) => p.marker).map(paraText)).toEqual(['Bravo two'])
  expect(v.errors).toEqual([])
})

test('select all and Center: the empty last paragraph too (#341)', async () => {
  const v = await serve(para('One') + para('Two') + para(''))
  await v.selectText('One', 'start')
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.btn('Center').click()
  await v.page.waitForTimeout(200)
  expect((await docxParas((await v.save()).bytes)).map((p) => p.ps.align)).toEqual(['center', 'center', 'center'])
  expect(v.errors).toEqual([])
})

const run = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const NOTES = {
  files: { 'word/footnotes.xml': '<?xml version="1.0"?><w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:id="2"><w:p><w:r><w:t>a note</w:t></w:r></w:p></w:footnote></w:footnotes>' },
  rels: '<Relationship Id="rF" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>',
  types: '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
}
/** where the selection begins and ends: a paragraph, and the characters of it before that place */
const selection = (v: Viewer) =>
  v.page.evaluate(() => {
    const s = getSelection()!
    const at = (n: Node, o: number) => {
      const p = (n.nodeType === 1 ? (n as Element) : n.parentElement!).closest<HTMLElement>('[data-pa]')
      if (!p) return 'beside the text'
      const r = document.createRange()
      r.setStart(p, 0)
      r.setEnd(n, o)
      return `${p.dataset.pa}:${r.toString().replace(/\u200b/g, '').length}`
    }
    return `${at(s.anchorNode!, s.anchorOffset)} ${at(s.focusNode!, s.focusOffset)}`
  })
const selected = async (v: Viewer, want: string) => {
  for (let k = 0; k < 40 && (await selection(v)) !== want; k++) await v.page.waitForTimeout(50)
  expect(await selection(v)).toBe(want)
}
/** the middle of the first line of a paragraph, or of the piece `n` of one that goes over pages */
const middle = async (v: Viewer, pa: string, n = 0) => {
  const piece = v.page.locator(`.de-page-inner [data-pa="${pa}"]`).nth(n)
  await piece.scrollIntoViewIfNeeded()
  const b = (await piece.locator('span[data-o]').first().boundingBox())!
  return [b.x + Math.min(b.width / 2, 150), b.y + Math.min(b.height / 2, 9)] as const
}
const texts = async (v: Viewer) => (await docxParas((await v.save()).bytes)).map(paraText)

test('a triple click selects past a note mark, an equation, a field and a line break (#1316)', async () => {
  const things: [string, string][] = [
    ['note', '<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="2"/></w:r>'],
    ['equation', '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>'],
    ['field', '<w:fldSimple w:instr=" DATE "><w:r><w:t>2026</w:t></w:r></w:fldSimple>'],
    ['line break', '<w:r><w:br/></w:r>'],
  ]
  const v = await serve(things.map(([t, x]) => `<w:p>${run(`${t} before `)}${x}${run(' after it')}</w:p>`).join('') + para('The last one'), {}, NOTES)
  for (const [k] of things.entries()) {
    await v.page.mouse.click(...(await middle(v, String(k))), { clickCount: 3 })
    await selected(v, `${k}:0 ${k + 1}:0`)
    // (not a fourth click)
    await v.page.waitForTimeout(600)
  }
  // close beside the text too
  const [x, y] = await middle(v, '1')
  await v.page.mouse.click((await v.page.locator('.de-page-inner [data-pa="1"]').boundingBox())!.x - 25, y, { clickCount: 3 })
  await selected(v, '1:0 2:0')
  await v.page.waitForTimeout(600)
  await v.page.mouse.click(x, y)
  await v.page.waitForTimeout(600)
  // the one with the note is replaced, the one below stays
  await v.page.mouse.click(...(await middle(v, '0')), { clickCount: 3 })
  await selected(v, '0:0 1:0')
  await v.page.keyboard.type('New')
  await v.page.locator('.de-page-inner [data-pa="0"]', { hasText: /^New$/ }).waitFor()
  await v.page.waitForTimeout(600)
  // and one deleted: nothing of it is left
  await v.page.mouse.click(...(await middle(v, '3')), { clickCount: 3 })
  await selected(v, '3:0 4:0')
  await v.page.keyboard.press('Delete')
  await v.page.locator('.de-page-inner [data-pa="3"]', { hasText: 'The last one' }).waitFor()
  const left = await texts(v)
  expect([left.length, left[0], left[3]]).toEqual([4, 'New', 'The last one'])
  expect(v.errors).toEqual([])
})

test('a triple click selects the last paragraph of a page whole, and one that goes on over pages (#1329)', async () => {
  const words = (t: string, n: number) => Array.from({ length: n }, (_, k) => `${t}${k}`).join(' ')
  const v = await serve(para('First') + para(words('long', 1500)) + `<w:p><w:pPr><w:pageBreakBefore/></w:pPr>${run('Alone')}</w:p>` + para('Before the page ends') + `<w:p><w:pPr><w:pageBreakBefore/></w:pPr>${run('Next page')}</w:p>`)
  await v.page.mouse.click(...(await middle(v, '1')), { clickCount: 3 })
  await selected(v, '1:0 2:0')
  await v.page.waitForTimeout(600)
  // the last one of a page: its end is behind the text for the browser
  await v.page.mouse.click(...(await middle(v, '3')), { clickCount: 3 })
  await selected(v, '3:0 4:0')
  await v.page.keyboard.type('New text')
  await v.page.locator('.de-page-inner [data-pa="3"]', { hasText: /^New text$/ }).waitFor()
  await v.page.waitForTimeout(600)
  await v.page.mouse.click(...(await middle(v, '1', 1)), { clickCount: 3 })
  await selected(v, '1:0 2:0')
  await v.page.keyboard.press('Delete')
  await v.page.locator('.de-page-inner [data-pa="1"]', { hasText: /^Alone$/ }).waitFor()
  expect(await texts(v)).toEqual(['First', 'Alone', 'New text', 'Next page'])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.locator('.de-page-inner [data-pa="2"]', { hasText: /^Alone$/ }).waitFor()
  expect((await texts(v)).map((t) => t.length)).toEqual([5, words('long', 1500).length, 5, 8, 9])
  expect(v.errors).toEqual([])
})

test('dragged on after three clicks, whole paragraphs are selected, down and up (#1316)', async () => {
  const v = await serve(para('One of them') + `<w:p>${run('Two ')}<w:r><w:br/></w:r>${run('of them')}</w:p>` + para('Three of them') + para('Four of them'))
  const drag = async (from: string, to: string) => {
    await v.page.mouse.move(...(await middle(v, from)))
    for (const clickCount of [1, 2, 3]) {
      await v.page.mouse.down({ clickCount })
      if (clickCount < 3) await v.page.mouse.up({ clickCount })
    }
    await v.page.mouse.move(...(await middle(v, to)), { steps: 5 })
    await v.page.mouse.up({ clickCount: 3 })
  }
  await drag('0', '1')
  await selected(v, '0:0 2:0')
  await v.page.waitForTimeout(600)
  await drag('1', '2')
  await selected(v, '1:0 3:0')
  await v.page.waitForTimeout(600)
  await drag('2', '1')
  await selected(v, '3:0 1:0')
  await v.page.keyboard.press('Delete')
  await v.page.locator('.de-page-inner [data-pa="1"]', { hasText: 'Four of them' }).waitFor()
  expect(await texts(v)).toEqual(['One of them', 'Four of them'])
})

test('after three clicks, Shift and a click go on by whole paragraphs, down and up (#1316)', async () => {
  const two = (a: string, b: string) => `<w:p>${run(a)}<w:r><w:br/></w:r>${run(b)}</w:p>`
  const v = await serve(para('One of them') + two('Two ', 'of them') + two('Three ', 'of them') + para('Four of them'))
  const shift = async (pa: string) => {
    await v.page.waitForTimeout(600)
    await v.page.keyboard.down('Shift')
    await v.page.mouse.click(...(await middle(v, pa)))
    await v.page.keyboard.up('Shift')
  }
  await v.page.mouse.click(...(await middle(v, '1')), { clickCount: 3 })
  await selected(v, '1:0 2:0')
  await shift('2')
  await selected(v, '1:0 3:0')
  await shift('0')
  await selected(v, '2:0 0:0')
  // what is selected after it, by the browser's menu, stays
  await v.page.waitForTimeout(300)
  await v.page.evaluate(() => document.execCommand('selectAll'))
  await v.page.waitForTimeout(300)
  expect(await v.page.evaluate(() => getSelection()!.toString())).toContain('Four of them')
  // from a selection of another kind it goes on by characters, as ever
  await v.page.waitForTimeout(600)
  await v.page.mouse.click(...(await middle(v, '0')))
  await shift('1')
  await v.page.waitForTimeout(300)
  expect(await selection(v)).not.toMatch(/:0/)
  expect(v.errors).toEqual([])
})

test('three clicks on the text of a text box leave the paragraph it stands in alone (#1316)', async () => {
  const box = '<w:r><w:pict xmlns:v="urn:schemas-microsoft-com:vml"><v:shape style="width:120pt;height:40pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>Inside it</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>'
  const v = await serve(para('Top') + `<w:p>${run('Holds a box ')}${box}</w:p>` + para('Under'))
  const b = (await v.page.locator('.de-page-inner [data-drawn]').getByText('Inside it').first().boundingBox())!
  await v.page.mouse.click(b.x + 12, b.y + b.height / 2, { clickCount: 3 })
  await v.page.waitForTimeout(300)
  expect(await v.page.evaluate(() => getSelection()!.toString().trim())).toBe('Inside it')
  await v.page.keyboard.type('Zed')
  await v.page.waitForTimeout(300)
  expect(await v.page.locator('.de-page-inner [data-pa="1"]').innerText()).toContain('Holds a box')
  expect(await v.page.locator('.de-page-inner [data-drawn]').getByText('Inside it').count()).toBeGreaterThan(0)
  expect(v.errors).toEqual([])
})
