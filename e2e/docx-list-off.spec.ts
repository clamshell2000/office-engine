/** The number of an item of the style List Paragraph turned off with the button: the line goes back to the margin (#1715) */
import { expect, test } from 'bun:test'
import { bareDocx, listParts, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const STYLES =
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
  '<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/></w:pPr></w:style>'
const item = (text: string) => para(text, '<w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>')

/** each line: its number, its text and how far from the margin the text begins (pt) */
const lines = (v: Viewer) =>
  v.page.evaluate(() => {
    const of = [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].map((p) => {
      const r = document.createRange()
      r.selectNodeContents(p.querySelector('[data-o]')!)
      return { num: p.querySelector('.de-marker')?.textContent?.trim() ?? '-', text: p.querySelector('[data-o]')!.textContent, left: r.getClientRects()[0].left }
    })
    const margin = of.at(-1)!.left
    const end = [...document.querySelectorAll<HTMLElement>('.de-page .de-p')].at(-1)!
    const k = (end.getBoundingClientRect().width / end.offsetWidth) * (96 / 72)
    return of.map((x) => `${x.num} ${x.text} ${Math.round((x.left - margin) / k)}`)
  })

test('the second item, its number turned off, Undo, and on again (#1715)', async () => {
  const blob = await bareDocx(item('Sort') + item('Check') + item('Pack') + para('End'), { styles: STYLES, ...listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>') })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'case.docx', editable: true }, { viewport: { width: 1400, height: 900 } })
  /** waits until the lines are `want` */
  const shows = async (want: string[]) => {
    for (let i = 0; i < 100 && (await lines(v)).join() !== want.join(); i++) await v.page.waitForTimeout(50)
    expect(await lines(v)).toEqual(want)
  }
  const items = ['1. Sort 36', '2. Check 36', '3. Pack 36', '- End 0']
  const off = ['1. Sort 36', '- Check 0', '2. Pack 36', '- End 0']
  await shows(items)
  await v.selectText('Check', 'end')
  await v.btn('Numbered list').click()
  await shows(off)
  await v.btn('Undo').click()
  await shows(items)
  await v.btn('Numbered list').click()
  await shows(off)
  await v.btn('Numbered list').click()
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page .de-marker').length === 3)
  expect((await lines(v))[1]).toMatch(/^\d\. Check 36$/)
  expect(v.errors).toEqual([])
})
