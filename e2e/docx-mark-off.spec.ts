/** Bold switched on for a word and off again, then a heading on the next line: it is bold as the style says (#1330) */
import { expect, test } from 'bun:test'
import type { Paragraph } from '../src/core/docx/types'
import { bareDocx, para } from '../test/docx-builder'
import { docxBlocks, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const HEAD = '<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="28"/></w:rPr></w:style>'
const open = async () => {
  const b64 = Buffer.from(await (await bareDocx(`<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Our plan</w:t></w:r></w:p>${para('Start')}${para('End')}`, { styles: HEAD })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
}
/** waits until each paragraph shows these pieces, the bold ones between stars */
const shows = (v: Viewer, want: string[]) =>
  v.page.waitForFunction(
    (w) => {
      const of = (p: HTMLElement) => [...p.querySelectorAll<HTMLElement>('span[data-o]')].filter((s) => !s.querySelector('span[data-o]') && s.textContent).map((s) => (Number(getComputedStyle(s).fontWeight) > 500 ? `*${s.textContent}*` : s.textContent)).join('').replace(/\*\*/g, '')
      return JSON.stringify([...document.querySelectorAll<HTMLElement>('.de-page-inner [data-pa]')].map(of)) === w
    },
    JSON.stringify(want),
    { timeout: 10_000 },
  )

for (const by of ['the key', 'the button'])
  test(`a heading after text where bold was switched off, with ${by}`, async () => {
    const v = await open()
    const bold = () => (by === 'the key' ? v.page.keyboard.press('ControlOrMeta+b') : v.btn('Bold').click())
    await v.selectText('Start', 'end')
    await v.page.keyboard.press('Enter')
    await bold()
    await v.page.keyboard.type('Goals:')
    await bold()
    await v.page.keyboard.type(' more trees')
    await shows(v, ['*Our plan*', 'Start', '*Goals:* more trees', 'End'])
    await v.page.keyboard.press('Enter')
    await v.pick('Paragraph style', 'Heading 2')
    await v.page.keyboard.type('Next steps')
    await shows(v, ['*Our plan*', 'Start', '*Goals:* more trees', '*Next steps*', 'End'])
    const saved = (await docxBlocks((await v.save()).bytes)) as Paragraph[]
    expect(saved.map((p) => p.runs.map((r) => (r.t === 'text' ? `${r.text}${r.s.b ? '<b>' : ''}` : '')).join('|'))).toEqual(['Our plan<b>', 'Start', 'Goals:<b>| more trees', 'Next steps<b>', 'End'])
    expect(v.errors).toEqual([])
  })
