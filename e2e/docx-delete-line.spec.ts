/** A line deleted whole, or an empty one taken away: the line after it stays what it was (#1260) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const HEAD = '<w:pStyle w:val="Heading2"/>'
const STYLES = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:pPr><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:sz w:val="40"/></w:rPr></w:style>'

const open = async (body: string) => {
  const b64 = Buffer.from(await (await bareDocx(body, { styles: STYLES })).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'plan.docx', editable: true }, { viewport: { width: 1400, height: 800 } })
}
/** each line with the size of its letters */
const lines = (v: Viewer) =>
  v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-page-inner [data-pa]')].map((p) => `${p.textContent!.replace(/[\u200b\n]/g, '')} ${Math.round((parseFloat(getComputedStyle(p.querySelector('[data-o]') ?? p).fontSize) * 72) / 96)}`))
const shows = async (v: Viewer, want: string[]) => {
  for (let i = 0; i < 100 && (await lines(v)).join('|') !== want.join('|'); i++) await v.page.waitForTimeout(50)
  expect(await lines(v)).toEqual(want)
}
const click = (v: Viewer, pa: number, n = 1) => v.page.locator(`.de-page-inner [data-pa="${pa}"]`).first().click({ clickCount: n, position: { x: 12, y: 8 } })

test('Delete in the empty line above a heading, and Backspace before one: it stays a heading', async () => {
  const body = para('We meet.') + para('') + para('Schedule', HEAD) + para('Monday.')
  for (const [at, key] of [[1, 'Delete'], [2, 'Backspace']] as const) {
    const v = await open(body)
    await click(v, at)
    await v.page.keyboard.press('Home')
    await v.page.keyboard.press(key)
    const want = (await lines(v)).at(-1)!.replace('Monday. ', '')
    await shows(v, [`We meet. ${want}`, 'Schedule 20', `Monday. ${want}`])
    expect(v.errors).toEqual([])
  }
})

test('a heading chosen with a triple click: deleted, the text under it stays plain; typed over, the new text is the heading', async () => {
  const v = await open(para('Schedule', HEAD) + para('Monday.') + para('Tuesday.'))
  const plain = (await lines(v)).at(-1)!.replace('Tuesday. ', '')
  await click(v, 0, 3)
  await v.page.keyboard.press('Delete')
  await shows(v, [`Monday. ${plain}`, `Tuesday. ${plain}`])
  await v.page.keyboard.type('On ')
  await shows(v, [`On Monday. ${plain}`, `Tuesday. ${plain}`])
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.keyboard.press('ControlOrMeta+z')
  await shows(v, ['Schedule 20', `Monday. ${plain}`, `Tuesday. ${plain}`])
  await click(v, 0, 3)
  await v.page.keyboard.type('When')
  await shows(v, ['When 20', `Monday. ${plain}`, `Tuesday. ${plain}`])
  expect(v.errors).toEqual([])
})
