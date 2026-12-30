/** Two header rows of a table have the look of the style's first row on the page, also where they are repeated on the next one (#1335) */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const fill = (c: string) => `<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="${c}"/></w:tcPr>`
const STYLE = `<w:style w:type="table" w:styleId="T"><w:name w:val="T"/><w:tblPr/><w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr>${fill('1F4E79')}</w:tblStylePr><w:tblStylePr w:type="band1Horz">${fill('DEEBF7')}</w:tblStylePr></w:style>`
const row = (t: string, head: boolean) => `<w:tr>${head ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${para(t)}</w:tc></w:tr>`

test('two header rows, on both pages, and the bands below them; the second one deleted', async () => {
  const rows = ['Quarter', 'Planned', ...Array.from({ length: 60 }, (_, i) => `Team ${i + 1}`)]
  const body = `<w:tbl><w:tblPr><w:tblStyle w:val="T"/><w:tblLook w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="0" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${rows.map((t, i) => row(t, i < 2)).join('')}</w:tbl>${para('z')}`
  const b64 = Buffer.from(await (await bareDocx(body, { styles: STYLE })).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1000, height: 1400 } })
  /** the first rows of a page: text, fill, colour of the letters */
  const top = (page: number, n: number) =>
    v.page.locator('.de-page-inner').nth(page).evaluate(
      (p, n) => [...p.querySelectorAll<HTMLElement>('td')].slice(0, n).map((c) => `${c.innerText.replace(/\u200b/g, '').trim()} ${getComputedStyle(c).backgroundColor} ${getComputedStyle(c.querySelector('[data-pa] span, p span, span') ?? c).color}`), n)
  const [dark, light, none] = ['rgb(31, 78, 121) rgb(255, 255, 255)', 'rgb(222, 235, 247) rgb(0, 0, 0)', 'rgba(0, 0, 0, 0) rgb(0, 0, 0)']
  await v.page.locator('.de-page-inner td').first().waitFor()
  expect(await top(0, 4)).toEqual([`Quarter ${dark}`, `Planned ${dark}`, `Team 1 ${light}`, `Team 2 ${none}`])
  await v.page.locator('.de-page-inner').nth(1).scrollIntoViewIfNeeded()
  await v.page.locator('.de-page-inner').nth(1).locator('td').first().waitFor()
  expect(await top(1, 2)).toEqual([`Quarter ${dark}`, `Planned ${dark}`])
  await v.page.locator('.de-page-inner').first().scrollIntoViewIfNeeded()
  await v.page.locator('.de-page-inner td', { hasText: 'Planned' }).first().click()
  await v.page.locator('.de-page-inner td', { hasText: 'Planned' }).first().click({ button: 'right' })
  await v.page.getByText('Delete row', { exact: true }).last().click()
  await v.page.waitForFunction(() => document.querySelectorAll<HTMLElement>('.de-page-inner td')[1]?.innerText.trim() === 'Team 1')
  expect(await top(0, 3)).toEqual([`Quarter ${dark}`, `Team 1 ${light}`, `Team 2 ${none}`])
  // a row put in below the header row is a row of the body, not repeated on the next page
  await v.page.locator('.de-page-inner td', { hasText: 'Quarter' }).first().click()
  await v.page.locator('.de-page-inner td', { hasText: 'Quarter' }).first().click({ button: 'right' })
  await v.page.getByText('Insert row below', { exact: true }).last().click()
  await v.page.waitForFunction(() => document.querySelectorAll<HTMLElement>('.de-page-inner td')[2]?.innerText.trim() === 'Team 1')
  const fills = async (page: number, n: number) => (await top(page, n)).map((x) => x.replace(/ rgb\(\d+, \d+, \d+\)$/, ''))
  expect(await fills(0, 3)).toEqual(['Quarter rgb(31, 78, 121)', ' rgb(222, 235, 247)', 'Team 1 rgba(0, 0, 0, 0)'])
  await v.page.locator('.de-page-inner').nth(1).scrollIntoViewIfNeeded()
  await v.page.locator('.de-page-inner').nth(1).locator('td').first().waitFor()
  const next = await fills(1, 2)
  expect(next[0]).toBe('Quarter rgb(31, 78, 121)')
  expect(next[1]).toStartWith('Team ')
  expect(v.errors).toEqual([])
})
