/** A row inserted inside a group of rows is part of it and folds with it (#1709) */
import { expect, test } from 'bun:test'
import { book, unzip } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

test('a row inserted by the menu of a cell in a group is folded away with it, and saved so', async () => {
  const rows = ['Cost', 'Rent', 'Power', 'Water', 'Total'].map((name, i) => `<row r="${i + 1}"${i && i < 4 ? ' outlineLevel="1"' : ''}><c r="A${i + 1}" t="inlineStr"><is><t>${name}</t></is></c><c r="B${i + 1}"><v>${i}</v></c></row>`).join('')
  const body = Buffer.from(await (await book({ sheets: [{ name: 'S', rows }] })).arrayBuffer())
  const v = await viewer({ src: 'gen/group.xlsx', name: 'group.xlsx', editable: true, onSave: true }, { setup: async (v) => void (await v.page.route('**/gen/**', (r) => r.fulfill({ body }))) })
  const rowsAre = (want: string[]) => v.page.waitForFunction((want) => [...document.querySelectorAll<HTMLElement>('[data-row]')].filter((e) => e.offsetHeight > 0).map((e) => e.textContent).slice(0, want.length).join() === want.join(), want)
  const fold = v.page.locator('.de-ol-btn[aria-expanded]')
  await v.page.getByRole('button', { name: 'Hide group', exact: true }).waitFor()
  const at = await v.cellPoint('A3')
  await v.page.mouse.click(at.x, at.y, { button: 'right' })
  await v.page.locator('.de-ctx').getByText('Insert 1 row above', { exact: true }).click()
  // (the group is read again: its button is beside row 6 now)
  await v.page.waitForFunction(() => {
    const y = (e: Element | null) => (e ? e.getBoundingClientRect().top + e.getBoundingClientRect().height / 2 : NaN)
    return [...document.querySelectorAll('.de-ol-btn[aria-expanded]')].some((b) => Math.abs(y(b) - y(document.querySelector('[data-row="5"]'))) < 2)
  })
  expect(await fold.count()).toBe(1)
  await fold.click()
  await rowsAre(['1', '6', '7'])
  const { bytes } = await v.save()
  const xml = await (await unzip(new Blob([bytes]))).text('xl/worksheets/sheet1.xml')
  expect(xml.match(/<row r="[2-5]"[^>]*>/g)!.map((r) => / outlineLevel="1"/.test(r) && / hidden="1"/.test(r))).toEqual([true, true, true, true])
  expect(v.errors).toEqual([])
})
