/** more number formats than Excel opens a file with: the message at the paste and at the save (#1375) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const attr = (o: object) => JSON.stringify(o).replace(/"/g, '&quot;')
/** a table as Google Sheets copies it, each of its `n` cells with a number format of its own */
const table = (n: number) => {
  const td = (i: number) => `<td data-sheets-value="${attr({ 1: 3, 3: i })}" data-sheets-numberformat="${attr({ 1: 2, 2: `0" u${i}"`, 3: 1 })}">${i} u${i}</td>`
  return `<google-sheets-html-origin><table><tbody>${Array.from({ length: n / 7 }, (_, r) => `<tr>${Array.from({ length: 7 }, (_, c) => td(r * 7 + c + 1)).join('')}</tr>`).join('')}</tbody></table>`
}

test('a paste of 210 formats is taken whole, and said; so is the file saved with them', async () => {
  const blob = await book({ sheets: [{ name: 'S', rows: rows([['a']]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'b.xlsx', editable: true, onSave: true })
  await v.page.locator('.de-ebar').waitFor()
  await v.clickCell('B2')
  await v.page.evaluate((html) => {
    const dt = new DataTransfer()
    dt.setData('text/html', html)
    dt.setData('text/plain', 'x')
    document.activeElement!.dispatchEvent(new ClipboardEvent('paste', { clipboardData: dt, bubbles: true, cancelable: true }))
  }, table(210))
  await v.waitShown('B2', '1 u1')
  await v.page.getByText('The cells have 210 number formats of their own now: Excel opens a file with at most 206').waitFor()
  await v.save()
  await v.page.getByText('The saved file has 210 number formats of its own').waitFor()
  expect(v.errors).toEqual([])
})
