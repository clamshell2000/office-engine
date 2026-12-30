/** On a protected sheet the ranges everyone may edit (Excel's Allow Edit Ranges) are typed in, and Tab goes to them (#1284) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, xlsxSheet } from './harness'

useBrowser()

test('a cell of such a range takes what is typed, Tab goes on to the next one, a cell beside it is locked', async () => {
  const tail = '<sheetProtection sheet="1"/><protectedRanges><protectedRange sqref="C2:C3" name="Prices"/><protectedRange sqref="B4" name="Code" password="CC1A"/></protectedRanges>'
  const file = await book({ sheets: [{ name: 'List', rows: rows([['Item', 'Qty', 'Price'], ['Pens', 4, 12], ['Paper', 2, 30], ['Tape', 6, 9]]), tail }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'list.xlsx', editable: true, onSave: true })
  await v.clickCell('C2')
  await v.page.keyboard.type('5')
  await v.page.keyboard.press('Tab')
  await v.waitShown('C2', '5')
  await v.page.waitForFunction(() => document.querySelector<HTMLElement>('.de-fx')?.dataset.shown === 'C3')
  await v.page.keyboard.type('6')
  await v.page.keyboard.press('Tab')
  // (the last of them: round to the first)
  await v.page.waitForFunction(() => document.querySelector<HTMLElement>('.de-fx')?.dataset.shown === 'C2')
  await v.waitShown('C3', '6')
  await v.clickCell('B4')
  await v.page.keyboard.press('7')
  expect(await v.toast()).toContain('locked')
  const s = await xlsxSheet((await v.save()).bytes)
  expect(['C2', 'C3', 'C4', 'B4'].map((c) => s.cell(c))).toEqual(['5', '6', '9', '6'])
  expect(v.errors).toEqual([])
})
