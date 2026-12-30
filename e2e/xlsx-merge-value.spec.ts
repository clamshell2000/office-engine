/** Merge cells over an empty first cell keeps the title beside it, and says only what is really gone (#1313) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const open = async (grid: Parameters<typeof rows>[0]) => {
  const b64 = Buffer.from(await (await book({ sheets: [{ name: 'S', rows: rows(grid) }] })).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'title.xlsx', editable: true })
  await v.page.locator('.de-ebar').waitFor()
  return v
}

test('Merge all keeps the title without a message; what is dropped is counted; Undo brings all back', async () => {
  const v = await open([[null, 'Sales in May'], ['Item', 'Pieces', 'Amount'], [null, 'North', 'South'], [null, null, 'East']])
  await v.selectRange('A1', 'C1')
  await v.pick('Merge cells', 'Merge all')
  await v.waitShown('A1', 'Sales in May')
  expect(await v.page.locator('.de-toast').count()).toBe(0)
  // (each row by itself: "South" is the one that goes)
  await v.selectRange('A3', 'C4')
  await v.pick('Merge cells', 'Merge horizontally')
  await v.waitShown('A3', 'North')
  await v.waitShown('A4', 'East')
  await v.page.locator('.de-toast').filter({ hasText: '1 other value was removed' }).waitFor()
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.waitShown('C3', 'South')
  await v.waitShown('C4', 'East')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.waitShown('B1', 'Sales in May')
  expect(v.errors).toEqual([])
})
