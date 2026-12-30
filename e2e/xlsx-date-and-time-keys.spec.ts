/** Ctrl+; and Ctrl+Shift+; go into the cell being typed in: the date, a space and the time in one cell (#1369) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, xlsxSheet, type Params, type Viewer } from './harness'

useBrowser()

const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf numFmtId="0"/></cellStyleXfs><cellXfs count="3"><xf numFmtId="0"/><xf numFmtId="9" applyNumberFormat="1"/><xf numFmtId="49" applyNumberFormat="1"/></cellXfs></styleSheet>'
const NOON = new Date('2026-12-30T13:05:42Z')
const open = async (params: Params = {}) => {
  // B1 a percentage, C1 formatted as Text, D1 a text
  const file = await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows([[null, { s: 1, v: 0.5 }, { s: 2 }, 'was', 4]]) }] })
  return viewer(
    { src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'x.xlsx', editable: true, onSave: true, ...params },
    { viewport: { width: 1200, height: 600 }, timezone: 'UTC', setup: (v) => v.page.clock.setFixedTime(NOON) },
  )
}
const keys = async (v: Viewer, ...list: string[]) => {
  for (const k of list) await v.page.keyboard.press(k)
}
const [DATE, TIME] = ['Control+Semicolon', 'Control+Shift+Semicolon']
const typing = (v: Viewer) => v.page.locator('textarea.de-cell-edit').inputValue()
const undoOff = (v: Viewer) => v.page.waitForFunction(() => document.querySelector<HTMLButtonElement>('.de-ebar button[aria-label^="Undo"]')?.disabled)

test('the date, a space, the time and Enter: both in the cell, in any cell but one of Text as a number; one Undo', async () => {
  const v = await open()
  for (const [ref, was] of [['A1', ''], ['B1', '50%'], ['D1', 'was']]) {
    await v.clickCell(ref)
    await keys(v, DATE, 'Space', TIME)
    expect(await typing(v)).toBe('2026-12-30 13:05')
    await keys(v, 'Enter')
    await v.waitShown(ref, '2026-12-30 13:05')
    await keys(v, 'ControlOrMeta+z')
    await v.waitShown(ref, was)
    await undoOff(v)
  }
  // (a number: it can be reckoned with)
  await v.clickCell('B1')
  await keys(v, DATE, 'Space', TIME, 'Enter')
  await v.typeCell('A3', '=ROUND(B1-DATE(2026,12,30),4)')
  await v.waitShown('A3', '0.5451')
  await v.clickCell('C1')
  await keys(v, DATE, 'Space', TIME, 'Enter')
  await v.typeCell('A4', '=ISTEXT(C1)')
  await v.waitShown('A4', 'TRUE')
  await v.waitShown('C1', '2026-12-30 13:05')
  expect(v.errors).toEqual([])
})

test('each key alone, after a word, at the caret, in the formula bar, after the Name box, over several cells', async () => {
  const v = await open()
  await v.clickCell('B1')
  await keys(v, DATE, 'Enter')
  await v.waitShown('B1', '2026-12-30')
  await v.clickCell('B1')
  await keys(v, TIME, 'ArrowRight')
  await v.waitShown('B1', '13:05')
  await v.clickCell('A2')
  await v.page.keyboard.type('Paid ')
  await keys(v, DATE, 'Enter')
  await v.waitShown('A2', 'Paid 2026-12-30')
  // at the caret, over what is selected there
  await v.clickCell('D1')
  await keys(v, 'F2')
  await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('textarea.de-cell-edit')?.value === 'was')
  await keys(v, 'Home', DATE)
  await v.page.keyboard.type(' ')
  expect(await typing(v)).toBe('2026-12-30 was')
  await keys(v, 'Shift+End', TIME, 'Enter')
  await v.waitShown('D1', '2026-12-30 13:05')
  // the formula bar
  await v.clickCell('A3')
  await v.page.locator('.de-fx-input').click()
  await keys(v, DATE, 'Space', TIME, 'Enter')
  await v.waitShown('A3', '2026-12-30 13:05')
  // the first key after the Name box: the space and the time come after the date
  await v.page.locator('.de-fx-ref input').click()
  await v.page.keyboard.type('A4')
  await keys(v, 'Enter')
  await v.page.waitForFunction(() => (document.querySelector('.de-fx') as HTMLElement).dataset.shown === 'A4' && document.activeElement?.classList.contains('de-cell-sink'))
  await keys(v, DATE, 'Space', TIME, 'Enter')
  await v.waitShown('A4', '2026-12-30 13:05')
  await v.selectRange('A6', 'B7')
  await keys(v, DATE, 'ControlOrMeta+Enter')
  for (const ref of ['A6', 'B6', 'A7', 'B7']) await v.waitShown(ref, '2026-12-30')
  // left with Escape: nothing is written
  await v.clickCell('E1')
  await keys(v, DATE, 'Escape')
  await v.waitShown('E1', '4')
  const s = await xlsxSheet((await v.save()).bytes)
  expect(['B1', 'A2', 'D1', 'A3', 'A4', 'B7', 'E1'].map((c) => s.cell(c)).join('|')).toBe('13:05|Paid 2026-12-30|2026-12-30 13:05|2026-12-30 13:05|2026-12-30 13:05|2026-12-30|4')
  expect(v.errors).toEqual([])
})

test('vi-VN: in the reader’s order of day and month, also in a cell of percentages', async () => {
  const v = await open({ locale: 'vi-VN' })
  for (const ref of ['A1', 'B1']) {
    await v.clickCell(ref)
    await keys(v, DATE, 'Space', TIME, 'Enter')
    await v.waitShown(ref, '30/12/2026 13:05')
  }
  expect(v.errors).toEqual([])
})

test('the key held until it repeats writes the date once, into the grid’s cell and into one being typed in', async () => {
  const v = await open()
  const held = async () => {
    await v.page.keyboard.down('Control')
    for (let i = 0; i < 3; i++) await v.page.keyboard.down('Semicolon')
    await v.page.keyboard.up('Semicolon')
    await v.page.keyboard.up('Control')
  }
  await v.clickCell('A1')
  await held()
  expect(await typing(v)).toBe('2026-12-30')
  await keys(v, 'Enter')
  await v.clickCell('A2')
  await v.page.keyboard.type('Paid ')
  await held()
  expect(await typing(v)).toBe('Paid 2026-12-30')
  expect(v.errors).toEqual([])
})
