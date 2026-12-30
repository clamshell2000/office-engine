/** a formula finished on another sheet widens its own column for the number it gives, as a typed one does (#1371) */
import { expect, test } from 'bun:test'
import { book, rows, unzip } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf numFmtId="3" applyNumberFormat="1"/></cellXfs></styleSheet>`
const open = async (cols = '') => {
  const file = await book({ styles, sheets: [{ name: 'Summary', head: cols, rows: rows([['By click', null, 'Typed']]) }, { name: 'Sheet1', rows: rows([['Item', 'Amount'], ['Sales', { s: 1, v: 15_750_000 }], ['More', { s: 1, v: 1_234_567_890_123 }]]) }] })
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'x.xlsx', editable: true, onSave: true })
}
const tab = (v: Viewer, name: string) => v.page.locator('.de-tab', { hasText: name }).click()
const width = (v: Viewer, c: string) => v.page.locator('.de-head-c').filter({ hasText: new RegExp(`^${c}$`) }).first().evaluate((e) => (e as HTMLElement).offsetWidth)
/** `=`, a click on `from` of Sheet1, Enter */
const point = async (v: Viewer, to: string, from: string, key = 'Enter') => {
  await v.clickCell(to)
  await v.page.keyboard.type('=')
  await tab(v, 'Sheet1')
  await v.clickCell(from)
  await v.page.keyboard.press(key)
}

test('the column of the formula is widened, as for the one typed, in one step of Undo, and Sheet1 stays as it was', async () => {
  const v = await open()
  await tab(v, 'Sheet1')
  const other = await width(v, 'A')
  await tab(v, 'Summary')
  const was = await width(v, 'A')
  await point(v, 'A2', 'B2')
  await v.waitShown('A2', '15,750,000')
  const now = await width(v, 'A')
  expect(now).toBeGreaterThan(was)
  await v.typeCell('C2', '=Sheet1!B2')
  await v.waitShown('C2', '15,750,000')
  expect(await width(v, 'C')).toBe(now)
  // a longer one later: it grows again, by Tab as well
  await point(v, 'A3', 'B3', 'Tab')
  await v.waitShown('A3', '1,234,567,890,123')
  expect(await width(v, 'A')).toBeGreaterThan(now)
  await tab(v, 'Sheet1')
  expect(await width(v, 'A')).toBe(other)
  await tab(v, 'Summary')
  for (let i = 0; i < 3; i++) await v.btn('Undo').click()
  await v.waitShown('A2', '')
  expect(await width(v, 'A')).toBe(was)
  expect(v.errors).toEqual([])
})

test('saved at once, the file has the wider column; a width of the file stays', async () => {
  const v = await open('<cols><col min="3" max="3" width="5" customWidth="1"/></cols>')
  await point(v, 'C2', 'B2')
  await point(v, 'A2', 'B2')
  const xml = await (await unzip(new Blob([(await v.save()).bytes as Uint8Array<ArrayBuffer>]))).text('xl/worksheets/sheet1.xml')
  const wide = (n: number) => Number(new RegExp(`<col [^>]*min="${n}"[^>]*>`).exec(xml)?.[0].match(/ width="([\d.]+)"/)?.[1] ?? 0)
  expect(wide(1)).toBeGreaterThan(9)
  expect(wide(3)).toBe(5)
  expect(await v.shown('C2')).toMatch(/^#+$/)
})
