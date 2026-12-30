/** A table that is cut and pasted whole goes with its cells, and is drawn where it is (#1233). */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const BLUE = 'rgb(68, 114, 196)'
const NONE = 'rgba(0, 0, 0, 0)'

async function open() {
  const blob = await book({
    sheets: [
      { name: 'S', rows: rows([['Item', 'Qty'], ['a', 1], ['b', 2]]), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' },
      { name: 'T', rows: rows([['other']]) },
    ],
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="List" displayName="List" ref="A1:B3"><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/></tableColumns><tableStyleInfo name="TableStyleMedium2"/></table>`,
    },
  })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'list.xlsx', editable: true })
}

/** waits until the cell's fill is `fill` */
const filled = async (v: Viewer, ref: string, fill: string) => {
  const at = `.de-cell[aria-rowindex="${Number(ref.slice(1)) + 1}"][aria-colindex="${ref.charCodeAt(0) - 63}"]`
  const is = () => v.page.evaluate((sel) => (document.querySelector(sel) ? getComputedStyle(document.querySelector(sel)!).backgroundColor : 'rgba(0, 0, 0, 0)'), at)
  for (const until = Date.now() + 10_000; (await is()) !== fill && Date.now() < until; ) await Bun.sleep(30)
  expect([ref, await is()]).toEqual([ref, fill])
}

test('to another sheet: both sheets are drawn anew, also by Undo and Redo', async () => {
  const v = await open()
  const tab = (name: string) => v.page.locator('.de-tab[role=tab]', { hasText: name })
  await v.clickCell('A1')
  await filled(v, 'A1', BLUE)
  await v.selectRange('A1', 'B3')
  await v.page.keyboard.press('ControlOrMeta+x')
  await tab('T').click()
  await v.waitShown('A1', 'other')
  await v.clickCell('C2')
  await v.page.keyboard.press('ControlOrMeta+v')
  await v.waitShown('C2', 'Item')
  await filled(v, 'C2', BLUE)
  await tab('S').click()
  await filled(v, 'A1', NONE)
  await v.page.keyboard.press('ControlOrMeta+z')
  await tab('S').click()
  await v.waitShown('A1', 'Item')
  await filled(v, 'A1', BLUE)
  await tab('T').click()
  await filled(v, 'C2', NONE)
  await v.page.keyboard.press('ControlOrMeta+y')
  await tab('T').click()
  await v.waitShown('C2', 'Item')
  await filled(v, 'C2', BLUE)
  expect(v.errors).toEqual([])
})
