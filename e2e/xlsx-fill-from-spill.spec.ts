/** Ctrl+D, Ctrl+R and the fill handle from a cell that shows a result of a formula above it: the results stay (#1710) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const results = async (v: Viewer, more: Record<string, string> = {}) => {
  for (const [ref, text] of Object.entries({ C2: '20', C3: '40', C4: '60', C5: '', ...more })) await v.waitShown(ref, text)
}

test('=A1:A3*2 in C2; then C3:C5 filled down, right and by the handle, with "Copy cells" of its tag', async () => {
  const b64 = Buffer.from(await (await book({ sheets: [{ name: 'S', rows: rows([[10], [20], [30]]) }] })).arrayBuffer()).toString('base64')
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'b.xlsx', editable: true })
  await v.typeCell('C2', '=A1:A3*2')
  await results(v)
  // (a mark each time: the fill is done when the text typed after it is there)
  const mark = async (text: string) => {
    await v.typeCell('F1', text)
    await v.waitShown('F1', text)
  }
  await v.selectRange('C3', 'C5')
  await v.page.keyboard.press('ControlOrMeta+d')
  await mark('down')
  await results(v)
  await v.selectRange('C3', 'D4')
  await v.page.keyboard.press('ControlOrMeta+r')
  await mark('right')
  await results(v, { D3: '', D4: '' })

  await v.selectRange('C3', 'C4')
  const h = (await v.page.locator('.de-fill-handle').first().boundingBox())!
  const end = await v.cellPoint('C8')
  await v.page.mouse.move(h.x + h.width / 2, h.y + h.height / 2)
  await v.page.mouse.down()
  await v.page.mouse.move(end.x, end.y, { steps: 6 })
  await v.page.mouse.up()
  await v.page.locator('.de-fill-tag').focus()
  await results(v, { C6: '', C7: '' })
  await v.page.keyboard.press('Enter')
  await v.page.getByRole('menuitem', { name: 'Copy cells' }).click()
  await mark('copied')
  await results(v, { C6: '', C7: '' })
  expect(v.errors).toEqual([])
})
