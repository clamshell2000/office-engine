/** A paragraph and a part of a table with a cell merged down, copied and pasted: the document stays on the screen (#1519) */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const doc = () =>
  bareDocx(para('Alpha one') + table([['Item 1', 'Region'], ['Item 2', ''], ['Item 3', ''], ['Item 4', '']], { tcPr: (r, c) => (c ? (r ? '<w:vMerge/>' : '<w:vMerge w:val="restart"/>') : '') }) + para('Omega end'))
const open = async () => {
  const body = Buffer.from(await (await doc()).arrayBuffer())
  const v = await viewer(
    { src: 'gen/t.docx', editable: true, onSave: true },
    { viewport: { width: 1200, height: 900 }, setup: (v) => v.page.route('**/gen/t.docx', (r) => r.fulfill({ body, contentType: 'application/octet-stream' })) },
  )
  await v.page.locator('.de-ebar').waitFor()
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  return v
}
/** the tables on the page: the text of each cell, and how many rows it goes over */
const tables = (v: Viewer) =>
  v.page.evaluate(() => [...document.querySelectorAll('.de-page-inner table')].map((t) => [...t.querySelectorAll('tr')].map((tr) => [...tr.querySelectorAll('td')].map((td) => `${(td.textContent ?? '').replace(/[\u200b\ufeff]/g, '')}×${td.rowSpan}`).join(' '))))
const shows = (v: Viewer, want: string[][]) => v.page.waitForFunction((w) => JSON.stringify([...document.querySelectorAll('.de-page-inner table')].map((t) => [...t.querySelectorAll('tr')].map((tr) => [...tr.querySelectorAll('td')].map((td) => `${(td.textContent ?? '').replace(/[\u200b\ufeff]/g, '')}×${td.rowSpan}`).join(' ')))) === w, JSON.stringify(want)).catch(async () => expect(await tables(v)).toEqual(want))
const middle = (v: Viewer, text: string, side: 0 | 1) =>
  v.page.evaluate(([t, side]) => {
    const el = [...document.querySelectorAll('.de-page-inner [data-pa]')].find((e) => e.textContent === t)!
    const r = document.createRange()
    r.selectNodeContents(el)
    const b = r.getBoundingClientRect()
    return { x: side ? b.right - 1 : b.x + 1, y: b.y + b.height / 2 }
  }, [text, side] as const)
const drag = async (v: Viewer, from: string, to: string) => {
  const [a, b] = [await middle(v, from, 0), await middle(v, to, 1)]
  await v.page.mouse.move(a.x, a.y)
  await v.page.mouse.down()
  await v.page.mouse.move(b.x, b.y, { steps: 8 })
  await v.page.mouse.up()
  await v.page.locator('td.de-cell-sel').first().waitFor()
}

const WHOLE = ['Item 1×1 Region×4', 'Item 2×1', 'Item 3×1', 'Item 4×1']

test('dragged from the paragraph into the table, copied, pasted at the end; undone and redone', async () => {
  const v = await open()
  await shows(v, [WHOLE])
  await drag(v, 'Alpha one', 'Item 2')
  await v.page.keyboard.press('ControlOrMeta+c')
  await v.selectText('Omega end', 'end')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.press('ControlOrMeta+v')
  const part = ['Item 1×1 Region×2', 'Item 2×1']
  await shows(v, [WHOLE, part])
  await v.page.keyboard.press('ControlOrMeta+z')
  await shows(v, [WHOLE])
  await v.page.keyboard.press('ControlOrMeta+Shift+z')
  await shows(v, [WHOLE, part])
  expect(v.errors).toEqual([])
})

test('a table of another page whose cell says it goes on below its last row', async () => {
  const v = await open()
  await v.page.evaluate(() => navigator.clipboard.write([new ClipboardItem({ 'text/html': new Blob(['<table><tr><td>a</td><td rowspan="9">b</td></tr><tr><td rowspan="5">c</td></tr></table>'], { type: 'text/html' }), 'text/plain': new Blob(['a b c'], { type: 'text/plain' }) })]))
  await v.selectText('Omega end', 'end')
  await v.page.keyboard.press('ControlOrMeta+v')
  await shows(v, [WHOLE, ['a×1 b×2', 'c×1']])
  expect(v.errors).toEqual([])
})
