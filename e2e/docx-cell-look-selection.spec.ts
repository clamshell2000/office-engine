/** The cells selected stay selected after Cell color, Cell borders and Vertical align, and the caret where it was (#1328) */
import { expect, test } from 'bun:test'
import type { Paragraph, Table } from '../src/core/docx/types'
import { bareDocx, para, table } from '../test/docx-builder'
import { docxBlocks, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async () => {
  const b64 = Buffer.from(await (await bareDocx(para('top') + table([['Name', 'Room', 'Phone'], ['Ann', '12', '555']], { widths: [2000, 2000, 2000] }) + para('bottom'))).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 900 } })
}
const drag = async (v: Viewer, from: string, to: string) => {
  const mid = async (t: string) => {
    const b = (await v.page.locator('.de-page-inner td', { hasText: t }).first().boundingBox())!
    return { x: b.x + b.width / 2, y: b.y + b.height / 2 }
  }
  const [a, b] = [await mid(from), await mid(to)]
  await v.page.mouse.move(a.x, a.y)
  await v.page.mouse.down()
  await v.page.mouse.move(b.x, b.y, { steps: 8 })
  await v.page.mouse.up()
}
/** waits until these cells, and no others, are tinted as selected, and have `look` */
const selected = (v: Viewer, cells: string[], look: { align?: string; valign?: string } = {}) =>
  v.page.waitForFunction(
    ([want, l]) => {
      const tds = [...document.querySelectorAll<HTMLElement>('.de-page-inner td.de-cell-sel')]
      return JSON.stringify(tds.map((e) => e.textContent)) === want && tds.every((td) => {
        const css = getComputedStyle(td)
        const p = getComputedStyle(td.querySelector('[data-pa]')!)
        return (!l.align || p.textAlign === l.align) && (!l.valign || css.verticalAlign === l.valign)
      })
    },
    [JSON.stringify(cells), look] as const,
  )
const saved = async (v: Viewer) => (await docxBlocks((await v.save()).bytes)).find((b): b is Table => b.t === 'tbl')!
const color = async (v: Viewer) => {
  await v.btn('Cell color').click()
  const sw = v.page.locator('.de-tb-color .de-tb-grid button[data-color]').nth(3)
  const c = (await sw.getAttribute('data-color'))!.toLowerCase()
  await sw.click()
  return c
}

test('a row selected with the mouse: Cell color, Center, Cell borders, Vertical align and Bold go to all of it', async () => {
  const v = await open()
  await drag(v, 'Name', 'Phone')
  await selected(v, ['Name', 'Room', 'Phone'])
  const c = await color(v)
  await selected(v, ['Name', 'Room', 'Phone'])
  await v.page.keyboard.press('ControlOrMeta+e')
  await selected(v, ['Name', 'Room', 'Phone'], { align: 'center' })
  await v.btn('Cell borders').click()
  await v.page.locator('button[aria-label="All borders"]').click()
  await v.pick('Vertical align', 'Middle')
  await selected(v, ['Name', 'Room', 'Phone'], { align: 'center', valign: 'middle' })
  await v.page.keyboard.press('ControlOrMeta+b')
  await selected(v, ['Name', 'Room', 'Phone'], { align: 'center', valign: 'middle' })
  const t = await saved(v)
  const look = (ri: number) => t.rows[ri].cells.map((x) => [x.shd, x.vAlign, x.borders.r, (x.blocks[0] as Paragraph).ps.align, (x.blocks[0] as Paragraph).runs.every((r) => r.t !== 'text' || !!r.s?.b)])
  expect(look(0)).toEqual(Array(3).fill([c, 'middle', '0.5pt solid #000000', 'center', true]))
  expect(look(1).every((x) => x[0] === undefined && x[1] === undefined && x[3] !== 'center' && !x[4])).toBe(true)
  expect(v.errors).toEqual([])
})

test('with a caret in a cell, what is typed after the command goes on where it was', async () => {
  const v = await open()
  await v.selectText('Room', 'end')
  await color(v)
  await v.page.keyboard.type(' 1')
  await v.pick('Vertical align', 'Bottom')
  await v.page.keyboard.type('2')
  await v.btn('Cell borders').click()
  await v.page.locator('button[aria-label="Outer borders"]').click()
  await v.page.keyboard.type('3')
  await v.page.locator('.de-page-inner td', { hasText: 'Room 123' }).waitFor()
  expect((await saved(v)).rows[0].cells.map((c) => (c.blocks[0] as Paragraph).runs.map((r) => (r.t === 'text' ? r.text : '')).join(''))).toEqual(['Name', 'Room 123', 'Phone'])
  expect(v.errors).toEqual([])
})
