/** Tilted headings with borders lean in the grid and on the web page as they do in Excel (#1729) */
import { expect, test } from 'bun:test'
import { HIGH, slantBook, WIDE } from '../test/xlsx-slant-book'
import { useBrowser, viewer } from './harness'

useBrowser()

const open = async (...book: Parameters<typeof slantBook>) =>
  viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await (await slantBook(...book)).arrayBuffer()).toString('base64')}`, name: 'head.xlsx' }, { viewport: { width: 900, height: 420 } })

/** in the page: the box of an element, from the left and the top of cell A1 */
const boxes = (sel: string) => {
  const from = document.querySelector('[aria-rowindex="2"][aria-colindex="2"], td')!.getBoundingClientRect()
  return [...document.querySelectorAll(sel)].map((el) => {
    const b = el.getBoundingClientRect()
    return { x: Math.round(b.left - from.left), y: Math.round(b.top - from.top), w: Math.round(b.width), h: Math.round(b.height) }
  })
}

test('headings that lean: their fills, lines and texts, and which cell a click means', async () => {
  // A upright, B and C lean, D is empty, E stands upright beside them
  const v = await open([['upright', 'A'], ['up45', 'North'], ['up45', 'South'], ['up45', ''], ['upright', 'Tot']])
  await v.page.locator('.de-lean').first().waitFor({ state: 'attached' })
  expect(await v.page.evaluate(boxes, '.de-lean')).toEqual([1, 2].map((c) => ({ x: c * WIDE, y: 0, w: WIDE + HIGH, h: HIGH })))
  // three slanted lines about the two, none of them upright: those of A are its own
  const lines = await v.page.locator('.de-bd').evaluateAll((els) => els.filter((el) => (el as HTMLElement).style.transform).map((el) => { const b = el.getBoundingClientRect(); return b.width > 70 && b.height > 70 }))
  expect(lines).toEqual([true, true, true])
  const text = await v.page.evaluate(() => {
    const cell = (c: number) => document.querySelector(`[role="gridcell"][aria-rowindex="2"][aria-colindex="${c + 2}"]`)!
    const [a, b] = [cell(1), cell(1).querySelector('span')!].map((el) => el.getBoundingClientRect())
    const mid = (r: DOMRect) => [r.left + r.width / 2, r.top + r.height / 2]
    return { off: mid(b).map((x, i) => Math.round(x - mid(a)[i])), upright: getComputedStyle(cell(3)).transform + !!cell(3).querySelector('.de-lean') }
  })
  // centred both ways: in the middle of the leaning box
  expect(text.off).toEqual([HIGH / 2, 0])
  expect(text.upright).toBe('nonefalse')
  // a click on the top of the box of C is on the cell it lies over
  const a1 = (await v.page.locator('[role="gridcell"][aria-rowindex="2"][aria-colindex="2"]').boundingBox())!
  await v.page.mouse.click(a1.x + 3.5 * WIDE, a1.y + 10)
  expect(await v.page.locator('[role="gridcell"][aria-selected="true"]').getAttribute('aria-colindex')).toBe('5')
  expect(v.errors).toEqual([])

  // the web page draws the same boxes
  const { text: html } = await v.downloadAs('Web page (current sheet)')
  const page = await v.page.context().newPage()
  await page.setContent(html)
  const web = await page.evaluate(boxes, '.de-print-lean')
  expect(web.length).toBe(2)
  web.forEach((b, i) => {
    expect(Math.abs(b.x - (i + 1) * WIDE)).toBeLessThanOrEqual(2)
    expect(Math.abs(b.w - (WIDE + HIGH))).toBeLessThanOrEqual(3)
  })
  // (the text of E is over the box that reaches it: found by what is on top there)
  expect(await page.evaluate(() => {
    const td = [...document.querySelectorAll('td')].find((x) => x.textContent === 'Tot')!
    const b = td.getBoundingClientRect()
    return document.elementFromPoint(b.left + 8, b.bottom - 8) === td
  })).toBe(true)
}, 90000)

test('a box that leans into the view is drawn while its column is out of it', async () => {
  const cells = Array.from({ length: 30 }, (_, c) => (c === 0 ? (['up30', 'Far'] as ['up30', string]) : null))
  const v = await open(cells, { rows: '<row r="2"><c r="AZ2"><v>1</v></c></row>' })
  await v.page.locator('.de-lean').first().waitFor({ state: 'attached' })
  const box = () => v.page.locator('.de-lean').evaluateAll((els) => els.map((el) => Math.round(el.getBoundingClientRect().width)))
  const wide = Math.round(WIDE + HIGH / Math.tan(Math.PI / 6))
  expect(await box()).toEqual([wide])
  await v.page.locator('.de-grid').first().evaluate((el) => {
    let e = el as HTMLElement | null
    while (e && e.scrollWidth <= e.clientWidth + 1) e = e.parentElement
    e!.scrollLeft = 120
  })
  // (column A ends 40 px from the start of the sheet, its box 179)
  await v.page.waitForTimeout(300)
  expect(await box()).toEqual([wide])
  expect(v.errors).toEqual([])
}, 90000)
