/** Where a cell's text is seen is the same in the grid and in the web page of the sheet (#1295) */
import { expect, test } from 'bun:test'
import { book } from '../test/xlsx-builder'
import { MERGED, sheetRows, STYLES, TABLE } from '../test/xlsx-text-table'
import { useBrowser, viewer } from './harness'

useBrowser()

const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

for (const rtl of [false, true])
  test(`the text of a cell is seen over the same columns${rtl ? ', in a sheet from the right' : ''}`, async () => {
    const file = await book({
      styles: STYLES,
      sheets: [
        {
          name: 'S',
          rows: sheetRows,
          head: `${rtl ? '<sheetViews><sheetView workbookViewId="0" rightToLeft="1"/></sheetViews>' : ''}<cols><col min="1" max="6" width="10" customWidth="1"/><col min="7" max="7" width="10" customWidth="1" hidden="1"/><col min="8" max="12" width="10" customWidth="1"/></cols>`,
          tail: `<mergeCells count="1"><mergeCell ref="D${MERGED + 1}:E${MERGED + 1}"/></mergeCells>`,
        },
      ],
    })
    const v = await viewer({ src: `data:${CT}.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'text.xlsx' })
    const cols = 'ABCDEFGHIJKL'
    /** from where to where the text of an element is seen, from the left of the element */
    const seen = (el: Element, fromRight: boolean) => {
      const box = el.getBoundingClientRect()
      const range = el.ownerDocument.createRange()
      const walk = el.ownerDocument.createTreeWalker(el, NodeFilter.SHOW_TEXT)
      let left = Infinity
      let right = -Infinity
      for (let n = walk.nextNode(); n; n = walk.nextNode()) {
        range.selectNodeContents(n)
        for (const r of range.getClientRects()) (left = Math.min(left, r.left)), (right = Math.max(right, r.right))
      }
      const style = getComputedStyle(el)
      const inset = /^inset\(([^)]*)\)$/.exec(style.clipPath)?.[1].split(' ').map(parseFloat)
      if (inset) (left = Math.max(left, box.left + (inset[3] ?? inset[1] ?? inset[0]))), (right = Math.min(right, box.right - (inset[1] ?? inset[0])))
      else if (style.overflow === 'hidden') (left = Math.max(left, box.left)), (right = Math.min(right, box.right))
      // (past column A the page lets a text run on beyond its table: the sheet ends there all the same)
      const table = el.closest('table')?.getBoundingClientRect()
      if (table && fromRight) right = Math.min(right, table.right)
      else if (table) left = Math.max(left, table.left)
      return [Math.round(left - box.left), Math.round(right - box.left)]
    }
    const grid: number[][] = []
    for (const [i, { at }] of TABLE.entries()) grid.push(await v.page.locator(`[role="gridcell"][aria-rowindex="${i + 2}"][aria-colindex="${cols.indexOf(at) + 2}"]`).first().evaluate(seen, rtl))
    const { text } = await v.downloadAs('Web page (current sheet)')
    const page = await v.page.context().newPage()
    await page.setContent(text)
    const web: number[][] = []
    for (const [i, { row, at }] of TABLE.entries()) {
      // (no `<td>` for the hidden column G, and one for the two merged)
      const k = cols.indexOf(at) - (cols.indexOf(at) > 6 ? 1 : 0)
      expect(row[at]).toBeDefined()
      web.push(await page.locator('.de-print-table tr').nth(i).locator('td').nth(k).evaluate(seen, rtl))
    }
    await page.close()
    const off = TABLE.flatMap((_, i) => (Math.abs(grid[i][0] - web[i][0]) > 4 || Math.abs(grid[i][1] - web[i][1]) > 4 ? [{ row: i + 1, grid: grid[i], web: web[i] }] : []))
    expect(off).toEqual([])
    expect(v.errors).toEqual([])
  }, 90000)
