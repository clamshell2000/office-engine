/** One line for each edge of a table's cells, by the part of the table style that names it (#1164) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { slidePage } from '../src/core/pptx/draw'
import type { SlideEl, SlideModel, Stroke, TCell } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const e = (px: number) => px * 9525

/** a side of a part, as wide as `w` px; 0: it says there is no line */
const side = (tag: string, w: number) => `<a:${tag}><a:ln w="${e(w)}">${w ? '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>' : '<a:noFill/>'}</a:ln></a:${tag}>`
const part = (name: string, sides: string) => `<a:${name}><a:tcStyle><a:tcBdr>${sides}</a:tcBdr></a:tcStyle></a:${name}>`
const sides = (w: number, ...tags: string[]) => tags.map((t) => side(t, w)).join('')
const THIN = part('wholeTbl', sides(1, 'left', 'right', 'top', 'bottom', 'insideH', 'insideV'))
const own = (tag: string, w: number) => `<a:${tag} w="${e(w)}">${w ? '<a:solidFill><a:srgbClr val="000000"/></a:solidFill>' : '<a:noFill/>'}</a:${tag}>`

interface Cell {
  attrs?: string
  own?: string
}

async function open(parts: string, flags: string, cells: Cell[][]) {
  const z = { ...SAMPLE }
  const id = '{11111111-2222-3333-4444-555555555555}'
  z['ppt/tableStyles.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${id}"><a:tblStyle styleId="${id}" styleName="S">${parts}</a:tblStyle></a:tblStyleLst>`)
  const rows = cells.map((r) => `<a:tr h="${e(40)}">${r.map((c) => `<a:tc ${c.attrs ?? ''}><a:txBody><a:bodyPr/><a:lstStyle/><a:p/></a:txBody><a:tcPr>${c.own ?? ''}</a:tcPr></a:tc>`).join('')}</a:tr>`).join('')
  const table =
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="${e(300)}" cy="${e(120)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">` +
    `<a:tbl><a:tblPr ${flags}><a:tableStyleId>${id}</a:tableStyleId></a:tblPr><a:tblGrid>${`<a:gridCol w="${e(100)}"/>`.repeat(cells[0].length)}</a:tblGrid>${rows}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + table + xml.slice(xml.indexOf('</p:spTree>')))
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  const found = model.els.find((el): el is Extract<SlideEl, { t: 'table' }> => el.t === 'table')!
  return { z, model, cells: found.rows.map((r) => r.cells) }
}

const grid = (rows = 3, cols = 3): Cell[][] => Array.from({ length: rows }, () => Array.from({ length: cols }, () => ({})))
const w = (s: Stroke | undefined) => s?.w ?? 0
/** the widths of the lines between the rows of column `c`, from the top of the table to its bottom */
const across = (cells: TCell[][], c: number) => [w(cells[0][c].bt), ...cells.map((r) => w(r[c].bb))]
/** and between the columns of row `r` */
const down = (cells: TCell[][], r: number) => [w(cells[r][0].bl), ...cells[r].map((c) => w(c.br))]
/** both cells beside every edge say the same */
function agree(cells: TCell[][]) {
  for (let r = 0; r < cells.length; r++) {
    for (let c = 0; c < cells[r].length; c++) {
      if (cells[r + 1] && !cells[r][c].hidden && !cells[r + 1][c].hidden) expect([r, c, w(cells[r][c].bb)]).toEqual([r, c, w(cells[r + 1][c].bt)])
      if (cells[r][c + 1] && !cells[r][c].hidden && !cells[r][c + 1].hidden) expect([r, c, w(cells[r][c].br)]).toEqual([r, c, w(cells[r][c + 1].bl)])
    }
  }
}

test("a part's own side comes before insideH and insideV of a larger part (#1164)", async () => {
  const parts = THIN + part('firstRow', sides(4, 'bottom')) + part('lastRow', sides(5, 'top')) + part('firstCol', sides(6, 'right')) + part('lastCol', sides(7, 'left'))
  const { cells } = await open(parts, 'firstRow="1" lastRow="1" firstCol="1" lastCol="1"', grid())
  expect(across(cells, 1)).toEqual([1, 4, 5, 1])
  expect(down(cells, 1)).toEqual([1, 6, 7, 1])
  // (the corners are in a row and a column)
  expect(across(cells, 0)).toEqual([1, 4, 5, 1])
  agree(cells)
})

test('a part that says there is no line takes it away, and the cell above before all (#1164)', async () => {
  const cells0 = grid()
  cells0[1][1].own = own('lnB', 3)
  cells0[1][2].own = own('lnB', 0)
  // (what only the cell below says is not looked at, as in PowerPoint)
  cells0[2][0].own = own('lnT', 2)
  const { cells } = await open(THIN + part('firstRow', sides(0, 'bottom')), 'firstRow="1"', cells0)
  expect(across(cells, 0)).toEqual([1, 0, 1, 1])
  expect(across(cells, 1)).toEqual([1, 0, 3, 1])
  expect(across(cells, 2)).toEqual([1, 0, 0, 1])
  agree(cells)
})

test('a merged cell has the lines of the places it covers (#1164)', async () => {
  const cells0 = grid()
  cells0[0][0] = { attrs: 'gridSpan="2"' }
  cells0[0][1] = { attrs: 'hMerge="1"' }
  cells0[1][2] = { attrs: 'rowSpan="2"' }
  cells0[2][2] = { attrs: 'vMerge="1"' }
  const { cells } = await open(THIN + part('lastRow', sides(5, 'bottom', 'top')) + part('firstRow', sides(4, 'bottom')), 'firstRow="1" lastRow="1"', cells0)
  // (reaching into the last row, the cell has that row's line under it)
  expect(w(cells[1][2].bb)).toBe(5)
  expect(w(cells[0][0].bb)).toBe(4)
  expect([w(cells[1][0].bt), w(cells[1][1].bt), w(cells[1][2].bt)]).toEqual([4, 4, 4])
  // the cell is in the last row, all of it: the row's top line goes around it, and is not in the middle of it
  expect(w(cells[1][1].br)).toBe(5)
  expect(cells[1][2].bl).toBeUndefined()
  expect(cells[1][2].pieces?.map((p) => [p.side, p.at, w(p.stroke)])).toEqual([['bl', 0, 5], ['bl', 1, 1]])
})

test('a right-to-left table has the same lines, mirrored (#1164)', async () => {
  const { cells } = await open(THIN + part('firstCol', sides(6, 'right')), 'firstCol="1" rtl="1"', grid())
  // the first column is at the right: its line on the side of the others is its left one
  expect([w(cells[0][0].bl), w(cells[0][1].br), w(cells[0][1].bl)]).toEqual([6, 6, 1])
})

test('the PDF draws the one line of each edge (#1164)', async () => {
  const { z, model } = await open(THIN + part('firstRow', sides(4, 'bottom')), 'firstRow="1"', grid())
  const page = await slidePage(model, { fonts: new FontBook([]), part: async (n) => z[n] ?? null, onWarning: () => undefined })
  const under: number[] = []
  const walk = (items: DrawItem[]) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items)
      else if (it.t === 'path' && it.stroke && it.d.length === 2 && it.d[0].k === 'M' && it.d[1].k === 'L' && it.d[0].y === 40 && it.d[1].y === 40) under.push(it.stroke.width)
    }
  }
  walk(page.items)
  // (drawn by the cell above and by the cell below)
  expect(under.length).toBe(6)
  expect(new Set(under)).toEqual(new Set([4]))
})

test("a cell's line with a width and no paint leaves the table style's line (#1164)", async () => {
  const cells0 = grid()
  cells0[0][1].own = `<a:lnB w="${e(3)}"/>`
  const { cells } = await open(THIN, '', cells0)
  expect(across(cells, 1)).toEqual([1, 1, 1, 1])
})

test('a span that claims more than the covered cells costs no more (#1164)', async () => {
  const cells0 = grid(400, 20).map((r) => r.map(() => ({ attrs: 'rowSpan="100000" gridSpan="100000"' })))
  const at = performance.now()
  await open(THIN, '', cells0)
  expect(performance.now() - at).toBeLessThan(1500)
})
