/** How high the rows of a slide's table are: merged cells (#1556, #1760) and empty ones (#1652), as PowerPoint has them */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { slidePage } from '../src/core/pptx/draw'
import { rowHeights } from '../src/core/pptx/table-rows'
import type { SlideEl, SlideModel } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'

/** a cell that needs `n` px, over `rs` rows; `_`: one that is covered */
type C = [n: number, rs?: number] | '_'
const heights = (rows: [h: number, ...cells: C[]][]) => {
  const cells = rows.map(([, ...cs]) => cs)
  return rowHeights(
    rows.map(([h], ri) => ({ h, cells: cells[ri].map((c) => ({ colSpan: 1, rowSpan: c === '_' ? 1 : (c[1] ?? 1), hidden: c === '_' })) })),
    (ri, ci) => cells[ri][ci][0] as number,
  )
}

// (each measured in PowerPoint, with the same numbers in points)
describe('the height of a row', () => {
  test('is what the file says, or what its cells need', () => {
    expect(heights([[20, [5], [36]], [20, [5], [5]], [0, [12], [5]]])).toEqual([36, 20, 12])
  })

  test('what a merged cell needs beyond its rows goes to the last of them', () => {
    expect(heights([[20, [96, 2], [1]], [20, '_', [1]], [20, [1], [1]]])).toEqual([20, 76, 20])
    expect(heights([[20, [96, 4], [1]], [20, '_', [1]], [20, '_', [1]], [20, '_', [1]], [20, [1], [1]]])).toEqual([20, 20, 20, 36, 20])
    // (whichever is the highest, by what the file says or by the text of another cell)
    expect(heights([[70, [96, 2], [1]], [20, '_', [1]]])).toEqual([70, 26])
    expect(heights([[20, [96, 2], [1]], [50, '_', [1]]])).toEqual([20, 76])
    expect(heights([[20, [96, 2], [60]], [20, '_', [1]]])).toEqual([60, 36])
    expect(heights([[20, [96, 2], [1]], [20, '_', [60]]])).toEqual([20, 76])
    // enough room as it is
    expect(heights([[50, [96, 2], [1]], [50, '_', [1]]])).toEqual([50, 50])
  })

  test('merged cells beside one another: the one that ends first is first', () => {
    const one: C = [1]
    expect(heights([[20, [144, 3], one, one], [20, '_', [144, 3], one], [20, '_', '_', one], [20, one, '_', one], [20, one, one, one]])).toEqual([20, 20, 104, 20, 20])
    expect(heights([[20, [96, 3], one, one], [20, '_', [144, 3], one], [20, '_', '_', one], [20, one, '_', one], [20, one, one, one]])).toEqual([20, 20, 56, 68, 20])
    expect(heights([[20, [192, 4], one, one], [20, '_', [96, 2], one], [20, '_', '_', one], [20, '_', one, one], [20, one, one, one]])).toEqual([20, 20, 76, 76, 20])
    expect(heights([[20, [192, 3], [120, 2], one], [20, '_', '_', one], [20, '_', one, one], [20, one, one, one]])).toEqual([20, 100, 72, 20])
    expect(heights([[20, [192, 3], one, one], [20, '_', [120, 2], one], [20, '_', '_', one], [20, one, one, one]])).toEqual([20, 20, 152, 20])
  })

  test('a cell said to go past the end of the table goes to its last row', () => {
    expect(heights([[20, [1], [1]], [20, [96, 4], [1]], [20, '_', [1]]])).toEqual([20, 20, 76])
  })
})

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const e = (px: number) => px * 9525
const NONE = ' marL="0" marR="0" marT="0" marB="0"'
const tc = (paras: string, { at = '', pr = NONE, body = '', list = '<a:lstStyle/>' } = {}) => `<a:tc${at}><a:txBody><a:bodyPr${body}/>${list}${paras}</a:txBody><a:tcPr${pr}/></a:tc>`
/** `n` lines of 16 px */
const lines = (n: number) => '<a:p><a:r><a:rPr lang="en-US" sz="1000"/><a:t>x</a:t></a:r></a:p>'.repeat(n)
const empty = (sz?: number) => (sz ? `<a:p><a:endParaRPr lang="en-US" sz="${sz * 100}"/></a:p>` : '<a:p/>')
const small = tc(empty(1))
const table = (rows: [h: number, ...cells: string[]][], cols = rows[0].length - 1) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="${e(100 * cols)}" cy="${e(100)}"/></p:xfrm>` +
  `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid>${`<a:gridCol w="${e(100)}"/>`.repeat(cols)}</a:tblGrid>` +
  `${rows.map(([h, ...cells]) => `<a:tr h="${e(h)}">${cells.join('')}</a:tr>`).join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

/** the sample's first slide with `xml` alone on it (`part`: on another part of the deck) */
async function slide(xml: string, part = 'ppt/slides/slide1.xml') {
  const z = { ...SAMPLE }
  const put = (name: string, tree: string) => {
    const was = strFromU8(z[name])
    z[name] = strToU8(was.slice(0, was.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + was.slice(was.indexOf('</p:spTree>')))
  }
  put('ppt/slides/slide1.xml', '')
  put(part, xml)
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  const page = await slidePage(model, { fonts: new FontBook([]), part: async (n) => z[n] ?? null, onWarning: () => undefined })
  const ys = new Set<number>()
  const texts: number[] = []
  const walk = (items: DrawItem[], dy: number) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items, dy + (it.transform?.[5] ?? 0))
      else if (it.t === 'path' && it.stroke && it.d.length === 2 && 'y' in it.d[0] && 'y' in it.d[1] && it.d[0].y === it.d[1].y) ys.add(+it.d[0].y.toFixed(3))
      else if (it.t === 'text') texts.push(dy + it.y)
    }
  }
  walk(page.items, 0)
  const at = [...ys].sort((a, b) => a - b)
  return { rows: at.slice(1).map((y, i) => +(y - at[i]).toFixed(2)), texts, table: model.els.find((x): x is Extract<SlideEl, { t: 'table' }> => x.t === 'table')! }
}
const rowsOf = async (rows: [h: number, ...cells: string[]][]) => (await slide(table(rows))).rows

test('a table is as wide as its columns are together, whatever its frame says, in a group too (#1781)', async () => {
  const said = async (xml: string) => {
    const { box, frameW } = (await slide(xml)).table
    return { box, frameW }
  }
  const t = table([[40, small, small, small]])
  expect(await said(t)).toEqual({ box: { x: 0, y: 0, w: 300, h: 100 }, frameW: undefined })
  expect(await said(t.replace(`cx="${e(300)}"`, `cx="${e(90)}"`))).toEqual({ box: { x: 0, y: 0, w: 300, h: 100 }, frameW: 90 })
  expect(await said(t.replace(/<a:gridCol w="\d+"\/>/g, '<a:gridCol w="0"/>'))).toEqual({ box: { x: 0, y: 0, w: 300, h: 100 }, frameW: undefined })
  // (PowerPoint does not scale the columns of a table with its group)
  const group = `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="40" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="${e(50)}" y="0"/><a:ext cx="${e(150)}" cy="${e(50)}"/><a:chOff x="0" y="0"/><a:chExt cx="${e(300)}" cy="${e(100)}"/></a:xfrm></p:grpSpPr>${t}</p:grpSp>`
  expect((await said(group)).box).toEqual({ x: 50, y: 0, w: 300, h: 50 })
})

describe('a table in a PDF', () => {
  const down = tc(empty(), { at: ' vMerge="1"' })
  const over = (rows: number, n: number) => tc(lines(n), { at: ` rowSpan="${rows}"` })

  test('the text of a merged cell is over its own rows only (#1556)', async () => {
    const { rows, texts } = await slide(table([[32, over(2, 8), small], [32, down, small], [32, tc(lines(1)), small]]))
    expect(rows).toEqual([32, 96, 32])
    expect(texts).toHaveLength(9)
    expect(texts[7]).toBeLessThan(128)
    expect(texts[8]).toBeGreaterThan(128)
    expect(await rowsOf([[32, over(4, 10), small], [32, down, small], [32, down, small], [32, down, small], [32, small, small]])).toEqual([32, 32, 32, 64, 32])
  })

  test('an empty cell needs a line of its size (#1652)', async () => {
    expect(await rowsOf([[20, tc(empty(40)), small], [20, tc(empty(10)), tc(empty(30))], [20, tc(empty()), small]])).toEqual([64, 48, 28.8])
    // its margins, what its list style says, and each of its paragraphs
    expect(await rowsOf([[20, tc(empty(40), { pr: '' }), small], [20, tc(empty(), { list: '<a:lstStyle><a:lvl1pPr><a:defRPr sz="3000"/></a:lvl1pPr></a:lstStyle>' }), small], [20, tc(empty(20).repeat(3)), small]])).toEqual([73.6, 48, 96])
  })

  test('a covered cell and one with vertical text do not make their row higher, and what a text body says of a direction is not asked', async () => {
    const wide = tc(empty(40), { at: ' hMerge="1"' })
    expect(await rowsOf([[20, tc(lines(1), { at: ' gridSpan="2"' }), wide], [20, over(2, 1), small], [20, tc(empty(40), { at: ' vMerge="1"' }), small]])).toEqual([20, 20, 20])
    expect(await rowsOf([[20, tc(empty(40), { pr: `${NONE} vert="vert270"` }), small], [20, tc(lines(3), { body: ' vert="vert270"' }), small]])).toEqual([20, 48])
  })

  test('the space after the last paragraph of a cell takes no room, as that before the first', async () => {
    const spaced = '<a:p><a:pPr><a:spcBef><a:spcPts val="3000"/></a:spcBef><a:spcAft><a:spcPts val="1500"/></a:spcAft></a:pPr><a:r><a:rPr lang="en-US" sz="1000"/><a:t>x</a:t></a:r></a:p>'
    expect(await rowsOf([[10, tc(spaced), small], [10, tc(spaced.repeat(2)), small]])).toEqual([16, 92])
  })

  test('the empty cells of a table that is not edited, on the layout of the slide, count too', async () => {
    const layout = strFromU8(SAMPLE['ppt/slides/_rels/slide1.xml.rels']).match(/slideLayout\d+\.xml/)![0]
    const { rows, table: t } = await slide(table([[20, tc(empty(40)), small], [20, tc(empty(1)), small]]), `ppt/slideLayouts/${layout}`)
    expect(rows).toEqual([64, 20])
    expect(t.sid).toBeUndefined()
  })
})
