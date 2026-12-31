/** The lines of merged cells that no cell can have as a border: over the table, where its rows are as laid out (#1164) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const e = (px: number) => px * 9525
const ln = (tag: string, w: number, color: string) => `<a:${tag} w="${e(w)}"><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:${tag}>`
const tc = (text: string, attrs = '', pr = '') => `<a:tc ${attrs}><a:txBody><a:bodyPr/><a:lstStyle/><a:p>${text && `<a:r><a:rPr lang="en-US" sz="900"/><a:t>${text}</a:t></a:r>`}</a:p></a:txBody><a:tcPr>${pr}</a:tcPr></a:tc>`
const DOWN = tc('', 'vMerge="1"')
const FILL = '<a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill>'
/**
 * Down the first column a cell of two rows and one of one, down the second one of one and one of two: along the line
 * between them red, blue and green, and the blue piece is the whole side of no cell. `third`: a column with cells of
 * their own in every row; without it the middle row has none. `said`: how many columns the file says the width of.
 */
const table = (id: number, x: number, look: string, third?: [string, string, string], said = third ? 3 : 2) => {
  const rows = [
    [tc('A', 'rowSpan="2"', ln('lnR', 6, 'FF0000') + FILL), tc('one')],
    [DOWN, tc('B', 'rowSpan="2"', ln('lnL', 10, '0000FF') + FILL)],
    [tc('C', '', ln('lnR', 4, '00B050')), DOWN],
  ].map((r, i) => `<a:tr h="${e(32)}">${r.join('')}${third ? tc(third[i]) : ''}</a:tr>`)
  return (
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="T${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${e(x)}" y="${e(40)}"/><a:ext cx="${e(third ? 270 : 180)}" cy="${e(96)}"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr ${look}/><a:tblGrid>${`<a:gridCol w="${e(90)}"/>`.repeat(said)}</a:tblGrid>${rows.join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  )
}

/** opens a deck with this on its first slide; `css`: of the page around the viewer */
async function open(tree: string, css = ''): Promise<Viewer> {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/lines.pptx', editable: true, onSave: true }, {
    setup: async (v) => {
      await v.page.route('**/gen/lines.pptx', (r) => r.fulfill({ body: file }))
      if (css) await v.page.addInitScript((css) => addEventListener('DOMContentLoaded', () => (document.head.appendChild(document.createElement('style')).textContent = css)), css)
    },
  })
  await v.page.locator('[data-slide="1"] table').first().waitFor()
  return v
}

/** of table `id`: how high its rows are, and of each line over it the colour and how far it is from its place (px of the slide) */
const measure = (v: Viewer, id: number) =>
  v.page.locator(`[data-slide="1"] [data-top="${id}"]`).first().evaluate((el) => {
    const t = el.querySelector('table')!
    const scale = el.getBoundingClientRect().width / (el as HTMLElement).offsetWidth
    const rows = [...t.rows].map((r) => r.getBoundingClientRect())
    // the line between the first two columns: where the cells on both sides of it meet
    const [a, one] = [...t.rows[0].cells].map((c) => c.getBoundingClientRect())
    const x = t.dir === 'rtl' ? a.left : a.right
    const met = Math.abs(x - (t.dir === 'rtl' ? one.right : one.left))
    const over = [...el.querySelectorAll<HTMLElement>('.de-stbl-lines > div')].map((d) => ({ r: d.getBoundingClientRect(), c: getComputedStyle(d).borderLeftColor }))
    const lines = ['rgb(255, 0, 0)', 'rgb(0, 0, 255)', 'rgb(0, 176, 80)'].map((c, i) => {
      const { r } = over.find((o) => o.c === c)!
      return Math.max(Math.abs(r.left + r.width / 2 - x), Math.abs(r.top - rows[i].top), Math.abs(r.bottom - rows[i].bottom)) / scale
    })
    // (a border here would keep the fill of the whole cell off the line, also where the line is thinner)
    const [near, far] = t.dir === 'rtl' ? (['borderLeftWidth', 'borderRightWidth'] as const) : (['borderRightWidth', 'borderLeftWidth'] as const)
    const borders = [getComputedStyle(t.rows[0].cells[0])[near], getComputedStyle(t.rows[1].cells[0])[far]]
    return { heights: rows.map((r) => Math.round(r.height / scale)), off: Math.max(met, ...lines), lines: over.length, borders }
  })

/** where the lines over each table that `sel` finds are, in % of it */
const shares = (v: Viewer, sel: string) =>
  v.page.locator(`.de-slide-frame[data-slide="1"] ${sel} .de-stbl-lines`).evaluateAll((all) => all.map((over) => [...over.querySelectorAll<HTMLElement>(':scope > div')].map((d) => [d.style.left, d.style.top, d.style.width, d.style.height].map(parseFloat))))
/** how far two lists of such places are from one another at most, in % */
const apart = (a: number[][], b: number[][]) => (a.length === b.length ? Math.max(...a.flatMap((l, i) => l.map((n, k) => Math.abs(n - b[i][k])))) : NaN)
/** the table with a thick line above its first cell: its rows are not in the middle of it */
const thick = (t: string) => t.replace('<a:lnR', ln('lnT', 12, '000000') + '<a:lnR')

const LONG = 'one two three four five six seven eight nine ten eleven twelve'

test('each piece is on the edge of its cells, in rows grown to their text too, and right-to-left', async () => {
  const v = await open(table(30, 20, '', ['p', LONG, 'q']) + table(31, 320, 'rtl="1"', ['p', LONG, 'q']) + table(32, 620, '', [LONG, 'p', 'q']))
  for (const [id, grown] of [[30, 1], [31, 1], [32, 0]]) {
    const m = await measure(v, id)
    expect(m.heights[grown]).toBeGreaterThan(60)
    expect(m).toMatchObject({ lines: 3, borders: ['0px', '0px'] })
    expect(m.off).toBeLessThan(0.6)
  }
  expect(v.errors).toEqual([])
})

test('a row whose cells are all merged with those of others keeps its height, and its piece', async () => {
  const v = await open(table(30, 20, '') + table(31, 320, 'rtl="1"'))
  for (const id of [30, 31]) {
    const m = await measure(v, id)
    expect(m.heights).toEqual([32, 32, 32])
    expect(m.off).toBeLessThan(0.6)
  }
})

test('columns the file says no width of: the pieces are where the cells came to be', async () => {
  const v = await open(table(30, 20, '', ['p', LONG, 'q'], 0) + table(31, 320, 'rtl="1"', ['p', LONG, 'q'], 0) + table(32, 620, '', undefined, 0) + table(33, 20, '', ['p', 'q', 'r'], 1).replace(`y="${e(40)}"`, `y="${e(300)}"`))
  for (const id of [30, 31, 32, 33]) {
    const m = await measure(v, id)
    expect(m.lines).toBe(3)
    expect(m.off).toBeLessThan(0.6)
  }
  expect(v.errors).toEqual([])
})

test('the pieces go with the rows while somebody types, and back with an undo', async () => {
  const v = await open(table(30, 20, '', ['p', 'q', 'r']))
  const cell = v.page.locator('[data-slide="1"] [data-top="30"] td[data-cell="1,2"]').first()
  await cell.click()
  await v.page.locator('[data-slide="1"] [contenteditable="true"]').waitFor()
  await v.page.keyboard.type(` ${LONG}`)
  await v.page.waitForFunction(() => document.querySelector('[data-slide="1"] [data-top="30"] table')!.getBoundingClientRect().height > 110)
  await v.page.waitForTimeout(100)
  expect(await v.page.locator('[data-slide="1"] [contenteditable="true"]').count()).toBe(1)
  const typed = await measure(v, 30)
  expect(typed.heights[1]).toBeGreaterThan(60)
  expect(typed.off).toBeLessThan(0.6)
  await v.page.keyboard.press('Escape')
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForFunction((h) => document.querySelector('[data-slide="1"] [data-top="30"] table')!.getBoundingClientRect().height < h, 110)
  await v.page.waitForTimeout(100)
  const back = await measure(v, 30)
  expect(back.heights[1]).toBeLessThan(typed.heights[1])
  expect(back.off).toBeLessThan(0.6)
  expect(v.errors).toEqual([])
})

test('in the shadow of their group, mirrored, scaled or slanted, the pieces are where the table has them', async () => {
  const group = (id: number, x: number, y: number, look: string, fx: string, t: string) =>
    `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G${id}"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm ${look}><a:off x="${e(x)}" y="${e(y)}"/><a:ext cx="${e(270)}" cy="${e(150)}"/><a:chOff x="0" y="0"/><a:chExt cx="${e(270)}" cy="${e(150)}"/></a:xfrm>` +
    `<a:effectLst><a:outerShdw blurRad="12700" dist="${e(100)}" dir="5400000" algn="bl" ${fx}><a:srgbClr val="FF00FF"/></a:outerShdw></a:effectLst></p:grpSpPr>${t}</p:grpSp>`
  const grown: [string, string, string] = ['p', LONG, 'q']
  const v = await open(
    group(30, 40, 40, '', 'sy="-100000"', thick(table(31, 0, '', grown))) +
      group(40, 400, 40, 'rot="2700000"', 'sx="60000" rotWithShape="1"', thick(table(41, 0, 'rtl="1"', grown))) +
      group(50, 800, 40, 'rot="5400000"', 'sy="-50000" kx="800000"', table(51, 0, '', grown)) +
      group(60, 40, 400, 'rot="900000" flipH="1"', 'sx="130000"', thick(table(61, 0, '', grown, 0))),
  )
  const copies = await shares(v, '.de-cast')
  expect(copies.length).toBe(4)
  for (const [i, id] of [30, 40, 50, 60].entries()) {
    const [table] = await shares(v, `[data-top="${id}"]`)
    expect(table.length).toBe(3)
    // (they have a length, and it is not the wrong way round)
    expect(Math.min(...table.map(([, , , high]) => high))).toBeGreaterThan(10)
    expect(apart(copies[i], table)).toBeLessThan(0.1)
  }
  expect(v.errors).toEqual([])
})

test('nor does it matter how the page turns the viewer, or how large it shows it', async () => {
  const tree = thick(table(30, 20, '', ['p', LONG, 'q'])) + thick(table(31, 320, 'rtl="1"', ['p', LONG, 'q'])) + table(32, 620, '', undefined, 0)
  const flat = await open(tree)
  for (const id of [30, 31]) expect((await measure(flat, id)).off).toBeLessThan(0.6)
  for (const how of ['rotate(30deg) skewX(10deg)', 'rotate(90deg)', 'scale(-1, 0.25)', 'scale(3)']) {
    const v = await open(tree, `body { transform: ${how} }`)
    for (const id of [30, 31, 32]) expect(apart((await shares(v, `[data-top="${id}"]`))[0], (await shares(flat, `[data-top="${id}"]`))[0])).toBeLessThan(0.1)
    expect(v.errors).toEqual([])
  }
  // (the browser's zoom: the lines are laid out a little thicker there)
  const small = await open(tree, 'body { zoom: 0.5 }')
  for (const id of [30, 31]) expect((await measure(small, id)).off).toBeLessThan(0.6)
})
