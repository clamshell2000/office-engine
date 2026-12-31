/** Whose line an edge of a table on a slide has, as PowerPoint draws it: the parts of the style merged cells reach, and which of two cells says it (#1164) */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font/book'
import { elementItems } from '../src/core/pptx/draw'
import { loosened } from '../src/core/pptx/table-edges'
import type { SlideEl, SlideModel, Stroke } from '../src/core/pptx/types'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { writeZip, type PartData } from '../src/core/zipwrite'
import { buildDeck, frame, type Deck } from './pptx-delete-deck'

const STYLE = '{AAAAAAAA-0000-0000-0000-000000001164}'
/** a line of `w` pt; 0: no line */
const ln = (w: number, color = '000000', tag = 'a:ln') => `<${tag} w="${w * 12700}">${w ? `<a:solidFill><a:srgbClr val="${color}"/></a:solidFill>` : '<a:noFill/>'}</${tag}>`
const part = (name: string, sides: Record<string, number | string>) =>
  `<a:${name}><a:tcStyle><a:tcBdr>${Object.entries(sides).map(([s, w]) => `<a:${s}>${typeof w === 'string' ? w : ln(w)}</a:${s}>`).join('')}</a:tcBdr></a:tcStyle></a:${name}>`
const all = (outer: number, inner: number) => ({ left: outer, right: outer, top: outer, bottom: outer, insideH: inner, insideV: inner })

interface Cell {
  /** what the cell says itself: attributes, and the children of its `a:tcPr` */
  attrs?: string
  pr?: string
  text?: string
}
type Table = Extract<SlideEl, { t: 'table' }>

/** the table of `rows` × `cols` cells with the style of these parts (or the one named, '' for none), as read */
async function table(rows: number, cols: number, look: string, style: string, cells: Record<string, Cell> = {}, styleId = STYLE): Promise<Table> {
  const tr = (r: number) =>
    `<a:tr h="400000">${Array.from({ length: cols }, (_, c) => `<a:tc ${cells[`${r},${c}`]?.attrs ?? ''}><a:txBody><a:bodyPr/><a:p>${cells[`${r},${c}`]?.text ? `<a:r><a:t>${cells[`${r},${c}`].text}</a:t></a:r>` : ''}</a:p></a:txBody><a:tcPr>${cells[`${r},${c}`]?.pr ?? ''}</a:tcPr></a:tc>`).join('')}</a:tr>`
  const tbl = `<a:tbl><a:tblPr ${look}>${styleId && `<a:tableStyleId>${styleId}</a:tableStyleId>`}</a:tblPr><a:tblGrid>${'<a:gridCol w="900000"/>'.repeat(cols)}</a:tblGrid>${Array.from({ length: rows }, (_, r) => tr(r)).join('')}</a:tbl>`
  const zip = await ZipArchive.open(new BlobSource(await buildDeck({ els: [[4, frame(4, 'http://schemas.openxmlformats.org/drawingml/2006/table', tbl)]], rels: [], parts: {}, types: {} } as unknown as Deck)))
  const out = new Map<string, PartData>()
  for (const e of zip.list()) if (!e.name.endsWith('/')) out.set(e.name, await zip.bytes(e.name))
  out.set('ppt/tableStyles.xml', `<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${STYLE}"><a:tblStyle styleId="${STYLE}" styleName="t">${style}</a:tblStyle></a:tblStyleLst>`)
  const engine = new Engine(() => {})
  await engine.open(await writeZip(out), { name: 'a.pptx' })
  return ((await engine.call('pptx.slide', [0])) as SlideModel).els.find((e): e is Table => e.t === 'table')!
}
const pt = (s: Stroke | undefined) => (s ? Math.round(s.w * 0.75 * 100) / 100 : 0)
/** top, right, bottom and left line of every cell, in points; of a side with several, each with its place along it */
const lines = (t: Table) =>
  t.rows.map((r) => r.cells.map((c) => (c.hidden ? '' : (['bt', 'br', 'bb', 'bl'] as const).map((side) => c.pieces?.filter((p) => p.side === side).map((p) => `${p.at}:${pt(p.stroke)}`).join('+') || pt(c[side])).join(' '))))
/** a part with a fill, and the fill of each cell shown */
const filled = (name: string, color: string) => `<a:${name}><a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></a:fill></a:tcStyle></a:${name}>`
const fills = (t: Table) => t.rows.map((r) => r.cells.map((c) => (c.hidden ? '' : c.fill?.t === 'solid' ? c.fill.c : '-')).join(' '))
/** what a cell says itself: its lines by side, in points */
const own = (sides: Record<string, number>, attrs = ''): Cell => ({ attrs, pr: ['L', 'R', 'T', 'B'].map((k) => (k in sides ? ln(sides[k], 'FF0000', `a:ln${k}`) : '')).join('') })
const RIGHT = { attrs: 'hMerge="1"' }
const DOWN = { attrs: 'vMerge="1"' }
/** the straight lines of the table in the PDF, along the rows (`y`) or the columns (`x`): where, from, to, points */
async function drawn(t: Table, at: 'x' | 'y') {
  const [g] = await elementItems(t, { fonts: new FontBook([]), part: async () => null })
  const to = at === 'y' ? 'x' : 'y'
  return (g.t === 'group' ? g.items : []).flatMap((i) => {
    if (i.t !== 'path' || !i.stroke) return []
    const [a, b] = i.d as { k: string; x: number; y: number }[]
    return b.k === 'L' && a[at] === b[at] ? [[a[at], a[to], b[to], i.stroke.width * 0.75].map(Math.round)] : []
  })
}
const WHOLE = part('wholeTbl', all(2, 1))

describe('the line of each edge of a table', () => {
  test('inner lines of a part hold between its own cells, outer ones around it', async () => {
    const style = WHOLE + part('band1H', all(3, 4)) + part('firstRow', { insideH: 9, insideV: 5 })
    expect(lines(await table(4, 2, 'firstRow="1" bandRow="1"', style))).toEqual([
      // (one row: its line between rows is between none)
      ['2 5 3 2', '2 2 3 5'],
      ['3 4 3 3', '3 3 3 4'],
      ['3 1 3 2', '3 2 3 1'],
      ['3 4 3 3', '3 3 3 4'],
    ])
    expect(lines(await table(2, 3, 'bandCol="1"', part('band1V', all(3, 4))))).toEqual([['3 3 4 3', '0 3 0 3', '3 3 4 3'], ['4 3 3 3', '0 3 0 3', '4 3 3 3']])
    // the outer lines of the whole table are not between its cells
    expect(lines(await table(2, 2, '', part('wholeTbl', { top: 2, bottom: 2, left: 2, right: 2 })))).toEqual([['2 0 0 2', '2 2 0 0'], ['0 0 2 2', '0 2 2 0']])
  })

  test('between two cells the one above, or in the column before, says its own line; the other is not looked at', async () => {
    const style = WHOLE + part('firstRow', { bottom: 3 })
    const plain = [['2 1 3 2', '2 2 3 1'], ['3 1 2 2', '3 2 2 1']]
    expect(lines(await table(2, 2, 'firstRow="1"', style, { '1,0': own({ T: 7 }), '1,1': own({ T: 0, L: 7 }), '0,1': own({ L: 0 }) }))).toEqual(plain)
    expect(lines(await table(2, 2, 'firstRow="1"', style, { '0,0': own({ B: 0.5 }), '1,0': own({ T: 7 }) }))).toEqual([['2 1 0.5 2', '2 2 3 1'], ['0.5 1 2 2', '3 2 2 1']])
    expect(lines(await table(2, 2, 'firstRow="1"', style, { '0,0': own({ R: 5 }), '0,1': own({ L: 7 }) }))).toEqual([['2 5 3 2', '2 2 3 5'], plain[1]])
    // no line said is no line, neither the style's nor the one the other says
    expect(lines(await table(2, 1, 'firstRow="1"', style, { '0,0': own({ B: 0 }), '1,0': own({ T: 7 }) }))).toEqual([['2 2 0 2'], ['0 2 2 2']])
    // at the edge of the table there is only the one
    expect(lines(await table(1, 2, '', style, { '0,0': own({ L: 5, T: 6 }), '0,1': own({ R: 0, B: 7 }) }))).toEqual([['6 1 2 5', '2 0 7 1']])
  })

  test('in a right-to-left table the side towards the next column is the left one', async () => {
    const cells = { '0,0': own({ L: 6, R: 5 }), '0,1': own({ L: 7 }), '0,2': own({ R: 8 }) }
    expect(lines(await table(1, 3, 'rtl="1"', WHOLE, cells))).toEqual([['2 6 2 5', '2 5 2 1', '2 1 2 8']])
  })

  test('beside a merged cell the one that starts later says the line', async () => {
    const wide = { '0,0': own({ B: 5 }, 'gridSpan="2"'), '0,1': { ...RIGHT, pr: ln(9, 'FF0000', 'a:lnB') } }
    // below the merged cell's first column that one says it, below the others the cell there; each piece its own
    expect(lines(await table(2, 2, '', WHOLE, { ...wide, '1,0': own({ T: 6 }), '1,1': own({ T: 7 }) }))).toEqual([['2 2 0:5+1:7 2', ''], ['5 1 2 2', '7 2 2 1']])
    expect(lines(await table(2, 2, '', WHOLE, { ...wide, '1,1': own({ T: 0 }) }))).toEqual([['2 2 0:5 2', ''], ['5 1 2 2', '0 2 2 1']])
    // (nothing said there: the style's)
    expect(lines(await table(2, 2, '', WHOLE, wide))).toEqual([['2 2 0:5+1:1 2', ''], ['5 1 2 2', '1 2 2 1']])
    // above the merged cell: the cells there
    const low = { '1,0': own({ T: 7 }, 'gridSpan="2"'), '1,1': RIGHT }
    expect(lines(await table(2, 2, '', WHOLE, { ...low, '0,0': own({ B: 5 }) }))).toEqual([['2 1 5 2', '2 2 1 1'], ['0:5+1:1 2 2 2', '']])
    // one merged cell below another, in step: the upper one, all along
    expect(lines(await table(2, 2, '', WHOLE, { ...wide, ...low }))).toEqual([['2 2 5 2', ''], ['5 2 2 2', '']])
    // at the edge of the table the merged cell, whatever those merged into it say
    expect(lines(await table(1, 2, '', WHOLE, wide))).toEqual([['2 2 5 2', '']])
    // the same along the columns
    const tall = { '0,0': own({ R: 5 }, 'rowSpan="2"'), '1,0': { ...DOWN, pr: ln(9, 'FF0000', 'a:lnR') } }
    expect(lines(await table(2, 2, '', WHOLE, { ...tall, '0,1': own({ L: 6 }), '1,1': own({ L: 7 }) }))).toEqual([['2 0:5+1:7 2 2', '2 2 1 5'], ['', '1 2 2 7']])
  })

  /** two merged cells that are not in step, with a cell before the one and after the other */
  const ACROSS = { '0,0': own({ B: 5 }, 'gridSpan="2"'), '0,1': RIGHT, '0,2': own({ B: 4 }), '1,1': own({ T: 7 }, 'gridSpan="2"'), '1,2': RIGHT }
  const DOWNWARDS = { '0,0': own({ R: 5 }, 'rowSpan="2"'), '1,0': DOWN, '2,0': own({ R: 4 }), '1,1': own({ L: 7 }, 'rowSpan="2"'), '2,1': DOWN }

  test('two merged cells that are not in step have a line of their own for each piece they share', async () => {
    expect(lines(await table(2, 3, '', WHOLE, ACROSS))).toEqual([['2 1 0:5+1:7 2', '', '2 2 4 1'], ['5 1 2 2', '0:7+1:4 2 2 1', '']])
    expect(lines(await table(3, 2, '', WHOLE, DOWNWARDS))).toEqual([['2 0:5+1:7 1 2', '2 2 1 5'], ['', '1 2 2 0:7+1:4'], ['1 4 2 2', '']])
  })

  test('in the PDF each piece is in its place', async () => {
    const [w, h] = [900000 / 9525, 400000 / 9525]
    // (two cells can say the same piece)
    const inner = (x: number[][], at: number) => [...new Set(x.filter(([a]) => a === Math.round(at)).map(String))].sort((a, b) => Number(a.split(',')[1]) - Number(b.split(',')[1]))
    expect(inner(await drawn(await table(2, 3, '', WHOLE, ACROSS), 'y'), h)).toEqual(['42,0,94,5', '42,94,189,7', '42,189,283,4'])
    expect(inner(await drawn(await table(2, 3, 'rtl="1"', WHOLE, ACROSS), 'y'), h)).toEqual(['42,0,94,4', '42,94,189,7', '42,189,283,5'])
    for (const look of ['', 'rtl="1"']) expect(inner(await drawn(await table(3, 2, look, WHOLE, DOWNWARDS), 'x'), w)).toEqual(['94,0,42,5', '94,42,84,7', '94,84,126,4'])
  })

  test('for the screen the lines along such an edge are said apart, and no cell beside it has a border there', async () => {
    const said = (t: Table) => {
      const { rows, lines: over } = loosened(t.rows, t.rtl)
      return [lines({ ...t, rows: rows.map((r) => ({ ...r, cells: r.cells.map((c) => ({ ...c, pieces: undefined })) })) }), over.map((l) => `${l.upright ? 'x' : 'y'}${l.line} ${l.from}-${l.to} ${pt(l.stroke)}`)]
    }
    expect(said(await table(2, 3, '', WHOLE, ACROSS))).toEqual([[['2 1 0 2', '', '2 2 0 1'], ['0 1 2 2', '0 2 2 1', '']], ['y1 0-1 5', 'y1 1-2 7', 'y1 2-3 4']])
    // (right-to-left: columns and lines are counted from the right)
    expect(said(await table(3, 2, 'rtl="1"', WHOLE, DOWNWARDS))[1]).toEqual(['x1 0-1 5', 'x1 1-2 7', 'x1 2-3 4'])
    // what is the same goes on in one, what is no line is none
    expect(said(await table(2, 3, '', WHOLE, { '0,0': own({ B: 0 }, 'gridSpan="3"'), '0,1': RIGHT, '0,2': RIGHT }))[1]).toEqual(['y1 1-3 1'])
    // a table without such an edge is left as it is
    const plain = await table(2, 2, '', WHOLE, { '0,0': own({}, 'gridSpan="2"'), '0,1': RIGHT })
    expect(loosened(plain.rows)).toEqual({ rows: plain.rows, lines: [] })
  })

  test('a merged cell is in the last row and column when it reaches them, in the first ones when it starts there', async () => {
    const style = filled('wholeTbl', '111111') + filled('lastCol', '222222') + filled('firstCol', '333333') + filled('lastRow', '444444') + filled('firstRow', '555555')
    const tall = { '1,0': { attrs: 'rowSpan="2"' }, '2,0': DOWN }
    expect(fills(await table(3, 2, 'firstRow="1" lastRow="1"', style, tall))).toEqual(['#555555 #555555', '#444444 #111111', ' #444444'])
    const wide = { '0,1': { attrs: 'gridSpan="2"' }, '0,2': RIGHT }
    expect(fills(await table(2, 3, 'firstCol="1" lastCol="1"', style, wide))).toEqual(['#333333 #222222 ', '#333333 #111111 #222222'])
    // its line is where the part it is in ends: over the merged cell, not in the middle of it
    const lined = WHOLE + part('lastRow', { top: 6 })
    expect(lines(await table(3, 1, 'lastRow="1"', lined, tall))).toEqual([['2 2 6 2'], ['6 2 2 2'], ['']])
  })

  test('where a merged cell reaches out of its part, the line along its side is the one that faces the table', async () => {
    const tall = { '0,1': { attrs: 'rowSpan="2"' }, '1,1': DOWN }
    const t = await table(3, 3, 'firstRow="1"', WHOLE + part('firstRow', { bottom: 6, left: 7, right: 8 }), tall)
    expect(lines(t)).toEqual([['2 1 6 7', '2 0:1+1:6 6 0:1+1:6', '2 8 6 1'], ['6 6 1 2', '', '6 2 1 6'], ['1 1 2 2', '6 1 2 1', '1 2 2 1']])
    const wide = { '1,0': { attrs: 'gridSpan="2"' }, '1,1': RIGHT }
    const u = await table(3, 3, 'firstCol="1"', WHOLE + part('firstCol', { right: 6, top: 7, bottom: 8 }), wide)
    expect(lines(u)).toEqual([['7 6 1 2', '2 1 6 6', '2 2 1 1'], ['0:1+1:6 6 0:1+1:6 2', '', '1 2 1 6'], ['1 6 8 2', '6 1 2 6', '1 2 2 1']])
  })

  test('the bands start at the first row or column when the style says nothing of it', async () => {
    const bands = filled('band1H', '111111') + filled('band2H', '222222')
    expect(fills(await table(3, 1, 'firstRow="1" bandRow="1"', bands))).toEqual(['#111111', '#222222', '#111111'])
    expect(fills(await table(3, 1, 'firstRow="1" bandRow="1"', bands + filled('firstRow', '333333')))).toEqual(['#333333', '#111111', '#222222'])
    const upright = filled('band1V', '111111') + filled('band2V', '222222')
    expect(fills(await table(1, 3, 'firstCol="1" bandCol="1"', upright))).toEqual(['#111111 #222222 #111111'])
    expect(fills(await table(1, 3, 'firstCol="1" bandCol="1"', upright + filled('firstCol', '333333')))).toEqual(['#333333 #111111 #222222'])
  })

  test('a corner cell counts only when the style has the part of its row and that of its column', async () => {
    const tcBdr = `<a:tcBdr><a:top>${ln(5)}</a:top><a:bottom>${ln(5)}</a:bottom></a:tcBdr>`
    const yellow = '<a:fill><a:solidFill><a:srgbClr val="FFFF00"/></a:solidFill></a:fill>'
    const corners = ['seCell', 'swCell', 'neCell', 'nwCell'].map((n) => `<a:${n}><a:tcTxStyle b="on"/><a:tcStyle>${tcBdr}${yellow}</a:tcStyle></a:${n}>`).join('')
    const text = Object.fromEntries(['0,0', '0,1', '0,2', '1,1', '2,0', '2,1', '2,2'].map((at) => [at, { text: at }]))
    const look = async (style: string, flags = 'firstRow="1" lastRow="1" firstCol="1" lastCol="1"') => {
      const t = await table(3, 3, flags, WHOLE + style + corners, text)
      const bold = t.rows.flatMap((r) => r.cells.flatMap((c) => c.text?.paras.flatMap((p) => p.runs.flatMap((run) => (run.b ? [run.text] : []))) ?? []))
      return { fills: fills(t), lines: lines(t), bold }
    }
    const none = { fills: ['- - -', '- - -', '- - -'], lines: lines(await table(3, 3, '', WHOLE)), bold: [] }
    const [rows, cols] = [part('firstRow', {}) + part('lastRow', {}), part('firstCol', {}) + part('lastCol', {})]
    expect(await look('')).toEqual(none)
    expect(await look(rows)).toEqual(none)
    expect(await look(cols)).toEqual(none)
    expect(await look(rows + cols, 'firstRow="1" lastRow="1"')).toEqual(none)
    expect(await look(rows + cols)).toEqual({
      fills: ['#ffff00 - #ffff00', '- - -', '#ffff00 - #ffff00'],
      lines: [['5 1 5 2', '2 1 1 1', '5 2 5 1'], ['5 1 5 2', '1 1 1 1', '5 2 5 1'], ['5 1 5 2', '1 1 2 1', '5 2 5 1']],
      bold: ['0,0', '0,2', '2,0', '2,2'],
    })
    // each by its own row and column
    expect((await look(part('firstRow', {}) + part('lastCol', {}))).fills).toEqual(['- - #ffff00', '- - -', '- - -'])
  })

  test('the first column is over the last one', async () => {
    const style = WHOLE + part('firstCol', { top: 4 }) + part('lastCol', { top: 5, bottom: 6 })
    expect(lines(await table(1, 1, 'firstCol="1" lastCol="1"', style))).toEqual([['4 2 6 2']])
    expect(fills(await table(1, 1, 'firstCol="1" lastCol="1"', filled('firstCol', '111111') + filled('lastCol', '222222')))).toEqual(['#111111'])
  })

  test('a table that names no style has a thin black grid', async () => {
    const t = await table(2, 2, '', '', { '0,0': own({ B: 0 }) }, '')
    expect(lines(t)).toEqual([['1 1 0 1', '1 1 1 1'], ['0 1 1 1', '1 1 1 1']])
    expect(t.rows[0].cells[0].bt).toMatchObject({ c: '#000000' })
    expect(t.rows[0].cells[0].fill).toBeUndefined()
  })

  test('merged cells have the lines of the edge they reach to', async () => {
    const style = WHOLE + part('firstCol', { right: 4 }) + part('firstRow', { bottom: 3 })
    const across = { '0,0': { attrs: 'gridSpan="2"' }, '0,1': RIGHT }
    expect(lines(await table(2, 2, 'firstRow="1"', style, across))).toEqual([['2 2 3 2', ''], ['3 1 2 2', '3 2 2 1']])
    const down = { '0,0': { attrs: 'rowSpan="2"' }, '1,0': DOWN }
    expect(lines(await table(2, 2, 'firstCol="1"', style, down))).toEqual([['2 4 2 2', '2 2 1 4'], ['', '1 2 2 4']])
    // marks with nothing to be merged into
    expect(lines(await table(1, 2, '', style, { '0,0': { attrs: 'hMerge="1" vMerge="1"' } }))).toEqual([['', '2 2 2 1']])
  })

  test('in a right-to-left table the first column is at the right, its line at its left', async () => {
    expect(lines(await table(1, 3, 'rtl="1" firstCol="1"', WHOLE + part('firstCol', { right: 4 })))).toEqual([['2 2 2 4', '2 4 2 1', '2 1 2 2']])
  })
})
