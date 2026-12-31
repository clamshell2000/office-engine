/** The categories of a chart over two columns are two levels, however the part stored the reference (#1303) */
import { expect, test } from 'bun:test'
import type { SheetDrawing } from '../src/core/xlsx/drawings'
import { book, openBook, rows } from './xlsx-builder'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const XDR = 'http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing'
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
const rels = (type: string, target: string) => `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/${type}" Target="${target}"/></Relationships>`

/** years (numbers or texts) and quarters in A2:B9, values in C2:C9; the same turned over in E2:L4 */
const grid = (year: (y: number) => number | string) => [
  ['Year', 'Quarter', 'Sales', null, ...Array.from({ length: 8 }, (_, k) => (k % 4 ? null : year(2025 + k / 4)))],
  ...Array.from({ length: 8 }, (_, k) => [k % 4 ? null : year(2025 + k / 4), `Q${(k % 4) + 1}`, 70 + k]),
]

async function chart(cat: string, val: string, opts: { year?: (y: number) => number | string; type?: string; names?: string; table?: boolean } = {}) {
  const g = grid(opts.year ?? ((y) => y))
  // (row 2 and 3 to the right of the data: the quarters and values in rows)
  const sheet = g.map((r, i) => (i === 1 ? [...r, null, ...Array.from({ length: 8 }, (_, k) => `Q${(k % 4) + 1}`)] : i === 2 ? [...r, null, ...Array.from({ length: 8 }, (_, k) => 70 + k)] : r))
  const ser = `<c:ser><c:idx val="0"/><c:order val="0"/>${cat}<c:val><c:numRef><c:f>${val}</c:f></c:numRef></c:val></c:ser>`
  const part = `${XML}<c:chartSpace xmlns:c="${C}" xmlns:a="${A}" xmlns:r="${REL}"><c:chart><c:plotArea><c:layout/><c:${opts.type ?? 'bar'}Chart>${opts.type ? '' : '<c:barDir val="col"/>'}${ser}<c:axId val="1"/><c:axId val="2"/></c:${opts.type ?? 'bar'}Chart><c:catAx><c:axId val="1"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`
  const file = await book({
    names: opts.names,
    sheets: [{ name: 'Data', rows: rows(sheet), tail: '<drawing r:id="rId1"/>' }],
    types: '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/><Override PartName="/xl/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rels('drawing', '../drawings/drawing1.xml'),
      'xl/drawings/drawing1.xml': `${XML}<xdr:wsDr xmlns:xdr="${XDR}" xmlns:a="${A}" xmlns:r="${REL}" xmlns:c="${C}"><xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="4000000" cy="3000000"/><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Chart 1"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="${C}"><c:chart r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>`,
      'xl/drawings/_rels/drawing1.xml.rels': rels('chart', '../charts/chart1.xml'),
      'xl/charts/chart1.xml': part,
    },
  })
  const o = await openBook(file)
  const [d] = (await o.engine.call('xlsx.drawings' as never, [0] as never)) as unknown as SheetDrawing[]
  return { o, series: d.model!.groups[0].series[0] }
}

const ref = (f: string, kind = 'numRef') => `<c:cat><c:${kind}><c:f>${f}</c:f></c:${kind}></c:cat>`
const QUARTERS = ['Q1', 'Q2', 'Q3', 'Q4', 'Q1', 'Q2', 'Q3', 'Q4']
const OUTER = [['2025', '', '', '', '2026', '', '', '']]
const read = (s: { cats: string[]; catLevels?: string[][] }) => [s.cats, s.catLevels]

test('two columns are two levels, stored as numbers, as texts or as levels', async () => {
  for (const kind of ['numRef', 'strRef', 'multiLvlStrRef']) expect(read((await chart(ref('Data!$A$2:$B$9', kind), 'Data!$C$2:$C$9')).series)).toEqual([QUARTERS, OUTER])
  // years that are texts
  expect(read((await chart(ref('Data!$A$2:$B$9'), 'Data!$C$2:$C$9', { year: (y) => `FY${y}` })).series)).toEqual([QUARTERS, [['FY2025', '', '', '', 'FY2026', '', '', '']]])
})

test('each level has the format of its own cells: years over days are no days', async () => {
  const { o } = await chart(ref('Data!$A$2:$B$9'), 'Data!$C$2:$C$9')
  await o.engine.call('xlsx.set' as never, [0, Array.from({ length: 8 }, (_, k) => ({ r: k + 1, c: 1, input: String(46023 + k) }))] as never)
  await o.engine.call('xlsx.format' as never, [0, { r0: 1, c0: 1, r1: 8, c1: 1 }, { numFmt: 'yyyy-mm-dd' }] as never)
  const [d] = (await o.engine.call('xlsx.drawings' as never, [0] as never)) as unknown as SheetDrawing[]
  const s = d.model!.groups[0].series[0]
  expect([s.cats[0], s.cats[7]]).toEqual(['2026-01-01', '2026-01-08'])
  expect(s.catLevels).toEqual(OUTER)
})

test('categories in rows', async () => {
  expect(read((await chart(ref('Data!$E$1:$L$2'), 'Data!$E$3:$L$3')).series)).toEqual([QUARTERS, OUTER])
})

test('a reference by a name or a table', async () => {
  const names = '<definedName name="Cats">Data!$A$2:$B$9</definedName><definedName name="Grown">OFFSET(Data!$A$2,0,0,COUNTA(Data!$B$2:$B$100),2)</definedName>'
  for (const f of ['Cats', '[0]!Cats', 'Data!Cats', 'Grown']) expect(read((await chart(ref(f), 'Data!$C$2:$C$9', { names })).series)).toEqual([QUARTERS, OUTER])
})

test('ranges that do not go together give the labels next to the axis alone', async () => {
  const s = (await chart(ref('Data!$A$2:$B$9'), 'Data!$C$2:$C$5')).series
  expect(s.cats.slice(0, 4)).toEqual(QUARTERS.slice(0, 4))
  expect(s.catLevels).toBeUndefined()
})

test('a scatter chart has no levels, and a chart that was only read is saved as it was', async () => {
  const s = (await chart('<c:xVal><c:numRef><c:f>Data!$A$2:$B$9</c:f></c:numRef></c:xVal>', 'Data!$C$2:$C$9', { type: 'scatter' })).series
  expect(s.catLevels).toBeUndefined()
  const { o } = await chart(ref('Data!$A$2:$B$9'), 'Data!$C$2:$C$9')
  await o.set(0, 'C2', '5')
  expect(await (await o.save()).text('xl/charts/chart1.xml')).toContain('<c:numRef><c:f>Data!$A$2:$B$9</c:f></c:numRef>')
})

test('categories of one row or one column are one level, also where the values run the other way', async () => {
  for (const [cat, val] of [['Data!$E$2:$L$2', 'Data!$C$2:$C$9'], ['Data!$B$2:$B$9', 'Data!$E$3:$L$3']]) {
    for (const kind of ['numRef', 'strRef']) expect(read((await chart(ref(cat, kind), val)).series)).toEqual([QUARTERS, undefined])
  }
})

test('two columns of categories stay two levels where the values are in a row', async () => {
  expect(read((await chart(ref('Data!$A$2:$B$9'), 'Data!$E$3:$L$3')).series)).toEqual([QUARTERS, OUTER])
})
