/** Parts of a saved workbook that agree with each other and with what Excel takes (#1204 #1208–#1212 #1243 #1247 #1283) */
import { describe, expect, test } from 'bun:test'
import { BUILTIN_FORMATS, formatValue, quotedFormat } from '../src/core/xlsx/numfmt'
import { FIELD_FORMATS } from '../src/core/convert'
import { badFormat, problems } from './xlsx-valid'
import { at, book, openBook, rows, type BookSpec, type Opened } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const X15 = 'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const SHEET = 'xl/worksheets/sheet1.xml'

const rels = (list: [string, string, string][]) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${list.map(([id, type, target]) => `<Relationship Id="${id}" Type="${type.includes(':') ? type : `${REL}/${type}`}" Target="${target}"/>`).join('')}</Relationships>`
const override = (path: string, type: string) => `<Override PartName="/${path}" ContentType="${type}"/>`

/** opens a workbook that the check takes as it is */
async function open(spec: BookSpec): Promise<Opened> {
  const src = await book(spec)
  expect(await problems(src)).toEqual([])
  return openBook(src)
}
/** saves, and the check finds nothing wrong in what was saved */
async function saved(o: Opened) {
  const out = await o.save()
  expect(await problems(out.blob)).toEqual([])
  return out
}
const call = (o: Opened, method: string, ...args: unknown[]) => o.engine.call(method as never, args as never) as Promise<any>
const op = (o: Opened, x: unknown, sheet = 0) => call(o, 'xlsx.sheetOp', sheet, x)
const range = (a: string, b = a) => ({ r0: at(a).r, c0: at(a).c, r1: at(b).r, c1: at(b).c })

describe('number formats with bare letters (#1204)', () => {
  test('letters that are no code are written in quotes, and show as before', async () => {
    const o = await open({ sheets: [{ name: 'S', rows: rows([[40, 1234]]) }] })
    await call(o, 'xlsx.format', 0, range('A1'), { numFmt: '0 kg' })
    await call(o, 'xlsx.format', 0, range('B1'), { numFmt: '#,##0 VND' })
    // (a D read as the day made a date of it)
    expect([await o.shown(0, 0, 0), await o.shown(0, 0, 1)]).toEqual(['40 kg', '1,234 VND'])
    const styles = await (await saved(o)).text('xl/styles.xml')
    expect(styles).toContain('formatCode="0 &quot;kg&quot;"')
    expect(styles).toContain('formatCode="#,##0 &quot;VND&quot;"')
  })

  test('which letters are quoted', () => {
    const cases: [string, string][] = [
      ['#,##0 đ', '#,##0 "đ"'],
      ['0.00 m²', '0.00 "m"²'],
      ['0 h', '0 "h"'],
      ['[Red]0 USD;(0 USD)', '[Red]0 "USD";(0 "USD")'],
      ['yyyy-mm-ddThh:mm', 'yyyy-mm-dd"T"hh:mm'],
      ['yyyy年m月d日', 'yyyy"年"m"月"d"日"'],
      ['0 đồng', '0 "đồng"'],
      ['General kg', 'General "kg"'],
      ['General m', 'General "m"'],
      ['@ h', '@ "h"'],
    ]
    for (const [code, want] of cases) expect(quotedFormat(code)).toBe(want)
    for (const code of [...Object.values(BUILTIN_FORMATS).filter((c) => !/[年月时]/.test(c.replace(/"[^"]*"/g, ''))), ...FIELD_FORMATS, 'mm:ss.0', 'h:mm AM/PM', '[h]:mm:ss.00', 'aaaa', 'e', '[$-411]ggge"年"m"月"', '0.00E+00', '"kg" 0', '0\\ \\k', '_(* #,##0_)', '[$€-407] #,##0']) {
      expect(quotedFormat(code)).toBe(code)
      expect(badFormat(code)).toBe(false)
    }
    for (const [code] of cases) {
      expect(badFormat(code)).toBe(true)
      expect(badFormat(quotedFormat(code))).toBe(false)
    }
    // the letters show the same quoted
    for (const code of ['0 kg', '#,##0 đ']) expect(formatValue(12.5, quotedFormat(code)).text).toBe(formatValue(12.5, code).text)
  })
})

describe('a sparkline whose cells are gone (#1208)', () => {
  const line = (f: string, cell: string) => `<x14:sparkline><xm:f>${f}</xm:f><xm:sqref>${cell}</xm:sqref></x14:sparkline>`
  const make = (group = '', attrs = '') =>
    open({
      sheets: [
        { name: 'Report', rows: rows([['a', 'b']]), tail: `<extLst><ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="${XM}"><x14:sparklineGroup${attrs}>${group}<x14:sparklines>${line('Data!A1:C1', 'B1')}${line('Data!A2:C2', 'B2')}</x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext></extLst>` },
        { name: 'Data', rows: rows([[1, 2, 3], [4, 5, 6], [7, 8, 9]]) },
      ],
    })

  test('its rows deleted: no formula, as Excel writes it; Undo gives it back', async () => {
    const o = await make()
    await o.load(1)
    await op(o, { op: 'deleteRows', at: 0, n: 1 }, 1)
    expect(await (await saved(o)).text(SHEET)).toContain('<x14:sparkline><xm:sqref>B1</xm:sqref></x14:sparkline>')
    expect((await call(o, 'xlsx.sparklines', 0)).list.map((s: any) => [s.r, s.values])).toEqual([[1, [4, 5, 6]]])
    await call(o, 'xlsx.undo')
    expect(await (await saved(o)).text(SHEET)).toContain('<xm:f>Data!A1:C1</xm:f>')
  })

  test('its columns deleted, and the dates of a date axis', async () => {
    const o = await make('<xm:f>Data!A3:C3</xm:f>', ' dateAxis="1"')
    await o.load(1)
    await op(o, { op: 'deleteRows', at: 2, n: 1 }, 1)
    const xml = await (await saved(o)).text(SHEET)
    expect(xml).not.toContain('dateAxis')
    expect(xml).toContain('<xm:f>Data!A1:C1</xm:f>')
    await op(o, { op: 'deleteCols', at: 0, n: 3 }, 1)
    expect(await (await saved(o)).text(SHEET)).not.toContain('<xm:f>')
  })

  test('the sheet of the dates deleted', async () => {
    const o = await make('<xm:f>Data!A3:C3</xm:f>', ' dateAxis="1"')
    await call(o, 'xlsx.bookOp', { op: 'delete', index: 1 })
    await saved(o)
  })
})

/** a sheet with two notes, written as Excel writes them, or with the drawing openpyxl writes */
function notes(drawing: string, part?: string) {
  const note = (ref: string, n: number) => `<comment ref="${ref}" authorId="0" xr:uid="{00000000-0006-0000-0000-00000000000${n}}"><text><t>note ${n}</t></text></comment>`
  part ??= `<comments xmlns="${NS}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr" xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"><authors><author>Ann</author></authors><commentList>${note('A3', 1)}${note('D5', 2)}</commentList></comments>`
  return open({
    sheets: [{ name: 'S', rows: rows([[1], [2], [3, 4, 5], [6], [7, 8, 9, 10]]), tail: '<legacyDrawing r:id="v"/>' }],
    types: override('xl/comments1.xml', `${CT}.comments+xml`) + '<Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': rels([['v', 'vmlDrawing', '../drawings/vmlDrawing1.vml'], ['c', 'comments', '../comments1.xml']]),
      'xl/comments1.xml': part,
      'xl/drawings/vmlDrawing1.vml': drawing,
    },
  })
}
const V = 'urn:schemas-microsoft-com:vml'
const O = 'urn:schemas-microsoft-com:office:office'
const EX = 'urn:schemas-microsoft-com:office:excel'
const excelShape = (n: number, r: number, c: number) => `<v:shape id="_x0000_s102${n}" type="#_x0000_t202" style="position:absolute;visibility:hidden"><x:ClientData ObjectType="Note"><x:Row>${r}</x:Row><x:Column>${c}</x:Column></x:ClientData></v:shape>`
const EXCEL_VML = `<xml xmlns:v="${V}" xmlns:o="${O}" xmlns:x="${EX}">${excelShape(5, 2, 0)}${excelShape(6, 4, 3)}</xml>`
/** openpyxl: a bare root, and prefixes of its own declared on each element */
const openpyxlShape = (n: number, r: number, c: number) =>
  `<ns0:shape xmlns:ns0="${V}" xmlns:ns1="${O}" xmlns:ns2="${EX}" id="_x0000_s102${n}" type="#_x0000_t202" style="position:absolute; width:108pt; visibility:hidden" fillcolor="#ffffe1" ns1:insetmode="auto"><ns0:fill color2="#ffffe1" /><ns0:textbox style="mso-direction-alt:auto"><div style="text-align:left" /></ns0:textbox><ns2:ClientData ObjectType="Note"><ns2:MoveWithCells /><ns2:Row>${r}</ns2:Row><ns2:Column>${c}</ns2:Column></ns2:ClientData></ns0:shape>`
const OPENPYXL_VML = `<xml><ns0:shapelayout xmlns:ns0="${O}" xmlns:ns1="${V}" ns1:ext="edit"><ns0:idmap ns1:ext="edit" data="1" /></ns0:shapelayout><ns0:shapetype xmlns:ns0="${V}" xmlns:ns1="${O}" id="_x0000_t202" coordsize="21600,21600" ns1:spt="202" path="m,l,21600r21600,l21600,xe"><ns0:stroke joinstyle="miter" /></ns0:shapetype>${openpyxlShape(5, 2, 0)}${openpyxlShape(6, 4, 3)}</xml>`

const comment = (o: Opened, cell: string, text: string) => {
  const id = '{00000000-0000-4000-8000-000000000001}'
  return call(o, 'xlsx.comment', id, { id, author: { name: 'Bo' }, time: '2026-01-01T00:00:00Z', text, at: { sheet: SHEET, ...at(cell) } })
}

describe('comments beside notes (#1209)', () => {
  test.each([
    ['a comment added', (o: Opened) => comment(o, 'B7', 'new')],
    ['a row inserted', (o: Opened) => op(o, { op: 'insertRows', at: 0, n: 1 })],
    ['a column inserted', (o: Opened) => op(o, { op: 'insertCols', at: 0, n: 1 })],
  ])('%s: the notes keep the namespaces they are written in', async (_, edit) => {
    const o = await notes(EXCEL_VML)
    await edit(o)
    const xml = await (await saved(o)).text('xl/comments1.xml')
    expect(xml).toContain('xr:uid=')
    expect(xml).toContain('xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"')
    expect(xml).toContain('mc:Ignorable="xr"')
  })

  test('a part written with a prefix for its own names', async () => {
    const note = (ref: string) => `<x:comment ref="${ref}" authorId="0"><x:text><x:t>${ref}</x:t></x:text></x:comment>`
    const o = await notes(EXCEL_VML, `<x:comments xmlns:x="${NS}"><x:authors><x:author>Ann</x:author></x:authors><x:commentList>${note('A3')}${note('D5')}</x:commentList></x:comments>`)
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    expect(await (await saved(o)).text('xl/comments1.xml')).toContain('<x:comment ref="A4"')
  })
})

describe('the drawing of notes openpyxl writes (#1210)', () => {
  test.each([
    ['a row deleted', (o: Opened) => op(o, { op: 'deleteRows', at: 1, n: 1 }), 2],
    ['a comment added', (o: Opened) => comment(o, 'B2', 'new'), 3],
    ['a row inserted', (o: Opened) => op(o, { op: 'insertRows', at: 0, n: 1 }), 2],
  ])('%s: the shapes are named as Excel names them, and there is one a note', async (_, edit, count) => {
    const o = await notes(OPENPYXL_VML)
    await edit(o)
    const out = await saved(o)
    const vml = await out.text('xl/drawings/vmlDrawing1.vml')
    expect(vml.match(/<v:shape /g)?.length).toBe(count)
    expect(vml.match(/ObjectType="Note"/g)?.length).toBe(count)
    expect(vml).not.toMatch(/ns\d:/)
    expect(vml.match(/<v:shapetype /g)?.length).toBe(1)
    // (and it reads again)
    const again = await openBook(out.blob)
    expect((await call(again, 'comments.list')).length).toBe(count)
  })
})

describe('a shared formula whose first cell is written again (#1211)', () => {
  const make = () =>
    open({
      sheets: [{ name: 'S', rows: rows(Array.from({ length: 6 }, (_, i) => [6 - i, 2, i === 0 ? { f: 'A1*B1', v: 12, shared: { si: 0, ref: 'C1:C6' } } : { f: '', v: (6 - i) * 2, shared: { si: 0 } }])) }],
    })

  test.each([
    ['sorted in part', (o: Opened) => op(o, { op: 'sort', range: range('A1', 'C3'), col: 0 })],
    ['sorted and undone', async (o: Opened) => (await op(o, { op: 'sort', range: range('A1', 'C3'), col: 0 }), call(o, 'xlsx.undo'))],
  ])('%s: the cells below keep their formulas', async (_, edit) => {
    const o = await make()
    await edit(o)
    const xml = await (await saved(o)).text(SHEET)
    expect(xml).toContain('<f>A4*B4</f>')
    expect(xml).toContain('<f>A6*B6</f>')
  })
})

describe('the totals row of a table (#1212)', () => {
  const table = `<table xmlns="${NS}" id="1" name="Pay" displayName="Pay" ref="A1:C4" totalsRowCount="1"><autoFilter ref="A1:C3"/><tableColumns count="3"><tableColumn id="1" name="Who" totalsRowLabel="Total"/><tableColumn id="2" name="Hours" totalsRowFunction="sum"/><tableColumn id="3" name="Pay" totalsRowFunction="custom"><totalsRowFormula>SUM(Pay[Pay])*2</totalsRowFormula></tableColumn></tableColumns></table>`
  const make = () =>
    open({
      sheets: [
        {
          name: 'S',
          rows: rows([['Who', 'Hours', 'Pay'], ['Ann', 1, 10], ['Bo', 2, 20], ['Total', { f: 'SUBTOTAL(109,Pay[Hours])', v: 3 }, { f: 'SUM(Pay[Pay])*2', v: 60 }]]),
          tail: '<tableParts count="1"><tablePart r:id="t"/></tableParts>',
        },
      ],
      types: override('xl/tables/table1.xml', `${CT}.table+xml`),
      parts: { 'xl/worksheets/_rels/sheet1.xml.rels': rels([['t', 'table', '../tables/table1.xml']]), 'xl/tables/table1.xml': table },
    })
  const part = async (o: Opened) => (await saved(o)).text('xl/tables/table1.xml')

  test('untouched, the part is as the file had it', async () => {
    const o = await make()
    await o.set(0, 'B2', '5')
    expect(await part(o)).toBe(table)
  })

  test.each(['Unit Price', 'a-b', 'A.B', 'x#1', "d's", 'a,b'])('the column renamed to %s: its sum is still one', async (name) => {
    const o = await make()
    await o.set(0, 'B1', name)
    expect(await part(o)).toContain('totalsRowFunction="sum"')
  })

  test.each([
    ['a label typed', 'A4', 'Sum', 'name="Who" totalsRowLabel="Sum"'],
    ['another function', 'B4', '=SUBTOTAL(104,Pay[Hours])', 'name="Hours" totalsRowFunction="max"'],
    ['a formula of one’s own', 'B4', '=1+1', 'name="Hours" totalsRowFunction="custom"><totalsRowFormula>1+1</totalsRowFormula>'],
    ['another formula of one’s own', 'C4', '=SUM(Pay[Pay])', '<totalsRowFormula>SUM(Pay[Pay])</totalsRowFormula>'],
    ['text in place of a function', 'B4', 'all', 'name="Hours" totalsRowLabel="all"'],
    ['a number in place of a label', 'A4', '7', 'name="Who"/>'],
    ['a number in place of a formula', 'C4', '7', 'name="Pay"/>'],
    ['a formula in place of a label', 'A4', '=SUBTOTAL(103,Pay[Who])', 'name="Who" totalsRowFunction="count"'],
  ])('%s', async (_, cell, input, want) => {
    const o = await make()
    await o.set(0, cell, input)
    expect(await part(o)).toContain(want)
    await call(o, 'xlsx.undo')
    expect(await part(o)).toBe(table)
  })

  test('Replace all, and a paste over the row', async () => {
    const o = await make()
    await call(o, 'xlsx.replace', 0, 'Total', 'Sum')
    expect(await part(o)).toContain('totalsRowLabel="Sum"')
    await op(o, { op: 'paste', range: range('A4', 'B4'), from: { r0: 9, c0: 0 }, cells: [[[2, 'End', 0], [0, 5, 0]]] })
    const xml = await part(o)
    expect(xml).toContain('totalsRowLabel="End"')
    expect(xml).not.toContain('totalsRowFunction="sum"')
  })

  test('a copy of the sheet says the same of its own table', async () => {
    const o = await make()
    await o.set(0, 'A4', 'Sum')
    await call(o, 'xlsx.bookOp', { op: 'duplicate', index: 0 })
    const out = await saved(o)
    const copy = out.paths.find((p) => /tables\/table\d+\.xml$/.test(p) && p !== 'xl/tables/table1.xml')!
    expect(await out.text(copy)).toContain('totalsRowLabel="Sum"')
  })
})

describe('slicers and timelines of a sheet that is deleted (#1243)', () => {
  const pivot = `<pivotTableDefinition xmlns="${NS}" name="PivotTable1" cacheId="1"><location ref="A3:B5" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"/></pivotTableDefinition>`
  const cache = (tag: string, name: string) => `<${tag} xmlns="${NS}" name="${name}" sourceName="Region"><pivotTables><pivotTable tabId="2" name="PivotTable1"/></pivotTables></${tag}>`
  const frame = (name: string) => `<xdr:twoCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>2</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>5</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="${name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2010/slicer"><sle:slicer xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="${name}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`
  /** the slicer and the timeline on sheet `on` (1: a dashboard; 2: with the pivot table) */
  const make = (on: 1 | 2) =>
    open({
      sheets: [1, 2].map((n) => ({
        name: n === 1 ? 'Dash' : 'Report',
        rows: rows([['x']]),
        tail:
          n === on
            ? `<drawing r:id="d"/><extLst><ext uri="{A8765BA9-456A-4dab-B4F3-ACF838C121DE}" xmlns:x14="${X14}"><x14:slicerList><x14:slicer r:id="s"/></x14:slicerList></ext><ext uri="{7E03D99C-DC04-49d9-9315-930204A7B6E9}" xmlns:x15="${X15}"><x15:timelineRefs><x15:timelineRef r:id="l"/></x15:timelineRefs></ext></extLst>`
            : '',
      })),
      names: '<definedName name="Slicer_Region">#N/A</definedName><definedName name="NativeTimeline_Date">#N/A</definedName>',
      rels: `<Relationship Id="sc" Type="http://schemas.microsoft.com/office/2007/relationships/slicerCache" Target="slicerCaches/slicerCache1.xml"/><Relationship Id="tc" Type="http://schemas.microsoft.com/office/2011/relationships/timelineCache" Target="timelineCaches/timelineCache1.xml"/>`,
      types:
        override('xl/pivotTables/pivotTable1.xml', `${CT}.pivotTable+xml`) +
        override('xl/slicerCaches/slicerCache1.xml', 'application/vnd.ms-excel.slicerCache+xml') +
        override('xl/timelineCaches/timelineCache1.xml', 'application/vnd.ms-excel.timelineCache+xml') +
        override('xl/slicers/slicer1.xml', 'application/vnd.ms-excel.slicer+xml') +
        override('xl/timelines/timeline1.xml', 'application/vnd.ms-excel.timeline+xml') +
        override('xl/drawings/drawing1.xml', 'application/vnd.openxmlformats-officedocument.drawing+xml'),
      parts: {
        'xl/workbook.xml': `<workbook xmlns="${NS}" xmlns:r="${REL}"><sheets><sheet name="Dash" sheetId="1" r:id="rId1"/><sheet name="Report" sheetId="2" r:id="rId2"/></sheets><definedNames><definedName name="NativeTimeline_Date">#N/A</definedName><definedName name="Slicer_Region">#N/A</definedName></definedNames><extLst><ext uri="{BBE1A952-AA13-448e-AADC-164F8A28A991}" xmlns:x14="${X14}"><x14:slicerCaches><x14:slicerCache r:id="sc"/></x14:slicerCaches></ext><ext uri="{D0CA8CA8-9F24-4464-BF8E-62219DCF47F9}" xmlns:x15="${X15}"><x15:timelineCacheRefs><x15:timelineCacheRef r:id="tc"/></x15:timelineCacheRefs></ext></extLst></workbook>`,
        'xl/pivotTables/pivotTable1.xml': pivot,
        'xl/worksheets/_rels/sheet2.xml.rels': rels([['p', 'pivotTable', '../pivotTables/pivotTable1.xml'], ...(on === 2 ? viewRels() : [])]),
        ...(on === 1 ? { 'xl/worksheets/_rels/sheet1.xml.rels': rels(viewRels()) } : {}),
        'xl/slicerCaches/slicerCache1.xml': cache('slicerCacheDefinition', 'Slicer_Region'),
        'xl/timelineCaches/timelineCache1.xml': cache('timelineCacheDefinition', 'NativeTimeline_Date'),
        'xl/slicers/slicer1.xml': `<slicers xmlns="${X14}"><slicer name="Region" cache="Slicer_Region" rowHeight="241300"/></slicers>`,
        'xl/timelines/timeline1.xml': `<timelines xmlns="${X15}"><timeline name="Date" cache="NativeTimeline_Date"/></timelines>`,
        'xl/drawings/drawing1.xml': `<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">${frame('Region')}${frame('Date')}</xdr:wsDr>`,
      },
    })
  const viewRels = (): [string, string, string][] => [
    ['s', 'http://schemas.microsoft.com/office/2007/relationships/slicer', '../slicers/slicer1.xml'],
    ['l', 'http://schemas.microsoft.com/office/2011/relationships/timeline', '../timelines/timeline1.xml'],
    ['d', 'drawing', '../drawings/drawing1.xml'],
  ]

  test.each([1, 2] as const)('nothing of them is left, with the slicer on sheet %d', async (on) => {
    const o = await make(on)
    await call(o, 'xlsx.bookOp', { op: 'delete', index: 1 })
    const out = await saved(o)
    expect(out.paths.filter((p) => /slicer|timeline/i.test(p))).toEqual([])
    const wb = await out.text('xl/workbook.xml')
    expect(wb).not.toMatch(/slicerCache|timelineCache|Slicer_Region|NativeTimeline|extLst/)
    if (on === 1) {
      expect(await out.text(SHEET)).not.toMatch(/slicerList|timelineRefs|extLst/)
      expect(await out.text('xl/drawings/drawing1.xml')).not.toContain('twoCellAnchor')
    }
  })

  test('another sheet deleted leaves them', async () => {
    const o = await make(2)
    await call(o, 'xlsx.bookOp', { op: 'delete', index: 0 })
    const out = await saved(o)
    expect(out.paths.filter((p) => /slicerCache|timelineCache/.test(p)).length).toBe(2)
  })
})

describe('the fields of a query table (#1247)', () => {
  const make = () =>
    open({
      sheets: [{ name: 'S', rows: rows([['A', 'B', 'C'], [1, 2, 3], [4, 5, 6]]), tail: '<tableParts count="1"><tablePart r:id="t"/></tableParts>' }],
      types: override('xl/tables/table1.xml', `${CT}.table+xml`) + override('xl/queryTables/queryTable1.xml', `${CT}.queryTable+xml`),
      parts: {
        'xl/worksheets/_rels/sheet1.xml.rels': rels([['t', 'table', '../tables/table1.xml']]),
        'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="Q" displayName="Q" ref="A1:C3" tableType="queryTable" totalsRowShown="0"><autoFilter ref="A1:C3"/><tableColumns count="3">${['A', 'B', 'C'].map((n, i) => `<tableColumn id="${i + 1}" uniqueName="${i + 1}" name="${n}" queryTableFieldId="${i + 1}"/>`).join('')}</tableColumns></table>`,
        'xl/tables/_rels/table1.xml.rels': rels([['q', 'queryTable', '../queryTables/queryTable1.xml']]),
        'xl/queryTables/queryTable1.xml': `<queryTable xmlns="${NS}" name="Q" connectionId="1"><queryTableRefresh nextId="4"><queryTableFields count="3">${['A', 'B', 'C'].map((n, i) => `<queryTableField id="${i + 1}" name="${n}" tableColumnId="${i + 1}"/>`).join('')}</queryTableFields></queryTableRefresh></queryTable>`,
      },
    })
  const fields = async (o: Opened) => [...(await (await saved(o)).text('xl/queryTables/queryTable1.xml')).matchAll(/<queryTableField [^>]*?\/>/g)].map((m) => m[0].replace(/<queryTableField |\/>| name="\w"/g, ''))

  test('a column inserted, deleted, and both undone', async () => {
    const o = await make()
    await op(o, { op: 'insertCols', at: 1, n: 1 })
    expect(await fields(o)).toEqual(['id="1" tableColumnId="1"', 'id="4" dataBound="0" tableColumnId="4"', 'id="2" tableColumnId="2"', 'id="3" tableColumnId="3"'])
    await call(o, 'xlsx.undo')
    expect((await fields(o)).length).toBe(3)
    await op(o, { op: 'deleteCols', at: 2, n: 1 })
    expect(await fields(o)).toEqual(['id="1" tableColumnId="1"', 'id="2" tableColumnId="2"'])
    // (the number of a column that went is given to the next one made)
    await op(o, { op: 'insertCols', at: 1, n: 1 })
    expect((await fields(o)).length).toBe(3)
  })
})

describe('the source of a list (#1283)', () => {
  const make = () => open({ sheets: [{ name: 'S', rows: rows([['Pen'], ['Book']]) }, { name: 'Other', rows: '' }], names: '<definedName name="Stock">S!$A$1:$A$2</definedName><definedName name="Mine" localSheetId="1">S!$A$1</definedName>' })
  const give = (o: Opened, source: string) => op(o, { op: 'validate', range: range('C1'), rule: { source } })

  test('words that name no cells are refused', async () => {
    const o = await make()
    for (const source of ['Pen Book', 'Pen', 'Mine', 'Nowhere!A1:A2', 'Stock Pen', '1,2', '"a"&"b"', 'SUM(A1:A2)', '5']) await expect(give(o, source)).rejects.toThrow('range')
    await saved(o)
  })

  test('ranges, names and what gives a range are taken', async () => {
    const o = await make()
    for (const source of ['$A$1:$A$2', '=Other!$A$1:$A$9', 'stock', 'S!Stock', 'OFFSET($A$1,0,0,2,1)', 'INDIRECT("A1:A2")', '$A:$A', 'DROP($A$1:$A$2,1)', 'TAKE($A$1:$A$2,1)', 'Stock $A$1:$A$2', '$A$1:INDEX($A:$A,2)']) await give(o, source)
    await saved(o)
  })
})
