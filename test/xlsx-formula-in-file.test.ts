/**
 * The text of a formula as a file holds it and as a person types it: what a file says of a name (`Stock[]`,
 * `_xleta.SUM`), the ways other programs write the same reference, and what Excel does not read.
 * (#1526, #1527, #1528, #1529, #1532, #1575, #1591, #1592)
 */
import { describe, expect, test } from 'bun:test'
import { compact, startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { SheetOp } from '../src/core/xlsx/types'
import { at, book, openBook, rows, type CellSpec, type Opened } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SHEET = 'xl/worksheets/sheet1.xml'
const TABLE = 'xl/tables/table1.xml'

type Grid = (CellSpec | null)[][]
const STOCK: Grid = [['Item', 'Qty', 'Price'], ['Pen', 10, 2], ['Ink', 20, 3.5], ['Pad', 30, 9]]

interface Spec {
  /** cells of the first sheet beside the table, by address */
  cells?: Record<string, CellSpec>
  names?: string
  /** more sheets, with their rows */
  more?: [string, Grid][]
  /** the file links to so many workbooks */
  links?: number
  calcPr?: string
  /** more in `<tableColumn>` of the last column */
  column?: string
  totals?: boolean
  /** the name of the table, where it is not Stock */
  table?: string
}

/** a workbook with the table Stock in A1:C4 of its first sheet */
function workbook({ cells = {}, names, more = [], links = 0, calcPr, column = '', totals, table = 'Stock' }: Spec = {}) {
  const grid: Grid = STOCK.map((r) => [...r])
  if (totals) grid.push(['Total', null, null])
  for (const [ref, v] of Object.entries(cells)) {
    const { r, c } = at(ref)
    while (grid.length <= r) grid.push([])
    while (grid[r].length <= c) grid[r].push(null)
    grid[r][c] = v
  }
  return book({
    sheets: [{ name: 'Data', rows: rows(grid), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }, ...more.map(([name, g]) => ({ name, rows: rows(g) }))],
    names,
    calcPr: (links ? `<externalReferences>${Array.from({ length: links }, () => '<externalReference r:id="rIdX"/>').join('')}</externalReferences>` : '') + (calcPr ?? ''),
    types:
      '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>' +
      (links ? '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/>' : ''),
    rels: links ? `<Relationship Id="rIdX" Type="${REL}/externalLink" Target="externalLinks/externalLink1.xml"/>` : '',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      [TABLE]: `<table xmlns="${NS}" id="1" name="${table}" displayName="${table}" ref="A1:C${totals ? 5 : 4}"${totals ? ' totalsRowCount="1"' : ''}><autoFilter ref="A1:C4"/><tableColumns count="3"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/><tableColumn id="3" name="Price">${column}</tableColumn></tableColumns></table>`,
      ...(links
        ? {
            'xl/externalLinks/externalLink1.xml': `<externalLink xmlns="${NS}" xmlns:r="${REL}"><externalBook r:id="rId1"><sheetNames><sheetName val="Sheet1"/></sheetNames><sheetDataSet><sheetData sheetId="0"><row r="1"><cell r="A1"><v>7</v></cell></row></sheetData></sheetDataSet></externalBook></externalLink>`,
            'xl/externalLinks/_rels/externalLink1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/externalLinkPath" Target="other.xlsx" TargetMode="External"/></Relationships>`,
          }
        : {}),
    },
  })
}

const open = async (spec?: Spec) => openBook(await workbook(spec))
const shown = (o: Opened, ref: string, sheet = 0) => o.shown(sheet, at(ref).r, at(ref).c)
const bar = (o: Opened, ref: string, sheet = 0) => o.formula(sheet, at(ref).r, at(ref).c)
const op = (o: Opened, x: SheetOp, sheet = 0) => o.engine.call('xlsx.sheetOp', [sheet, x])
const digest = (o: Opened) => o.engine.call('collab.digest', [])
const plain = (s: string) => s.replace(/&gt;/g, '>').replace(/&lt;/g, '<').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&')
/** the `<f>` of a cell in the XML of a sheet; undefined: the cell has none */
const inFile = (xml: string, ref: string) => {
  const f = /<f[^>]*>([\s\S]*?)<\/f>/.exec(new RegExp(`<c r="${ref}"[^>]*>[\\s\\S]*?</c>`).exec(xml)?.[0] ?? '')?.[1]
  return f === undefined ? undefined : plain(f)
}
/** saves; what the file says of `ref`, and the file opened again: it has to be the same workbook */
async function saved(o: Opened, ref = 'F2') {
  const zip = await o.save()
  const again = await openBook(zip.blob)
  expect(await digest(again)).toBe(await digest(o))
  return { f: inFile(await zip.text(SHEET), ref), zip, again }
}

/** `input` typed in F2 of Data: `f` in the file, `show` what the cell shows, `reads` its text in the bar where not as typed */
async function typed(spec: Spec, input: string, f: string, show: string, reads = input) {
  const o = await open(spec)
  await o.set(0, 'F2', input)
  expect(await bar(o, 'F2')).toBe(reads)
  expect(await shown(o, 'F2')).toBe(show)
  const s = await saved(o)
  expect(s.f).toBe(f)
  expect(await bar(s.again, 'F2')).toBe(reads)
  // (computed there, not read from the file: something it reads changes and changes back)
  await s.again.set(0, 'B2', '1000')
  await s.again.set(0, 'B2', '10')
  expect(await shown(s.again, 'F2')).toBe(show)
  return s
}

const refused = (o: Opened, input: string) =>
  o.engine.call('xlsx.set', [0, [{ ...at('F2'), input }], { validate: true }]).then(
    () => '',
    (e: Error) => e.message,
  )

describe('a table named alone is `Stock[]` in the file (#1526)', () => {
  for (const [input, f, show] of [
    ['=VLOOKUP("Pen",Stock,3,FALSE)', 'VLOOKUP("Pen",Stock[],3,FALSE)', '2'],
    ['=INDEX(Stock,2,3)', 'INDEX(Stock[],2,3)', '3.5'],
    ['=ROWS(Stock)', 'ROWS(Stock[])', '3'],
    ['=ROWS(stock)', 'ROWS(stock[])', '3'],
    ['=SUM(FILTER(Stock,Stock[Qty]>15))', 'SUM(_xlfn._xlws.FILTER(Stock[],Stock[Qty]>15))', '62.5'],
    ['=SUM(XLOOKUP("Pen",Stock[Item],Stock))', 'SUM(_xlfn.XLOOKUP("Pen",Stock[Item],Stock[]))', '12'],
    ['=Stock', 'Stock[]', 'Pen'],
    ['=SUM(Stock 3:3)', 'SUM(Stock[] 3:3)', '23.5'],
  ]) test(input, async () => void (await typed({}, input, f, show)))

  test('one of the file, and one typed so, reads as Excel shows it', async () => {
    const o = await open({ cells: { F2: { f: 'ROWS(Stock[])', v: 3 } } })
    expect(await bar(o, 'F2')).toBe('=ROWS(Stock)')
    await o.set(0, 'F3', '=ROWS(Stock[])')
    expect([await bar(o, 'F3'), await shown(o, 'F3')]).toEqual(['=ROWS(Stock)', '3'])
    expect((await saved(o, 'F3')).f).toBe('ROWS(Stock[])')
  })

  test('a name of the formula or of the workbook comes before the table', async () => {
    await typed({}, '=LET(Stock,5,Stock+1)', '_xlfn.LET(_xlpm.Stock,5,_xlpm.Stock+1)', '6')
    // (the table can then be said with its brackets only, and goes on being)
    await typed({}, '=LET(Stock,5,ROWS(Stock[])+Stock)', '_xlfn.LET(_xlpm.Stock,5,ROWS(Stock[])+_xlpm.Stock)', '8')
    await typed({ names: '<definedName name="Stock" localSheetId="0">Data!$B$3</definedName>' }, '=SUM(Stock)', 'SUM(Stock)', '20')
  })

  test('a table whose name is the start of an address past the last column, beside a name of the same letters', async () => {
    const o = await open({ table: 'YTD2025', names: '<definedName name="YTD2024">Data!$B$3</definedName>' })
    await o.set(0, 'F2', '=SUM(YTD2024)')
    await o.set(0, 'F3', '=SUM(YTD2025)')
    expect([await shown(o, 'F2'), await shown(o, 'F3')]).toEqual(['20', '74.5'])
    const s = await saved(o)
    expect([s.f, inFile(await s.zip.text(SHEET), 'F3')]).toEqual(['SUM(YTD2024)', 'SUM(YTD2025[])'])
  })

  test('the table a copy of the sheet makes is said in a formula typed before it was there', async () => {
    const o = await open()
    await o.set(0, 'F2', '=ROWS(Stock2)')
    await o.set(0, 'F3', '=ROWS(Stock)')
    expect(inFile(await (await o.save()).text(SHEET), 'F2')).toBe('ROWS(Stock2)')
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
    const { zip, f } = await saved(o)
    expect(f).toBe('ROWS(Stock2[])')
    expect(await shown(o, 'F2')).toBe('3')
    expect(inFile(await zip.text('xl/worksheets/sheet2.xml'), 'F3')).toBe('ROWS(Stock2[])')
  })

  test('a table that goes, by the sheet or its columns, leaves #REF!', async () => {
    const o = await open({ more: [['Sum', [[1]]]] })
    await o.load(1)
    await o.set(1, 'A2', '=ROWS(Stock)')
    await o.engine.call('xlsx.bookOp', [{ op: 'delete', index: 0 }])
    expect(await bar(o, 'A2')).toBe('=ROWS(#REF!)')
  })
})

describe('a function named as an argument is `_xleta.SUM` in the file (#1528)', () => {
  for (const [input, f, show, reads] of [
    ['=SUM(BYROW(B2:C4,SUM))', 'SUM(_xlfn.BYROW(B2:C4,_xleta.SUM))', '74.5'],
    ['=SUM(BYCOL(B2:C4,max))', 'SUM(_xlfn.BYCOL(B2:C4,_xleta.MAX))', '39', '=SUM(BYCOL(B2:C4,MAX))'],
    ['=REDUCE(0,B2:B4,SUM)', '_xlfn.REDUCE(0,B2:B4,_xleta.SUM)', '60'],
    ['=SUM(MAP(B2:B4,C2:C4,SUM))', 'SUM(_xlfn.MAP(B2:B4,C2:C4,_xleta.SUM))', '74.5'],
    ['=INDEX(GROUPBY(A2:A4,B2:B4,SUM),4,2)', 'INDEX(_xlfn.GROUPBY(A2:A4,B2:B4,_xleta.SUM),4,2)', '60'],
    ['=LET(f,SUM,f(B2:B4))', '_xlfn.LET(_xlpm.f,_xleta.SUM,_xlpm.f(B2:B4))', '60'],
    ['=LAMBDA(f,f(B2:B4))(SUM)', '_xlfn.LAMBDA(_xlpm.f,_xlpm.f(B2:B4))(_xleta.SUM)', '60'],
    ['=SUM(BYROW(B2:C4,(SUM)))', 'SUM(_xlfn.BYROW(B2:C4,(_xleta.SUM)))', '74.5'],
  ]) test(input, async () => void (await typed({}, input, f, show, reads)))

  test('one of the file follows an edit, and shows as it is typed', async () => {
    const o = await open({ cells: { F2: { f: 'SUM(_xlfn.BYROW(B2:C4,_xleta.SUM))', v: 74.5 } } })
    expect(await bar(o, 'F2')).toBe('=SUM(BYROW(B2:C4,SUM))')
    await o.set(0, 'B2', '1000')
    expect(await shown(o, 'F2')).toBe('1064.5')
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    expect((await saved(o, 'F3')).f).toBe('SUM(_xlfn.BYROW(B3:C5,_xleta.SUM))')
  })

  test('a name of the formula or of the workbook comes before the function', async () => {
    await typed({}, '=LET(max,5,SUM(max,1))', '_xlfn.LET(_xlpm.max,5,SUM(_xlpm.max,1))', '6')
    await typed({ names: '<definedName name="Rate">Data!$B$3</definedName>' }, '=SUM(Rate,1)', 'SUM(Rate,1)', '21')
    // (a file with both: what it says is the function)
    const o = await open({ names: '<definedName name="Max">Data!$B$3</definedName>', cells: { F2: { f: 'SUM(_xlfn.BYCOL(B2:C4,_xleta.MAX))', v: 39 } } })
    await o.set(0, 'B2', '1000')
    expect(await shown(o, 'F2')).toBe('1009')
    expect((await saved(o)).f).toBe('SUM(_xlfn.BYCOL(B2:C4,_xleta.MAX))')
    // (a macro of that name is a name too)
    const macro = await open({ names: '<definedName name="Max" function="1" xlm="1">Data!$B$3</definedName>', cells: { F2: { f: 'SUM(_xlfn.BYCOL(B2:C4,_xleta.MAX))', v: 39 } } })
    await op(macro, { op: 'insertRows', at: 0, n: 1 })
    expect((await saved(macro, 'F3')).f).toBe('SUM(_xlfn.BYCOL(B3:C5,_xleta.MAX))')
  })
})

describe('parts of a structured reference without brackets of their own (#1529)', () => {
  test('the column and the sum of a file of XlsxWriter are computed', async () => {
    const f = '[[#This Row],Qty]*2'
    const o = await open({ cells: { C2: { f, v: 0 }, C3: { f, v: 0 }, C4: { f, v: 0 }, F2: { f: 'SUM(Stock[[#Data],Price])', v: 0 } }, column: `<calculatedColumnFormula>${f}</calculatedColumnFormula>`, calcPr: '<calcPr calcId="124519" fullCalcOnLoad="1"/>' })
    expect([await shown(o, 'C2'), await shown(o, 'C4'), await shown(o, 'F2')]).toEqual(['20', '60', '120'])
    expect([await bar(o, 'C2'), await bar(o, 'F2')]).toEqual(['=[@Qty]*2', '=SUM(Stock[[#Data],[Price]])'])
    await o.set(0, 'B2', '100')
    expect([await shown(o, 'C2'), await shown(o, 'F2')]).toEqual(['200', '300'])
    // a row put into the table gets the formula of the column
    await op(o, { op: 'insertRows', at: 2, n: 1 })
    expect(await bar(o, 'C3')).toBe('=[@Qty]*2')
    // the column renamed: the cells and the table's own formula follow
    await o.set(0, 'B1', 'Count')
    expect(await bar(o, 'C2')).toBe('=[@Count]*2')
    const zip = await o.save()
    expect(plain(await zip.text(TABLE))).toContain('[[#This Row],[Count]]*2</calculatedColumnFormula>')
    expect(inFile(await zip.text(SHEET), 'C3')).toBe('Stock[[#This Row],[Count]]*2')
  })
  for (const [f, show, reads] of [
    ['SUM(Stock[[#All],Qty])', '60', '=SUM(Stock[[#All],[Qty]])'],
    ['COUNTA(Stock[[#Headers],Qty:Price])', '2', '=COUNTA(Stock[[#Headers],[Qty]:[Price]])'],
    ['SUM(Stock[[Qty]:Price])', '74.5', '=SUM(Stock[[Qty]:[Price]])'],
    ['SUM(Stock[#Data,[Qty]])', '60', '=SUM(Stock[[#Data],[Qty]])'],
  ]) {
    test(f, async () => {
      const o = await open({ cells: { F2: { f, v: 0 } }, calcPr: '<calcPr fullCalcOnLoad="1"/>' })
      expect([await shown(o, 'F2'), await bar(o, 'F2')]).toEqual([show, reads])
    })
  }
})

describe('`[0]!Costs` is a name of the workbook itself (#1591)', () => {
  const names = '<definedName name="Costs">Data!$B$2:$B$3</definedName><definedName name="Costs" localSheetId="0">Data!$B$4</definedName><definedName name="Twice">_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)</definedName>'
  test('it follows an edit, is the one of the workbook where the sheet has one too, and stays as written', async () => {
    const o = await open({ names, cells: { F2: { f: 'SUM([0]!Costs)', v: 30 }, F3: { f: 'SUM(Costs)', v: 30 }, F4: { f: '[0]!Twice(4)' } } })
    expect(await shown(o, 'F4')).toBe('8')
    await o.set(0, 'B2', '100')
    expect([await shown(o, 'F2'), await shown(o, 'F3')]).toEqual(['120', '30'])
    await op(o, { op: 'insertRows', at: 1, n: 1 })
    expect((await saved(o, 'F3')).f).toBe('SUM([0]!Costs)')
  })
  test('without a stored result, typed, and of a table', async () => {
    const o = await open({ names, cells: { F2: { f: 'SUM([0]!Costs)' }, F3: { f: 'SUM([0]!Stock[Qty])' }, F4: { f: 'SUM([0]!Nope)' } } })
    expect([await shown(o, 'F2'), await shown(o, 'F3'), await shown(o, 'F4')]).toEqual(['30', '60', '#NAME?'])
    await typed({ names }, '=SUM([0]!Costs)', 'SUM([0]!Costs)', '30')
  })
  test('a name of another workbook leaves the rest of its formula one that is followed', async () => {
    const o = await open({ links: 1, cells: { F2: { f: '[1]!Rate*B2', v: 5 } } })
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    expect([await bar(o, 'F3'), await shown(o, 'F3')]).toEqual(['=[1]!Rate*B3', '5'])
  })
  test('the table of a sheet that is copied or deleted is followed with it too', async () => {
    const o = await open({ more: [['Sum', [[1]]]], cells: { F2: { f: 'ROWS([0]!Stock)', v: 3 } } })
    await o.load(1)
    await o.set(1, 'A2', '=ROWS([0]!Stock)')
    expect(await shown(o, 'A2', 1)).toBe('3')
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
    expect(await bar(o, 'F2', 1)).toBe('=ROWS(Stock2)')
    await o.engine.call('xlsx.bookOp', [{ op: 'delete', index: 0 }])
    expect(await bar(o, 'A2', 1)).toBe('=ROWS(#REF!)')
  })
})

describe('names of sheets that need quotes (#1575, #1532)', () => {
  const q = (n: number): Grid => [[n], [n]]
  const more: [string, Grid][] = [['Q1', q(100)], ['Q2', q(200)], ['Jan26', q(1)], ['Feb26', q(2)], ['TRUE', q(5)], ['RC', q(6)], ['2026', q(7)]]
  const all = async (input: string, f: string, show: string) => {
    const o = await open({ more })
    for (let i = 1; i <= more.length; i++) await o.load(i)
    await o.set(0, 'F2', input)
    expect([await bar(o, 'F2'), await shown(o, 'F2')]).toEqual([`=${f}`, show])
    // (filled, and moved by a row: the quotes stay)
    await op(o, { op: 'fill', range: { r0: 1, c0: 5, r1: 2, c1: 5 }, dir: 'down' })
    expect(await bar(o, 'F3')).toBe(`=${f.replace('A1', 'A2')}`)
    expect((await saved(o)).f).toBe(f)
  }
  for (const [input, f, show] of [
    ['=SUM(Q1:Q2!A1)', "SUM('Q1:Q2'!A1)", '300'],
    ['=SUM(Jan26:Feb26!A1)', "SUM('Jan26:Feb26'!A1)", '3'],
    ["=SUM('Q1:Q2'!A1)", "SUM('Q1:Q2'!A1)", '300'],
    ['=Q1!A1', 'Q1!A1', '100'],
    ['=TRUE!A1', "'TRUE'!A1", '5'],
    ['=RC!A1+1', "'RC'!A1+1", '7'],
    ['=2026!A1', "'2026'!A1", '7'],
  ]) test(input, () => all(input, f, show))
  test('those of a file are mended where its cell is written again', async () => {
    const o = await open({ more, cells: { F2: { f: 'SUM(Q1:Q2!A1)', v: 300 } } })
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    expect((await saved(o, 'F3')).f).toBe("SUM('Q1:Q2'!A1)")
  })
  test('those of another workbook have its number in the quotes', async () => {
    const o = await open({ links: 1, cells: { F2: { f: 'SUM([1]Q1:Q3!A1)+B2', v: 10 } } })
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    expect((await saved(o, 'F3')).f).toBe("SUM('[1]Q1:Q3'!A1)+B3")
  })
  test('looking for them takes as long as the formula is', async () => {
    const digits = '1'.repeat(200_000)
    const t = Date.now()
    const o = await open({ cells: { F2: { f: `"R${digits}"&Data!A2`, v: 'x' } } })
    expect(await bar(o, 'F2')).toBe(`="R${digits}"&Data!A2`)
    // (some milliseconds; over a minute when each digit is asked where the row ends)
    expect(Date.now() - t).toBeLessThan(10_000)
  })
})

describe('what Excel does not read is refused with a message (#1532, #1527)', () => {
  const R1C1 = 'C and R mean a column and a row'
  for (const [input, message] of [
    ['=R2C1+1', `R2C1: ${R1C1}`],
    ['=R1C1', `R1C1: ${R1C1}`],
    ['=RC', `RC: ${R1C1}`],
    ['=SUM(R1C1:R3C1)', `R1C1: ${R1C1}`],
    ['=RC[-1]*2', `RC[-1]: ${R1C1}`],
    ['=[1]Sheet1!A1', '[1]: This file has no link'],
    ["='[Book.xlsx]Sheet1'!A1", '[Book.xlsx]: This file has no link'],
    ["='C:\\Data\\[Book.xlsx]Sheet1'!A1", '[Book.xlsx]: This file has no link'],
    ['=[1]!Rate', '[1]: This file has no link'],
    ['=IF(B2=#CALC!,"none",B2)', '#CALC!: This error'],
    ['=IF(B2=#SPILL!,1,2)', '#SPILL!: This error'],
    ['=SUM({1,#CALC!})', '#CALC!: This error'],
    ['=1E-310', 'The number is closer to 0'],
    ['=SUM({1,-1E-310})', 'The number is closer to 0'],
    ['=1E-400', 'The number is closer to 0'],
    ['=SUM({1E308,1})', 'The number is larger'],
    ['=SUM(B2:B4)#', 'The # has to follow'],
    ['=ECMA.CEILING(5)', 'ECMA.CEILING: Too few'],
  ]) {
    test(input, async () => {
      const o = await open()
      expect(await refused(o, input)).toStartWith(message)
      expect(await bar(o, 'F2')).toBeUndefined()
      // (set by a paste or the controller: the text, nothing of it lost)
      await o.set(0, 'F2', input)
      expect([await bar(o, 'F2'), await shown(o, 'F2')]).toEqual([undefined, input])
      expect((await saved(o)).f).toBeUndefined()
    })
  }
  test('=SUM(Data!1:A) is no formula: the text typed', async () => {
    const o = await open()
    await o.set(0, 'F2', '=SUM(Data!1:A)')
    expect([await bar(o, 'F2'), await shown(o, 'F2')]).toEqual([undefined, '=SUM(Data!1:A)'])
  })
  test('one of a file is written as its text, and stays a formula here', async () => {
    const o = await open({ cells: { F2: { f: 'R2C1+1', v: 4 }, F3: { f: 'IF(B2=#CALC!,1,2)', v: 2 }, F4: { f: '_xlfn.ANCHORARRAY(SUM(B2:B4))', v: 1 } } })
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    expect(await bar(o, 'F3')).toBe('=R2C1+1')
    const xml = await (await o.save()).text(SHEET)
    expect([inFile(xml, 'F3'), inFile(xml, 'F4'), inFile(xml, 'F5')]).toEqual([undefined, undefined, '_xludf.ANCHORARRAY(SUM(B3:B5))'])
    expect(plain(xml)).toContain('=R2C1+1</t>')
    expect(plain(xml)).toContain('=IF(B3=#CALC!,1,2)</t>')
  })
  test('a workbook a file names, not by a number: its formula stays', async () => {
    const o = await open({ cells: { F2: { f: "'[Book.xlsx]Sheet1'!A1+B2", v: 4 }, F3: { f: "'C:\\Data\\[Book.xlsx]Sheet1'!A1", v: 2 } } })
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    const xml = await (await o.save()).text(SHEET)
    expect([inFile(xml, 'F3'), inFile(xml, 'F4')]).toEqual(["'[Book.xlsx]Sheet1'!A1+B3", "'C:\\Data\\[Book.xlsx]Sheet1'!A1"])
  })
  test('taken as before: what only looks like it', async () => {
    const spec: Spec = { links: 1 }
    await typed(spec, '=[1]Sheet1!A1', '[1]Sheet1!A1', '7')
    await typed({}, '=SUM(B2:B4,0E-300)', 'SUM(B2:B4,0E-300)', '60')
    await typed({}, '=1E-300*0', '1E-300*0', '0')
    await typed({}, '=IFERROR(#N/A,1)', 'IFERROR(#N/A,1)', '1')
    await typed({ names: '<definedName name="Rcx">Data!$B$3</definedName>' }, '=Rcx+1', 'Rcx+1', '21')
    await typed({}, '=SUM(B2:INDEX(B2:B4,2))', 'SUM(B2:INDEX(B2:B4,2))', '30')
  })
})

describe('an intersection with a reference that is no more (#1592)', () => {
  test('the row deleted: #REF!, which IFERROR sees', async () => {
    const o = await open({ cells: { F2: { f: 'SUM(C:C 6:6)', v: 50 }, G2: { f: 'IFERROR(SUM(C:C 6:6),"row is gone")', v: 50 }, H2: { f: 'F2+1', v: 51 }, C6: 50 } })
    await op(o, { op: 'deleteRows', at: 5, n: 1 })
    expect([await bar(o, 'F2'), await shown(o, 'F2'), await shown(o, 'G2'), await shown(o, 'H2')]).toEqual(['=SUM(C:C #REF!)', '#REF!', 'row is gone', '#REF!'])
    expect((await saved(o)).f).toBe('SUM(C:C #REF!)')
    await o.engine.call('xlsx.undo', [])
    expect([await bar(o, 'F2'), await shown(o, 'F2')]).toEqual(['=SUM(C:C 6:6)', '50'])
  })
  test('typed, on either side', async () => {
    await typed({}, '=SUM(B1:B3 #REF!)', 'SUM(B1:B3 #REF!)', '#REF!')
    await typed({}, '=IFERROR(SUM(#REF! B1:B3),7)', 'IFERROR(SUM(#REF! B1:B3),7)', '7')
  })
})

/** a room of two copies of `src`, and more that `join` */
async function room(src: Blob) {
  const hub = new CollabHub()
  const join = async (from: Blob, base?: number) => {
    const client = await DocumentClient.open(from, { worker: false })
    await client.call('xlsx.load', 0)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name: 'u' }, ...(base === undefined ? {} : { base }) })
    for (let i = 0; i < 400 && collab.status !== 'live'; i++) await new Promise((r) => setTimeout(r, 1))
    expect(collab.status).toBe('live')
    return { client, collab }
  }
  const copies = [await join(src), await join(src)]
  const settle = async () => {
    for (let i = 0; i < 100; i++) await new Promise((r) => setTimeout(r, 1))
    await Promise.all(copies.map((c) => c.collab.session.idle()))
  }
  const same = async () => {
    await settle()
    const all = await Promise.all(copies.map((c) => c.client.call('collab.digest')))
    expect(new Set(all).size).toBe(1)
  }
  /** one more copy, from the file a server saves of the room now */
  const joinSaved = async () => {
    const server = await DocumentClient.open(src, { worker: false })
    const snap = await compact(server, { batches: hub.rooms.get('r')!.log })
    const file = await server.call('save')
    server.destroy()
    expect(hub.snapshot('r', snap)).toBe(true)
    copies.push(await join(file, snap.seq))
  }
  return { copies, join: async () => void copies.push(await join(src)), joinSaved, same }
}

test('copies of a room hold the same, also those that join from its operations and from a file saved meanwhile', async () => {
  // (as a file says them, in the original; the copies type the others)
  const { copies, join, joinSaved, same } = await room(await workbook({ cells: { F1: { f: 'ROWS(Stock[])', v: 3 }, G1: { f: 'SUM(_xlfn.BYROW(B2:C4,_xleta.SUM))', v: 74.5 }, H1: { f: 'SUM(Stock[[#All],Qty])', v: 60 } } }))
  const typed = ['=ROWS(Stock[])', '=ROWS(Stock)', '=SUM(BYROW(B2:C4,_xleta.SUM))', '=SUM(BYROW(B2:C4,sum))', '=SUM(Stock[[#All],Qty])', '=ROWS(Stock2)', '=LET(Stock,5,Stock+ROWS(Stock[]))', '=IFERROR(SUM(B:B #REF!),1)']
  for (const [i, input] of typed.entries()) await copies[i % 2].client.call('xlsx.set', 0, [{ r: i + 5, c: 5, input }], { validate: true })
  await same()
  // one copy makes the table a formula names already
  await copies[0].client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })
  await same()
  await join()
  await same()
  await joinSaved()
  await same()
  await copies[3].client.call('xlsx.set', 0, [{ r: 20, c: 5, input: '=INDEX(Stock,2,3)' }], { validate: true })
  await same()
  for (const { client, collab } of copies) {
    const cell = async (r: number) => ((await client.call('xlsx.cell', 0, r, 5)) as { formula?: string }).formula
    expect(await cell(10)).toBe('=ROWS(Stock2)')
    expect(await cell(20)).toBe('=INDEX(Stock,2,3)')
    collab.close()
    client.destroy()
  }
})

test('a name that made a formula keep its mark goes with its sheet: a copy that joins then holds the same', async () => {
  const { copies, joinSaved, same } = await room(
    await workbook({ names: '<definedName name="Max" localSheetId="1">Other!$A$1</definedName>', more: [['Other', [[5]]]], cells: { F1: { f: 'SUM(_xlfn.BYROW(B2:C4,_xleta.MAX))', v: 60 } } }),
  )
  await copies[0].client.call('xlsx.bookOp', { op: 'delete', index: 1 })
  await same()
  await joinSaved()
  await same()
  await copies[2].client.call('xlsx.set', 0, [{ r: 20, c: 5, input: '5' }])
  await same()
  for (const { client, collab } of copies) {
    expect(collab.status).toBe('live')
    collab.close()
    client.destroy()
  }
})
