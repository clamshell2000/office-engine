/** The text of a formula as a file holds it and as a person types it. (#1592) */
import { describe, expect, test } from 'bun:test'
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
}

/** a workbook with the table Stock in A1:C4 of its first sheet */
function workbook({ cells = {}, names, more = [], links = 0, calcPr, column = '', totals }: Spec = {}) {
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
      [TABLE]: `<table xmlns="${NS}" id="1" name="Stock" displayName="Stock" ref="A1:C${totals ? 5 : 4}"${totals ? ' totalsRowCount="1"' : ''}><autoFilter ref="A1:C4"/><tableColumns count="3"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/><tableColumn id="3" name="Price">${column}</tableColumn></tableColumns></table>`,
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
