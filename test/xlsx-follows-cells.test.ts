/** what follows cells when they move, as in Excel: range ends, names, tables, calculated columns, sorts, validations */
import { describe, expect, test } from 'bun:test'
import type { Range, SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { moveRefsInFormula, type MoveOp } from '../src/core/xlsx/formula'
import { at, book, openBook, rows, type BookSpec, type Opened } from './xlsx-builder'
import { sales } from './xlsx-sales'

const range = (ref: string): Range => {
  const [a, b = a] = ref.split(':').map(at)
  return { r0: a.r, c0: a.c, r1: b.r, c1: b.c }
}
/** what the view sends for a cut of `src` of sheet `from` pasted with its top left at `to` of `sheet` */
async function cutPaste(o: Opened, src: string, to: string, from = 0, sheet = from) {
  const clip = (await o.engine.call('xlsx.copy', [from, range(src), true])) as XlsxClip
  const [d, g] = [range(to), clip.range]
  const op: SheetOp = { op: 'paste', range: { ...d, r1: d.r0 + g.r1 - g.r0, c1: d.c0 + g.c1 - g.c0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true }
  return (await o.engine.call('xlsx.sheetOp', [sheet, op])) as any
}
const shown = (o: Opened, sheet: number, ...refs: string[]) => Promise.all(refs.map((x) => o.shown(sheet, at(x).r, at(x).c)))
const formulas = (o: Opened, sheet: number, ...refs: string[]) => Promise.all(refs.map((x) => o.formula(sheet, at(x).r, at(x).c)))
const open = async (spec: BookSpec) => openBook(await book(spec))
const undo = (o: Opened) => o.engine.call('xlsx.undo', [])
const redo = (o: Opened) => o.engine.call('xlsx.redo', [])

describe('a block that holds one end of a range takes it along (#1224)', () => {
  test('a selection that ends in empty cells is cut whole: a whole column, and rows past the last one used', async () => {
    const o = await open({ sheets: [{ name: 'S', rows: rows([[1, null, null, { f: 'SUM(A:A)' }], [2, null, null, { f: 'SUM(A1:A9)' }], [3]]) }] })
    const cut = async (src: string, to: string) => {
      const clip = (await o.engine.call('xlsx.copy', [0, range(src), true])) as XlsxClip
      const [d, g] = [at(to), clip.range]
      const [h, w] = clip.size ?? [clip.cells.length, clip.cells[0].length]
      await o.engine.call('xlsx.sheetOp', [0, { op: 'paste', range: { r0: d.r, c0: d.c, r1: d.r + h - 1, c1: d.c + w - 1 }, cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true }])
    }
    await cut('A1:A1048576', 'B1')
    expect(await formulas(o, 0, 'D1', 'D2')).toEqual(['=SUM(B:B)', '=SUM(B1:B9)'])
    expect(await shown(o, 0, 'D1', 'D2')).toEqual(['6', '6'])
    await undo(o)
    expect(await formulas(o, 0, 'D1', 'D2')).toEqual(['=SUM(A:A)', '=SUM(A1:A9)'])
    // (A3:A9: the cells are A3 alone, the block ends where the selection does)
    await cut('A3:A9', 'A5')
    expect(await formulas(o, 0, 'D2')).toEqual(['=SUM(A1:A11)'])
    expect(await shown(o, 0, 'D2')).toEqual(['6'])
  })

  const moved = (text: string, src: string, to: string, sheets = ['S', 'S']) => {
    const g = range(src)
    const d = at(to)
    const op: MoveOp = { from: sheets[0], to: sheets[1], ...g, dr: d.r - g.r0, dc: d.c - g.c0 }
    return moveRefsInFormula(text, op, 'S', 'S', true)
  }

  test('the last rows and the first ones, further out in the same columns', () => {
    expect(moved('SUM(B2:B7)+SUM($B$2:$B$7)', 'A6:B7', 'A8')).toBe('SUM(B2:B9)+SUM($B$2:$B$9)')
    expect(moved('SUM(B5:B9)', 'B5:B6', 'B2')).toBe('SUM(B2:B9)')
    expect(moved('SUM(A2:C2)', 'C1:C3', 'E1')).toBe('SUM(A2:E2)')
    expect(moved('SUM(C2:E2)', 'C2', 'A2')).toBe('SUM(A2:E2)')
    // whole columns, and whole rows
    expect(moved('SUM(B:D)', 'D1:D1048576', 'F1')).toBe('SUM(B:F)')
    expect(moved('SUM(B:B)', 'B1:B1048576', 'D1')).toBe('SUM(D:D)')
    expect(moved('SUM(2:4)', 'A4:XFD4', 'A6')).toBe('SUM(2:6)')
  })

  test('a part of the end, inwards, to the side, past the start, to another sheet, a 3-D reference: as it was', () => {
    for (const [f, src, to] of [
      ['SUM(A2:C7)', 'A6:B7', 'A8'], // a range of more columns than the block
      ['SUM(B2:B7)', 'B7', 'B5'], // inwards
      ['SUM(B2:B7)', 'B7', 'C8'], // to the side
      ['SUM(B2:B7)', 'B7', 'B1'], // past the start
      ['SUM(B2:B7)', 'B4', 'B9'], // a middle cell
      ['SUM(B:B)', 'B1:B50', 'D1'], // not the whole column
      ['SUM(S:T!B2:B7)', 'B7', 'B9'],
    ]) expect(moved(f, src, to)).toBe(f)
    expect(moved('SUM(B2:B7)', 'B7', 'B9', ['S', 'T'])).toBe('SUM(B2:B7)')
  })

  test('formulas and a name: the totals stay, Undo and Redo, and the saved file', async () => {
    const grid = [['', 'Amount'], ['Rent', 9000], ['Food', 4000], ['Car', 1500], ['Gas', 500], ['Cleaning', 1500], ['Net', 1000]]
    const o = await open({
      names: '<definedName name="Amounts">S!$B$2:$B$7</definedName>',
      sheets: [{ name: 'S', rows: rows(grid) + rows([[{ f: 'SUM(B2:B7)' }, { f: 'COUNT(B2:B7)' }, { f: 'VLOOKUP("Cleaning",A2:B7,2,FALSE)' }, { f: 'SUM(Amounts)' }]], 20) }],
    })
    const cells = ['A21', 'B21', 'C21', 'D21']
    expect(await shown(o, 0, ...cells)).toEqual(['17500', '6', '1500', '17500'])
    await cutPaste(o, 'A6:B7', 'A8')
    expect(await shown(o, 0, ...cells)).toEqual(['17500', '6', '1500', '17500'])
    expect(await formulas(o, 0, 'A21')).toEqual(['=SUM(B2:B9)'])
    await undo(o)
    expect(await formulas(o, 0, 'A21')).toEqual(['=SUM(B2:B7)'])
    await redo(o)
    expect(await formulas(o, 0, 'A21')).toEqual(['=SUM(B2:B9)'])
    const zip = await o.save()
    expect(await zip.text('xl/workbook.xml')).toContain('S!$B$2:$B$9')
    const re = await openBook(zip.blob)
    expect(await shown(re, 0, ...cells)).toEqual(['17500', '6', '1500', '17500'])
  })
})

describe('a duplicated sheet reads its own cells by the names too (#1225)', () => {
  const spec: BookSpec = {
    names:
      '<definedName name="Costs">January!$B$2:$B$4</definedName><definedName name="TaxRate">January!$E$1</definedName><definedName name="Both">January!$E$1+Other!$A$1</definedName>' +
      '<definedName name="Elsewhere">Other!$A$1</definedName><definedName name="Twice">_xlfn.LAMBDA(_xlpm.x,_xlpm.x*January!$E$1)</definedName><definedName name="Three">January:Other!$A$1</definedName>' +
      '<definedName name="Mine" localSheetId="0">January!$E$1</definedName><definedName name="Mine">January!$B$2</definedName>',
    sheets: [
      { name: 'January', rows: rows([['a', 'amount', null, null, 0.1], ['x', 100], ['y', 400], ['z', 500], ['total', { f: 'SUM(Costs)' }], ['tax', { f: 'B5*TaxRate' }], ['', { f: 'Both+Elsewhere+Twice(2)+Mine' }]]) },
      { name: 'Other', rows: rows([[7]]) },
    ],
  }

  test('each name that points at the sheet is local to the copy; the others and the original stay', async () => {
    const o = await open(spec)
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
    await o.load(1)
    await o.set(1, 'B2', '5000')
    await o.set(1, 'E1', '0.2')
    expect(await shown(o, 1, 'B5', 'B6')).toEqual(['5900', '1180'])
    expect(await shown(o, 0, 'B5', 'B6')).toEqual(['1000', '100'])
    // Both: 0.2 + 7, Twice(2): 0.4, Mine: the sheet's own local one (the rate)
    expect((await shown(o, 1, 'B7'))[0]).toBe('14.8')
    const zip = await o.save()
    const names = (await zip.text('xl/workbook.xml')).match(/<definedName [^>]*>[^<]*<\/definedName>/g)!
    const copy = names.filter((n) => n.includes('localSheetId="1"')).map((n) => /name="([^"]*)"/.exec(n)![1]).sort()
    expect(copy).toEqual(['Both', 'Costs', 'Mine', 'TaxRate', 'Twice'])
    const re = await openBook(zip.blob, 1)
    expect(await shown(re, 1, 'B5', 'B6', 'B7')).toEqual(['5900', '1180', '14.8'])
  })
})

/** the table's range and the sheet that holds it, in the saved file */
async function tableIn(o: Opened) {
  const zip = await o.save()
  const part = await zip.text('xl/tables/table1.xml')
  const holds = []
  for (const n of [1, 2]) {
    const rp = `xl/worksheets/_rels/sheet${n}.xml.rels`
    const rels = zip.has(rp) ? await zip.text(rp) : ''
    const id = /Id="([^"]*)"[^>]*Target="[^"]*table1\.xml"/.exec(rels)?.[1] ?? /Target="[^"]*table1\.xml"[^>]*Id="([^"]*)"/.exec(rels)?.[1]
    const sheet = await zip.text(`xl/worksheets/sheet${n}.xml`)
    const parts = (sheet.match(/<tablePart [^>]*>/g) ?? []).map((x) => /r:id="([^"]*)"/.exec(x)![1])
    expect(parts).toEqual(id ? [id] : [])
    if (id) holds.push(n)
  }
  return { ref: / ref="([^"]*)"/.exec(part)![1], filter: /<autoFilter ref="([^"]*)"/.exec(part)?.[1], holds, zip }
}

describe('a whole table that is cut goes with its cells (#1233)', () => {
  const state = async (o: Opened, sheet: number, ...refs: string[]) => [await shown(o, sheet, ...refs), await shown(o, 1, 'A1', 'B1', 'C1'), await formulas(o, 1, 'A1', 'B1', 'C1')]
  const before = [['=SUM(Sales[Amount])', '=SUM(Data!D2:D6)', '=Data!A2']]

  test('on its sheet: range, filter, names of columns and totals; Undo and Redo', async () => {
    const o = await open(sales())
    const res = await cutPaste(o, 'A1:D6', 'H1')
    expect(await state(o, 0, 'H1', 'K1', 'K2', 'F8', 'A1')).toEqual([['Item', 'Amount', '20', '1000', ''], ['1000', '1000', 'pen'], ['=SUM(Sales[Amount])', '=SUM(Data!K2:K6)', '=Data!H2']])
    expect(res.layout).toBeDefined()
    expect(await tableIn(o)).toMatchObject({ ref: 'H1:K6', filter: 'H1:K6', holds: [1] })
    await undo(o)
    expect(await state(o, 0, 'A1', 'D1', 'D2', 'F8', 'H1')).toEqual([['Item', 'Amount', '20', '1000', ''], ['1000', '1000', 'pen'], ...before])
    expect(await tableIn(o)).toMatchObject({ ref: 'A1:D6', holds: [1] })
    await redo(o)
    expect(await tableIn(o)).toMatchObject({ ref: 'H1:K6', holds: [1] })
    const re = await openBook((await o.save()).blob)
    await re.load(1)
    expect([await shown(re, 0, 'H1', 'K6', 'F8'), await shown(re, 1, 'A1', 'B1')]).toEqual([['Item', '600', '1000'], ['1000', '1000']])
  })

  test('a move by one row or column over itself keeps its header', async () => {
    for (const [to, ref] of [['A2', 'A2:D7'], ['B1', 'B1:E6']]) {
      const o = await open(sales())
      await cutPaste(o, 'A1:D6', to)
      expect([await shown(o, 1, 'A1', 'B1'), (await tableIn(o)).ref]).toEqual([['1000', '1000'], ref])
      await undo(o)
      expect([await shown(o, 0, 'A1', 'D1', 'D6'), (await tableIn(o)).ref]).toEqual([['Item', 'Amount', '600'], 'A1:D6'])
    }
  })

  test('to another sheet, and back by Undo', async () => {
    const o = await open(sales({ totals: true }))
    await o.load(1)
    const moved = await cutPaste(o, 'A1:D7', 'B3', 0, 1)
    // (the view is told that the sheet the table left has no filter buttons of it, and no end Tab adds a row at)
    expect(moved.tablesAlso).toEqual([{ sheet: 0, tableFilters: [], tableEnds: [] }])
    expect([await shown(o, 1, 'B3', 'E3', 'E4', 'E9', 'A1', 'C1'), await shown(o, 0, 'A1')]).toEqual([['Item', 'Amount', '20', '1000', '1000', 'pen'], ['']])
    expect(await formulas(o, 1, 'A1', 'E9')).toEqual(['=SUM(Sales[Amount])', '=SUBTOTAL(109,Sales[Amount])'])
    await o.set(1, 'C4', '12')
    expect(await shown(o, 1, 'A1', 'E9')).toEqual(['1100', '1100'])
    await undo(o)
    expect(await tableIn(o)).toMatchObject({ ref: 'B3:E9', filter: 'B3:E8', holds: [2] })
    const re = await openBook((await o.save()).blob, 1)
    expect(await shown(re, 1, 'A1', 'E9')).toEqual(['1000', '1000'])
    await undo(o)
    expect([await shown(o, 0, 'A1', 'D7'), await shown(o, 1, 'A1', 'B3')]).toEqual([['Item', '1000'], ['1000', '']])
    expect(await tableIn(o)).toMatchObject({ ref: 'A1:D7', holds: [1] })
    await redo(o)
    expect(await tableIn(o)).toMatchObject({ ref: 'B3:E9', holds: [2] })
  })

  test('a table whose last rows are empty, or that has its header alone, is cut whole with the selection', async () => {
    for (const data of [2, 0]) {
      const grid = [['Item', 'Qty', 'Note'], ...[['pen', 2, 'x'], ['ink', 3, 'y']].slice(0, data)]
      const o = await open({
        sheets: [
          { name: 'S', rows: rows(grid), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' },
          { name: 'T', rows: rows([[{ f: 'SUM(List[Qty])' }]]) },
        ],
        types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
        parts: {
          'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/table" Target="../tables/table1.xml"/></Relationships>',
          'xl/tables/table1.xml': '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="List" displayName="List" ref="A1:C4"><tableColumns count="3"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/><tableColumn id="3" name="Note"/></tableColumns></table>',
        },
      })
      await o.load(1)
      const clip = (await o.engine.call('xlsx.copy', [0, range('A1:C4'), true])) as XlsxClip
      const at_ = { r0: 9, c0: 7, r1: 12, c1: 9 }
      await o.engine.call('xlsx.sheetOp', [0, { op: 'paste', range: at_, cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true }])
      const table = async () => / ref="([^"]*)"/.exec(await (await o.save()).text('xl/tables/table1.xml'))![1]
      expect([await table(), await shown(o, 0, 'H10', 'J10', 'A1'), await formulas(o, 1, 'A1'), await shown(o, 1, 'A1')]).toEqual(['H10:J13', ['Item', 'Note', ''], ['=SUM(List[Qty])'], [data ? '5' : '0']])
      await undo(o)
      expect([await table(), await shown(o, 0, 'A1', 'C1', 'H10')]).toEqual(['A1:C4', ['Item', 'Note', '']])
    }
  })

  test('not onto merged cells, and nothing changes; a part of a table stays', async () => {
    const o = await open(sales({ more: '<mergeCells count="1"><mergeCell ref="J8:K8"/></mergeCells>' }))
    await expect(cutPaste(o, 'A1:D6', 'H5')).rejects.toThrow('cannot be moved onto')
    expect([await shown(o, 0, 'A1', 'D6', 'H5'), (await tableIn(o)).ref]).toEqual([['Item', '600', ''], 'A1:D6'])
    await cutPaste(o, 'A5:D6', 'H20')
    expect((await tableIn(o)).ref).toBe('A1:D6')
  })
})

describe('a row inserted into a table gets the formulas of its calculated columns (#1234)', () => {
  const insert = (o: Opened, at: number, n = 1) => o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at, n }])
  const column = (o: Opened, ...refs: string[]) => formulas(o, 0, ...refs)
  const own = '=Sales[@Qty]*Sales[@Price]'

  test('in the middle, several, at the first data row and above the totals; Undo and Redo', async () => {
    for (const [at, n, totals, cells] of [[3, 1, false, ['D4', 'D5']], [1, 2, false, ['D2', 'D3']], [6, 1, true, ['D7', 'D6']]] as const) {
      const o = await open(sales({ totals }))
      await insert(o, at, n)
      expect(await column(o, ...cells)).toEqual([own, own])
      await o.set(0, `B${at + 1}`, '2')
      await o.set(0, `C${at + 1}`, '500')
      expect(await shown(o, 0, `D${at + 1}`)).toEqual(['1000'])
      expect(await shown(o, 1, 'A1')).toEqual(['2000'])
      for (let i = 0; i < 3; i++) await undo(o)
      expect(await shown(o, 1, 'A1')).toEqual(['1000'])
      await redo(o)
      expect(await column(o, `D${at + 1}`)).toEqual([own])
      const zip = await o.save()
      expect(await zip.text('xl/tables/table1.xml')).toContain('<calculatedColumnFormula>Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]</calculatedColumnFormula>')
    }
  })

  test('under the table none is filled; a column formula of cells stays the one of the first row', async () => {
    const spec = sales()
    spec.parts!['xl/tables/table1.xml'] = (spec.parts!['xl/tables/table1.xml'] as string).replace(/<calculatedColumnFormula>[^<]*/, '<calculatedColumnFormula>B2*C2*$G$9')
    const o = await open(spec)
    await insert(o, 6)
    expect(await column(o, 'D7')).toEqual([undefined])
    await insert(o, 1)
    expect(await column(o, 'D2')).toEqual(['=B2*C2*$G$11'])
    expect(await (await o.save()).text('xl/tables/table1.xml')).toContain('<calculatedColumnFormula>B2*C2*$G$11</calculatedColumnFormula>')
    await insert(o, 3)
    expect(await column(o, 'D4')).toEqual(['=B4*C4*$G$12'])
  })
})

describe('a sort leaves what a formula reads of another sheet (#1235)', () => {
  test('other sheets and 3-D stay; its own row, its own sheet named and names as before; Undo', async () => {
    const o = await open({
      names: '<definedName name="Rate">April!$B$2</definedName>',
      sheets: [
        { name: 'May', rows: rows([['Shop', 'April', 'Own', 'Named', 'Other'], ...['River', 'Bridge', 'Market'].map((shop, i) => [shop, { f: `April!B${i + 2}` }, { f: `LEN(A${i + 2})` }, { f: `LEN(May!A${i + 2})+Rate*0` }, { f: `SUM(April:June!B${i + 2})+April!$B$2*0` }])]) },
        { name: 'April', rows: rows([['Shop', 'Sales'], ['', 700], ['', 650], ['', 500]]) },
        { name: 'June', rows: rows([['']]) },
      ],
    })
    await o.load(1)
    const sort = () => o.engine.call('xlsx.sheetOp', [0, { op: 'sort', range: range('A2:E4'), col: 0 }])
    const col = (c: string) => formulas(o, 0, `${c}2`, `${c}3`, `${c}4`)
    const before = [await col('B'), await col('E'), await shown(o, 0, 'A2', 'B2', 'B3', 'B4')]
    await sort()
    expect(await shown(o, 0, 'A2', 'A3', 'A4')).toEqual(['Bridge', 'Market', 'River'])
    // each row still reads what it read: a reference to another sheet is not moved with the row
    expect(await col('B')).toEqual(['=April!B3', '=April!B4', '=April!B2'])
    expect(await shown(o, 0, 'B2', 'B3', 'B4')).toEqual(['650', '500', '700'])
    expect(await col('C')).toEqual(['=LEN(A2)', '=LEN(A3)', '=LEN(A4)'])
    expect(await col('D')).toEqual(['=LEN(May!A2)+Rate*0', '=LEN(May!A3)+Rate*0', '=LEN(May!A4)+Rate*0'])
    expect((await col('E'))[2]).toBe('=SUM(April:June!B2)+April!$B$2*0')
    await undo(o)
    expect([await col('B'), await col('E'), await shown(o, 0, 'A2', 'B2', 'B3', 'B4')]).toEqual(before)
    await redo(o)
    expect(await shown(o, 0, 'B2', 'B3', 'B4')).toEqual(['650', '500', '700'])
  })
})

describe('Table[@Column] on another sheet is of the row of its formula (#1238)', () => {
  test('typed, read from the file, computed again on an edit; #VALUE! outside the rows', async () => {
    const spec = sales()
    spec.sheets.push({ name: 'Check', rows: rows([['h', 'h'], [{ f: 'Sales[@Amount]' }, { f: 'Sales[@Amount]*1.5' }], [{ f: 'Sales[@Item]' }, { f: 'B2+1' }]]) })
    const o = await open(spec)
    await o.load(2)
    expect(await shown(o, 2, 'A2', 'B2', 'A3', 'B3')).toEqual(['20', '30', 'ink', '31'])
    await o.set(0, 'B2', '4')
    expect(await shown(o, 2, 'A2', 'B2', 'B3')).toEqual(['40', '60', '61'])
    await o.set(2, 'A2', '=Sales[@Amount]')
    await o.set(2, 'A10', '=Sales[@Amount]')
    await o.set(2, 'A6', '=SUM(Sales[@Qty])')
    expect(await shown(o, 2, 'A2', 'A10', 'A6')).toEqual(['40', '#VALUE!', '6'])
    await o.set(0, 'B6', '7')
    expect(await shown(o, 2, 'A6')).toEqual(['7'])
  })
})

test('a table that grows by the row a formula on another sheet is in: it reads that row then (#1238)', async () => {
  const spec = sales()
  spec.sheets.push({ name: 'Check', rows: rows([[{ f: 'Sales[@Qty]' }]], 6) })
  const o = await open(spec)
  await o.load(2)
  expect(await shown(o, 2, 'A7')).toEqual(['#VALUE!'])
  await o.engine.call('xlsx.set', [0, [{ ...at('B7'), input: '9' }], { grow: true }])
  expect(await shown(o, 2, 'A7')).toEqual(['9'])
  await undo(o)
  expect(await shown(o, 2, 'A7')).toEqual(['#VALUE!'])
})

describe('a row inserted right below a range that gives it its format gets its rules too (#1294)', () => {
  const x14 = '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:cfRule type="expression" priority="3" id="{00000000-0000-0000-0000-000000000001}"><xm:f>$C2="Late"</xm:f><x14:dxf/></x14:cfRule><xm:sqref>C2:C6</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>'
  const spec = (): BookSpec => ({
    sheets: [{
      name: 'S',
      rows: rows([['Task', 'Who', 'State'], ...Array.from({ length: 5 }, (_, i) => [`t${i}`, 'x', 'Open'])]),
      tail:
        '<conditionalFormatting sqref="C2:C6 A2:A3"><cfRule type="expression" priority="1"><formula>$C2="Done"</formula></cfRule></conditionalFormatting>' +
        '<conditionalFormatting sqref="C7:C8"><cfRule type="expression" priority="2"><formula>$C7="Done"</formula></cfRule></conditionalFormatting>' +
        '<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="C2:C6"><formula1>"Open,Done,Late"</formula1></dataValidation></dataValidations>' + x14,
    }],
  })
  const sqrefs = async (o: Opened) => {
    const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
    return [...xml.matchAll(/sqref="([^"]*)"|<xm:sqref>([^<]*)</g)].map((m) => m[1] ?? m[2])
  }

  test('a row and a column; a row inside, and the rules of what is below, as before; Undo and Redo', async () => {
    const o = await open(spec())
    const before = await sqrefs(o)
    expect(before).toEqual(['C2:C6 A2:A3', 'C7:C8', 'C2:C6', 'C2:C6'])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 6, n: 2 }])
    expect(await sqrefs(o)).toEqual(['C2:C8 A2:A3', 'C9:C10', 'C2:C8', 'C2:C8'])
    await undo(o)
    expect(await sqrefs(o)).toEqual(before)
    await redo(o)
    expect(await sqrefs(o)).toEqual(['C2:C8 A2:A3', 'C9:C10', 'C2:C8', 'C2:C8'])
    await undo(o)
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertCols', at: 3, n: 1 }])
    expect(await sqrefs(o)).toEqual(['C2:D6 A2:A3', 'C7:D8', 'C2:D6', 'C2:D6'])
    await undo(o)
    await o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 3, n: 1 }])
    expect((await sqrefs(o))[0]).toBe('C2:C7 A2:A4')
  })
})
