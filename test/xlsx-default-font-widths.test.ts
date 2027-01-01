import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font/book'
import { Engine } from '../src/core/worker/engine'
import { columnPad, columnPx, columnWidth, defaultColumnPx, digitPx } from '../src/core/xlsx/digits'
import { workbookPages } from '../src/core/xlsx/draw'
import type { SheetProgress, WorkbookMeta } from '../src/core/xlsx/types'
import { fitCell } from '../src/react/xlsx/fit'
import { testFont } from './font-builder'
import { book, openBook, rows, type Opened } from './xlsx-builder'

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
/** a style sheet whose fonts are these; the Normal style has the one of `normal` */
const styles = (fonts: string, normal = 0) =>
  `<styleSheet ${NS}><fonts>${fonts}</fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>` +
  `<cellStyleXfs count="2"><xf numFmtId="0" fontId="0"/><xf numFmtId="0" fontId="${normal}"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" xfId="1"/></cellXfs>` +
  '<cellStyles count="1"><cellStyle name="Standard" xfId="1" builtinId="0"/></cellStyles></styleSheet>'
const font = (name: string, sz: number) => `<font><sz val="${sz}"/><name val="${name}"/></font>`
const TIMES = styles(font('Times New Roman', 14))

const COLS = '<cols><col min="1" max="1" width="20.7109375" customWidth="1"/><col min="3" max="3" width="10" customWidth="1" hidden="1"/></cols>'
const open = async (style: string | undefined, head = COLS, cells = rows([['a', 1234567]])) => openBook(await book({ sheets: [{ name: 'S', head, rows: cells }], styles: style }))
/** px of a column, and of one without a width, as the view is told */
const widths = (o: Opened, sheet = 0) => {
  const p = o.events.filter((e) => e.event === 'xlsx:progress' && e.data.sheet === sheet && e.data.colInfo).at(-1)!.data as SheetProgress
  return { usual: p.defaultColW, of: (c: number) => p.colInfo!.find((i) => i.min <= c && c <= i.max) }
}

describe('px of a digit of the default font', () => {
  test('what Excel has: the columns of its files, and those of PhpSpreadsheet and XlsxWriter', () => {
    const known: [string, Record<number, number>][] = [
      ['Arial', { 1: 2, 2: 2, 3: 3, 4: 3, 5: 4, 6: 5, 7: 5, 8: 6, 9: 7, 10: 7, 11: 8, 12: 9, 14: 11, 16: 12, 18: 13, 20: 15 }],
      ['Calibri', { 1: 2, 2: 2, 3: 3, 4: 3, 5: 4, 6: 5, 7: 5, 8: 6, 9: 6, 10: 7, 11: 7, 14: 10, 20: 14 }],
      ['Verdana', { 7: 5, 8: 7, 9: 8, 10: 8 }],
      ['Times New Roman', { 12: 8, 14: 9 }],
      ['Courier New', { 10: 8 }],
      ['Aptos Narrow', { 11: 7 }],
      ['MS Gothic', { 11: 8 }],
      ['ＭＳ Ｐゴシック', { 11: 8 }],
    ]
    for (const [name, at] of known) for (const [pt, px] of Object.entries(at)) expect([name, pt, digitPx(name, Number(pt))]).toEqual([name, pt, px])
    // one font under its two names, and one listed by the name of its alphabet
    for (const [a, b] of [['Microsoft YaHei', '微软雅黑'], ['Meiryo', 'メイリオ'], ['Gulim', '굴림'], ['Yu Gothic Light', '游ゴシック Light'], ['Arial Cyr', 'Arial'], ['Times New Roman CE', 'Times New Roman'], ['Courier New (Hebrew)', 'Courier New']])
      for (const pt of [9, 10, 11, 12, 14]) expect([a, pt, digitPx(a, pt)]).toEqual([a, pt, digitPx(b, pt)])
    // no font is larger than Excel's largest, whatever a file says
    expect(digitPx('Arial', 1e9)).toBe(digitPx('Arial', 409))
    // no name, no size, a font nobody knows: Calibri's
    expect([digitPx(undefined, undefined), digitPx('Nonesuch', 11), digitPx('', 0), digitPx('arial ', 10.5)]).toEqual([7, 7, 7, 8])
  })

  test('a column without a width: eight characters, rounded up to a multiple of 8 px', () => {
    const measured = { 6: 56, 7: 64, 8: 72, 9: 80, 10: 88, 11: 96, 12: 104, 13: 120, 14: 128, 15: 136 }
    for (const [digit, px] of Object.entries(measured)) expect([digit, defaultColumnPx(Number(digit))]).toEqual([digit, px])
    expect([6, 8, 9, 12, 13].map(columnPad)).toEqual([5, 5, 7, 7, 9])
    for (const digit of [5, 7, 9, 14]) for (let px = 0; px < 2000; px++) if (columnPx(columnWidth(px, digit), digit) !== px) throw new Error(`${px} px at ${digit}`)
  })
})

describe('the columns of a workbook whose default font is not Calibri 11 (#1540)', () => {
  test('are as wide as in Excel: with a width, hidden, and without one', async () => {
    const o = await open(TIMES)
    const w = widths(o)
    expect([w.of(0)!.w, w.of(2)!.w, w.of(2)!.prevW, w.usual]).toEqual([186, 0, 90, 80])
    expect((o.info.xlsx as WorkbookMeta).digit).toBe(9)
    // (the sheet's own usual width, and the characters it says a column has room for)
    expect(widths(await open(TIMES, '<sheetFormatPr defaultColWidth="12.5" defaultRowHeight="18.75"/>')).usual).toBe(113)
    expect(widths(await open(TIMES, '<sheetFormatPr baseColWidth="10" defaultRowHeight="18.75"/>')).usual).toBe(104)
  })

  test('Calibri 11, no styles and a font that says nothing: as before', async () => {
    for (const s of [undefined, styles(font('Calibri', 11)), styles('<font/>'), styles('')]) {
      const w = widths(await open(s))
      expect([w.of(0)!.w, w.usual]).toEqual([145, 64])
    }
  })

  test('the font is that of the Normal style, whatever it is called and wherever it stands', async () => {
    expect(widths(await open(styles(font('Calibri', 11) + font('Times New Roman', 14), 1))).of(0)!.w).toBe(186)
  })

  test('what is saved is the same width again, and one set by hand counts the same digits', async () => {
    const o = await open(TIMES)
    await o.engine.call('xlsx.sheetOp', [0, { op: 'colWidth', c0: 1, c1: 1, px: 99 }])
    const saved = await o.save()
    const cols = [...(await saved.text('xl/worksheets/sheet1.xml')).matchAll(/<col min="(\d+)"[^>]* width="([\d.]+)"/g)].map((m) => [m[1], m[2]])
    expect(cols).toEqual([['1', '20.6667'], ['2', '11'], ['3', '10']])
    const w = widths(await openBook(saved.blob))
    expect([w.of(0)!.w, w.of(1)!.w, w.of(2)!.prevW]).toEqual([186, 99, 90])
  })

  test('CELL("width"), a new sheet and an imported text file count them too', async () => {
    const o = await open(TIMES)
    await o.set(0, 'E1', '=CELL("width",A1)')
    expect(await o.shown(0, 0, 4)).toBe('21')
    await o.engine.call('xlsx.import', [0, new File(['a long enough text,b\n'], 'long.csv')])
    await o.load(1)
    expect([widths(o, 1).of(0)!.w, widths(o, 1).usual]).toEqual([20 * 9, 80])
    const { cols } = (await o.engine.call('collab.xlsx.fields', [new File(['a long enough text,b\n'], 'long.csv')])) as { cols: { w: number }[] }
    expect(cols.map((c) => c.w)).toEqual([20 * 9])
  })

  test('a number that fits its column in Excel is shown whole, on the screen and in the PDF', async () => {
    // ten digits in a column of ten: 97 px; at 93 (Calibri 11 has 75) too
    const [w, text] = [97, '1234567890']
    const cell = { w, h: 25, format: 'General', px: 18.67, font: '14pt x', baseFont: '14pt x' }
    expect(fitCell(text, { ...cell, digit: 9 }).text).toBe(text)
    expect(fitCell(text, { ...cell, w: 88, digit: 9 }).text).not.toBe(text)
    const wide = testFont({ family: 'Times New Roman', advance: 500, space: 250 })
    const o = await open(TIMES, '<cols><col min="1" max="1" width="10.7778" customWidth="1"/></cols>', rows([[1234567890]]))
    const { pages } = await workbookPages((o.engine as any).xlsx, [0], { fonts: new FontBook([{ family: 'Times New Roman', src: wide }]), part: async () => null, date: new Date(0), file: 'n.xlsx' })
    expect(JSON.stringify(pages[0].items)).toContain(text)
  })
})

test('a converted spreadsheet has the columns of its own file, in the digits of its own font', async () => {
  const { writeZip } = await import('../src/core/zipwrite')
  const ns = ['office', 'table', 'style', 'text'].map((n) => `xmlns:${n}="urn:oasis:names:tc:opendocument:xmlns:${n}:1.0"`).join(' ') + ' xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0"'
  const type = 'application/vnd.oasis.opendocument.spreadsheet'
  const ods = await writeZip(new Map<string, string>([
    ['mimetype', type],
    ['META-INF/manifest.xml', `<manifest:manifest xmlns:manifest="urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"><manifest:file-entry manifest:full-path="/" manifest:media-type="${type}"/></manifest:manifest>`],
    ['styles.xml', `<office:document-styles ${ns}><office:styles><style:style style:name="Default" style:family="table-cell"><style:text-properties style:font-name="Times New Roman" fo:font-family="Times New Roman" fo:font-size="14pt"/></style:style></office:styles></office:document-styles>`],
    ['content.xml', `<office:document-content ${ns}><office:automatic-styles><style:style style:name="co1" style:family="table-column"><style:table-column-properties style:column-width="1in"/></style:style><style:style style:name="co2" style:family="table-column"><style:table-column-properties style:column-width="2in"/></style:style></office:automatic-styles><office:body><office:spreadsheet><table:table table:name="S"><table:table-column table:style-name="co1"/><table:table-column table:style-name="co2"/><table:table-row><table:table-cell office:value-type="string"><text:p>a</text:p></table:table-cell><table:table-cell office:value-type="string"><text:p>b</text:p></table:table-cell></table:table-row></table:table></office:spreadsheet></office:body></office:document-content>`],
  ]), type)
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  const info: any = await engine.open(ods, { name: 'a.ods' })
  await engine.call('xlsx.load', [0])
  while (!events.some((e) => e.event === 'xlsx:progress' && e.data.done)) await new Promise((r) => setTimeout(r, 5))
  const p = events.filter((e) => e.event === 'xlsx:progress' && e.data.colInfo).at(-1)!.data as SheetProgress
  const px = (c: number) => p.colInfo!.find((i) => i.min <= c && c <= i.max)?.w ?? p.defaultColW
  expect([info.xlsx.digit, px(0), px(1)]).toEqual([9, 96, 192])
})
