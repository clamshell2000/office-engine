/** the last section of a number format with `@` is for text: it takes no number, and no minus sign from one (#1458) */
import { describe, expect, test } from 'bun:test'
import { OdfStyles, parseOdfXml } from '../src/core/legacy/odf/common'
import { excelFormat } from '../src/core/legacy/odf/ods-format'
import { evaluateFormula } from '../src/core/xlsx/formula'
import { formatText, formatValue, shownAsText } from '../src/core/xlsx/numfmt'
import type { FilterValues } from '../src/core/xlsx/types'
import { book, openBook, rows, unzip } from './xlsx-builder'

const f = (v: number, fmt: string) => formatValue(v, fmt).text
const text = (v: number, fmt: string) => evaluateFormula(`TEXT(${v},"${fmt.replace(/"/g, '""')}")`, { provider: { value: () => null, bounds: () => ({ rows: 0, cols: 0 }), hasSheet: () => true }, r: 0, c: 0 })

describe('a number format with a section for text', () => {
  test('a negative number has its sign and its decimals (recorded in Excel 16: XLibur/ExcelNumberFormat, pull request 33 and its tests)', () => {
    const table: [number, string, string][] = [
      [-3, '0;@', '-3'],
      [-1.5, '0;@', '-2'],
      [-1.5, '0.00;@', '-1.50'],
      [-3, '[<0]0;@', '-3'],
      [-3, '[<0]0.00;@', '-3.00'],
      [-3, '[=-3]0;@', '-3'],
      [-3, '[>5]0;0.0;@', '-3.0'],
      [-2, '[<0]General', '-2'],
      [-2, '[<-1]General', '-2'],
      [-2, '[<0][Red]General', '-2'],
      // as it was: another section for numbers is there, or more than the word General
      [-3, '0;0.0;@', '3.0'],
      [-3, '[<0]0;0;@', '3'],
      [-0.25, '[<0]0.00', '0.25'],
      [-2, '[<0]"a"General', 'a2'],
      [-2, '[<0][$-409]General', '2'],
      [-2, '[<0]""General', '2'],
      [-0.5, '[Red];@', '-0.5'],
      [-1, '[<0]"p"0;"m"0;"z"0;"t"@', 'p1'],
      [-1, '"p"0;"m"0;"z"0;"t"@', 'm1'],
      [-1.5, '0.00;"neg";@', 'neg'],
      [3, '[>5]0.00;@', '3'],
      [7, '[<0]0;0.0;@', '7.0'],
      [0, '0;0.00;@', '0'],
    ]
    for (const [v, fmt, want] of table) expect([v, fmt, f(v, fmt), text(v, fmt)]).toEqual([v, fmt, want, want])
  })

  test('groups, a percentage, General, money, colors and a fraction', () => {
    expect(['#,##0;@', '0.0%;@', 'General;@', '"$"#,##0.00;@', '# ?/?;@', '0.0E+0;@'].map((x) => f(-1234.5, x))).toEqual(['-1,235', '-123450.0%', '-1234.5', '-$1,234.50', '-1234 1/2', '-1.2E+3'])
    expect([formatValue(-3, '[Blue]0;[Red]@'), formatValue(3, '[Blue]0;[Red]@'), formatText('n/a', '0;"text "@')]).toEqual([{ text: '-3', color: '#0000ff' }, { text: '3', color: '#0000ff' }, 'text n/a'])
  })

  test('zero is shown by the first of two sections for numbers', () => {
    expect([f(0, '0.00;-0.00;@'), f(0, '"+"0;-0;@'), f(0, '0.00;@')]).toEqual(['0.00', '+0', '0.00'])
    // three of them: the third, empty or not
    expect([f(0, '0;-0;;@'), f(0, '0;-0;"none";@')]).toEqual(['', 'none'])
  })

  test('an empty section hides its numbers, one of a color alone shows them', () => {
    for (const fmt of [';@', ';;@', ';;;@']) expect([fmt, ...[3, 0, -3].map((v) => f(v, fmt)), formatText('n/a', fmt)]).toEqual([fmt, '', '', '', 'n/a'])
    expect([f(3, '0;;@'), f(-3, '0;;@')]).toEqual(['3', ''])
    // ("a section of only a color shows the number as General": the record has -0.5 in this format and 0.5 in `[Red];0`)
    expect([f(-0.5, '[Red];@'), f(0.5, '[Red];@')]).toEqual(['-0.5', '0.5'])
    // (a fill before the word: not known, as it was)
    expect(f(-2, '[<0]* General')).toBe('2')
  })

  test('random formats: with a section for text behind it a format shows numbers as without', () => {
    let a = 1458
    const rnd = (n: number) => {
      a = (a + 0x6d2b79f5) | 0
      let t = Math.imul(a ^ (a >>> 15), 1 | a)
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
      return Math.floor((((t ^ (t >>> 14)) >>> 0) / 4294967296) * n)
    }
    const pick = <T,>(xs: T[]) => xs[rnd(xs.length)]
    const part = () => pick(['', '', '[Red]', '[Color10]']) + pick(['', '', '-', '(', '"about "', '_(']) + pick(['0', '#,##0', '#', '000', 'General', '?0']) + pick(['', '', '.0', '.00', '.0#', '%', ' ?/?', 'E+0', ',']) + pick(['', '', '" kg"', ')', '_)'])
    const seen = new Set<string>()
    let negative = 0
    for (let i = 0; i < 12_000; i++) {
      const fmt = rnd(2) ? part() : `${part()};${part()}`
      const v = pick([1, -1, -1]) * pick([0, rnd(10), rnd(100_000) / 100, rnd(1e9) / 1e6])
      const key = `${fmt}\n${v}`
      if (seen.has(key)) continue
      seen.add(key)
      if (v < 0) negative++
      for (const t of ['@', '"text: "@', '[Red]@_)']) expect([v, fmt, formatValue(v, `${fmt};${t}`)]).toEqual([v, fmt, formatValue(v, fmt)])
    }
    expect([seen.size > 9000, negative > 4000]).toEqual([true, true])
  })

  test('an .ods with a limit other than 0 and a section for text has one minus sign', () => {
    const NS = 'xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:number="urn:oasis:names:tc:opendocument:xmlns:datastyle:1.0"'
    const digits = '<number:number number:decimal-places="1" number:min-decimal-places="1" number:min-integer-digits="1"/>'
    const code = (own: string, kind = 'text-style') => excelFormat(new OdfStyles(undefined, parseOdfXml(`<office:document-content ${NS}><office:automatic-styles><number:number-style style:name="P">${digits}</number:number-style><number:${kind} style:name="N">${own}<style:map style:condition="value()&lt;-100" style:apply-style-name="P"/></number:${kind}></office:automatic-styles></office:document-content>`)), 'N')!
    const withText = code('<number:text-content/>')
    expect([withText, f(-300, withText), f(-50, withText), f(20, withText)]).toEqual(['[<-100]0.0;@', '-300.0', '-50', '20'])
    // (without `@` the section takes the sign away: it is written)
    for (const fmt of [code('<number:text>none</number:text>'), code(digits, 'number-style')]) expect([fmt, f(-300, fmt)]).toEqual([fmt, '-300.0'])
  })
})

describe('a filter that a file saved up to 0.24.0 names by what was shown then', () => {
  /** which values are let through when a filter is set on the other column, and what is ticked in the list of this one */
  const after = async (code: string, values: number[], named: string) => {
    const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="1"><numFmt numFmtId="170" formatCode="${code}"/></numFmts><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf numFmtId="170" applyNumberFormat="1"/></cellXfs></styleSheet>`
    const tail = `<autoFilter ref="A1:B${values.length + 1}"><filterColumn colId="0"><filters><filter val="${named}"/></filters></filterColumn></autoFilter>`
    const { engine } = await openBook(await book({ sheets: [{ name: 'S', rows: rows([['Change', 'Row'], ...values.map((v) => [{ s: 1, v }, 1])]), tail }], styles }))
    const { shown } = (await engine.call('xlsx.filterValues', [0, 0])) as FilterValues
    await engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col: 1, shown: ['1'] }])
    const xml = await (await unzip((await engine.call('save', [])) as Blob)).text('xl/worksheets/sheet1.xml')
    const hidden = new Set([...xml.matchAll(/<row [^>]*>/g)].filter(([t]) => t.includes('hidden="1"')).map(([t]) => Number(/ r="(\d+)"/.exec(t)![1]) - 2))
    return { shown, through: values.filter((_, i) => !hidden.has(i)) }
  }

  test.each([
    ['0;@', '3', ['3', '-3'], [-3]],
    ['0.00;@', '3', ['3', '-3.00'], [-3]],
    ['0.00;@', '1234.5', ['1234.5', '-1234.50'], [-1234.5]],
    ['0;@&quot; m&quot;', '3 m', ['3 m', '-3'], [-3]],
    ['0.00;-0.00;@', '0', ['0', '0.00'], [0]],
    // (what is shown as Excel shows it since)
    ['General', '1E-05', ['1E-05', '0.00001'], [0.00001]],
    ['@&quot; pcs&quot;', '5 pcs', ['5 pcs', '5'], [5]],
    ['&quot;low&quot;', 'low', ['low'], [5, 0.00001, 7]],
    ['#,##0.', '5', ['5', '5.'], [5]],
    ['[$-410]mmmm', 'January', ['January', 'gennaio'], [5, 0.00001, 7]],
  ])('in %s, %s, still finds its rows', async (code, named, shown, through) => {
    expect(await after(code, code === '0;@' || code.startsWith('0') ? [5, -3, 0, -1234.5, 7] : [5, -3, 0.00001, 7], named)).toEqual({ shown, through })
  })
  test('is taken as it stands where a cell shows that now', async () => {
    expect(await after('0;@', [5, -3, 3], '3')).toEqual({ shown: ['3'], through: [3] })
    expect(await after('0;@', [5, -3, 7], '-3')).toEqual({ shown: ['-3'], through: [-3] })
    // (nor is a number that nothing is shown of let through with the empty cells)
    expect((await after(';@', [5, -3], '3')).shown).toEqual(['3'])
  })
  test('only a number that the section for text took was shown so', () => {
    expect([shownAsText(-3, '0;@'), shownAsText(0, '0;-0;@')]).toEqual(['3', '0'])
    for (const [v, fmt] of [[3, '0;@'], [0, '0;@'], [-3, '0;-0;@'], [-3, '0;-0;0;@'], [-3, '[<0]0;@'], [-3, 'h:mm;@'], [-3, '@'], [-3, '0']] as const) expect(shownAsText(v, fmt)).toBeUndefined()
  })
})
