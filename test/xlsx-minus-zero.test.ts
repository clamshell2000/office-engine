/** a number below zero whose digits are all 0 as it is shown has no minus sign, as in Excel (#1373) */
import { describe, expect, test } from 'bun:test'
import { evaluateFormula } from '../src/core/xlsx/formula'
import { formatValue } from '../src/core/xlsx/numfmt'
import type { FilterValues } from '../src/core/xlsx/types'
import { withZeros } from '../src/core/xlsx/workbook'
import type { Engine } from '../src/core/worker/engine'
import { book, openBook, rows, unzip } from './xlsx-builder'

const f = (v: number, fmt: string) => formatValue(v, fmt).text
const text = (v: number, fmt: string, date1904 = false) => evaluateFormula(`TEXT(${v},"${fmt.replace(/"/g, '""')}")`, { provider: { value: () => null, bounds: () => ({ rows: 0, cols: 0 }), hasSheet: () => true, date1904 }, r: 0, c: 0 })
const both = (v: number, fmt: string) => [f(v, fmt), text(v, fmt)]

describe('a small number below zero', () => {
  test('has no minus sign where all its digits show 0, in a cell and in TEXT()', () => {
    const table: [number, string, string][] = [
      [-0.2, '#,##0', '0'],
      [-0.3, '0', '0'],
      [-0.004, '0.00', '0.00'],
      [-0.0001, '0.0%', '0.0%'],
      [-400, '#,##0,"K"', '0K'],
      [-49_999, '0.0,,"M"', '0.0M'],
      [-0.2, '"$"#,##0', '$0'],
      [-0.2, '#', ''],
      // (a digit of the format's own words is none of the number)
      [-0.2, '0" m2"', '0 m2'],
      [-0.2, '"Q1 "0', 'Q1 0'],
      [-0.2, '000-0000', '000-0000'],
      [-0.2, '[<5]"low "0;0', 'low 0'],
      // a fraction with no place for the whole number
      [-0.01, '?/8', '0/8'],
      [-0.0001, '0/8', '0/8'],
      [-0.01, '??/16', ' 0/16'],
      [-0.01, '?/?', '0/1'],
      [-1e-10, '??/??', ' 0/1 '],
      [-0.06, '"a"?/8', 'a0/8'],
      [-0.06, '?/8 "x"', '0/8 x'],
    ]
    for (const [v, fmt, want] of table) expect([v, fmt, ...both(v, fmt)]).toEqual([v, fmt, want, want])
  })

  test('keeps it as soon as one digit is not 0', () => {
    const table: [number, string, string][] = [
      [-0.5, '0', '-1'],
      [-0.2, '0.0', '-0.2'],
      [-0.005, '0.00', '-0.01'],
      [-0.0005, '0.0%', '-0.1%'],
      [-500, '#,##0,"K"', '-1K'],
      [-0.0001, '0E+0', '-1E-4'],
      [-0.0001, 'General', '-0.0001'],
      [-0.0001, '"about "General', '-about 0.0001'],
      [-0.13, '# ?/8', '- 1/8'],
      // a fraction with a place for the whole number keeps it for zero too (this and the ones of `0/8` below are recorded
      // in Excel 16: SignTests.cs of https://github.com/XLibur/ExcelNumberFormat)
      [-0.01, '# ?/?', '-0    '],
      [-0.01, '# ?/8', '-0    '],
      [-0.07, '?/8', '-1/8'],
      [-1.01, '?/8', '-8/8'],
      [-5, '[$-804][DBNum1]General', '-五'],
    ]
    for (const [v, fmt, want] of table) expect([v, fmt, ...both(v, fmt)]).toEqual([v, fmt, want, want])
  })

  test('that is a time keeps it, in a cell and in TEXT() (recorded there as well)', () => {
    expect(formatValue(-1e-9, 'hh:mm:ss', true).text).toBe('-00:00:00')
    expect(text(-1e-9, 'hh:mm:ss', true)).toBe('-00:00:00')
  })

  test('is written by the section for negative numbers as that section says', () => {
    expect(['0;-0', '#,##0_);(#,##0)', '0.0;[Red]-0.0', '0;0', '[<0]▼0;0'].map((x) => f(-0.02, x).trim())).toEqual(['-0', '(0)', '-0.0', '0', '▼0'])
    expect(formatValue(-0.02, '0;[Red]0').color).toBe('#ff0000')
  })

  test('random formats: the sign stands exactly where a digit is not 0', () => {
    let a = 1373
    const rnd = (n: number) => {
      a = (a + 0x6d2b79f5) | 0
      let t = Math.imul(a ^ (a >>> 15), 1 | a)
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
      return Math.floor((((t ^ (t >>> 14)) >>> 0) / 4294967296) * n)
    }
    const seen = new Set<string>()
    let zeros = 0
    for (let i = 0; i < 20_000; i++) {
      const places = rnd(5)
      const fmt = ['0', '#,##0', '#', '00', '?0'][rnd(5)] + (places ? '.' + '0'.repeat(places) : '') + ['', '%', ',', '" pcs"'][rnd(4)]
      const v = -Number((rnd(100_000) / 10 ** (3 + rnd(7))).toPrecision(5))
      if (!v || seen.has(v + fmt)) continue
      seen.add(v + fmt)
      const plus = f(-v, fmt)
      const zero = !/[1-9]/.test(plus)
      if (zero) zeros++
      expect([v, fmt, f(v, fmt)]).toEqual([v, fmt, (zero ? '' : '-') + plus])
    }
    expect([seen.size > 15_000, zeros > 3000]).toEqual([true, true])
  })
})

describe('a filter goes by what is shown', () => {
  const values = [-0.2, 0.2, -0.004, 0, -3, 5]
  const styles = `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders><cellStyleXfs count="1"><xf/></cellStyleXfs><cellXfs count="2"><xf/><xf numFmtId="3" applyNumberFormat="1"/></cellXfs></styleSheet>`
  const file = (named: string, look = styles, by = 1) =>
    book({ sheets: [{ name: 'S', rows: rows([['Difference', 'Row'], ...values.map((v, i) => [{ s: 1, v: v / by }, i + 1])]), tail: `<autoFilter ref="A1:B7">${named}</autoFilter>` }], styles: look })
  const hidden = async (e: Engine) => {
    const xml = await (await unzip((await e.call('save', [])) as Blob)).text('xl/worksheets/sheet1.xml')
    return [...xml.matchAll(/<row [^>]*>/g)].filter(([t]) => t.includes('hidden="1"')).map(([t]) => Number(/ r="(\d+)"/.exec(t)![1]) - 1)
  }

  test('-0.2, 0.2, -0.004 and 0 are one value, 0, let through and hidden together', async () => {
    const { engine } = await openBook(await file(''))
    expect(((await engine.call('xlsx.filterValues', [0, 0])) as FilterValues).values).toEqual(['-3', '0', '5'])
    await engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col: 0, shown: ['0'] }])
    expect(await hidden(engine)).toEqual([5, 6])
    await engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col: 0, shown: ['-3', '5'] }])
    expect(await hidden(engine)).toEqual([1, 2, 3, 4])
  })

  test('for -0, in a file saved before, has 0 ticked, and lets the same rows through when another one is set', async () => {
    expect(withZeros(['-0', '-0 m2', '-5', '-', '7'], ['0', '0 m2', '5'], new Set(['0', '0 m2']))).toEqual(['-0', '0', '-0 m2', '0 m2', '-5', '-', '7'])
    expect(withZeros(['-0'], ['0', '-0'], new Set(['0']))).toEqual(['-0'])
    expect(withZeros(['-0/8', '-1/8', '-0/1 '], ['0/8', '0/1 '], new Set(['0/8', '0/1 ']))).toEqual(['-0/8', '0/8', '-1/8', '-0/1 ', '0/1 '])
    const { engine } = await openBook(await file('<filterColumn colId="0"><filters><filter val="-0"/></filters></filterColumn>'))
    const v = (await engine.call('xlsx.filterValues', [0, 0])) as FilterValues
    expect([v.values, v.shown]).toEqual([['-3', '0', '5'], ['-0', '0']])
    await engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col: 1, shown: ['1', '3', '4', '5'] }])
    expect(await hidden(engine)).toEqual([2, 5, 6])
  })
  test.each([['0" m2"', '-0 m2'], ['0" m3"', '-0 m3'], ['#,##0" (2024)"', '-0 (2024)'], ['0.0%', '-0.0%']])('for a zero of the format %s, in a file saved before, lets the same rows through', async (code, old) => {
    const look = styles.replace('numFmtId="3"', 'numFmtId="170"').replace('<fonts', `<numFmts count="1"><numFmt numFmtId="170" formatCode="${code.replace(/"/g, '&quot;')}"/></numFmts><fonts`)
    const { engine } = await openBook(await file(`<filterColumn colId="0"><filters><filter val="${old}"/></filters></filterColumn>`, look, code.endsWith('%') ? 1000 : 1))
    expect(((await engine.call('xlsx.filterValues', [0, 0])) as FilterValues).shown).toEqual([old, old.slice(1)])
    await engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col: 1, shown: ['1', '3', '4', '5'] }])
    expect(await hidden(engine)).toEqual([2, 5, 6])
  })
  test('a number whose format leaves its minus out is not taken for a zero', async () => {
    const look = styles.replace('numFmtId="3"', 'numFmtId="170"').replace('<fonts', '<numFmts count="1"><numFmt numFmtId="170" formatCode="0;0"/></numFmts><fonts')
    const { engine } = await openBook(await file('<filterColumn colId="0"><filters><filter val="-3"/></filters></filterColumn>', look))
    expect(((await engine.call('xlsx.filterValues', [0, 0])) as FilterValues).shown).toEqual(['-3'])
  })
  test('for -0 where the format writes it (`0;-0`) lets the zeros out', async () => {
    const { engine } = await openBook(await file('', styles.replace('numFmtId="3"', 'numFmtId="170"').replace('<fonts', '<numFmts count="1"><numFmt numFmtId="170" formatCode="0;-0"/></numFmts><fonts')))
    expect(((await engine.call('xlsx.filterValues', [0, 0])) as FilterValues).values).toEqual(['-3', '-0', '0', '5'])
    await engine.call('xlsx.sheetOp', [0, { op: 'filterBy', col: 0, shown: ['-0'] }])
    expect(await hidden(engine)).toEqual([2, 4, 5, 6])
    expect(((await engine.call('xlsx.filterValues', [0, 0])) as FilterValues).shown).toEqual(['-0'])
  })
})
