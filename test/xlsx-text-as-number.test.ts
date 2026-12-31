import { describe, expect, test } from 'bun:test'
import { fieldForm, fieldFormat } from '../src/core/convert'
import { setThisYear } from '../src/core/xlsx/formula/dates'
import { evaluate, FormulaError, parseFormula, parseNumberText } from '../src/core/xlsx/formula'
import { formatValue } from '../src/core/xlsx/numfmt'
import { readDateTime } from '../src/core/xlsx/typed-date'
import { readTyped } from '../src/core/number-input'
import { Engine } from '../src/core/worker/engine'

/** a formula by itself, in the year 2026 */
const value = (f: string, now = new Date(2026, 5, 15)) => {
  const v = evaluate(parseFormula(f), { sheet: 'S', r: 0, c: 0, provider: { value: () => null, now: () => now } } as never)
  return v instanceof FormulaError ? v.code : v
}
const day = (y: number, m: number, d: number) => Date.UTC(y, m - 1, d) / 86400000 + 25569

describe('a text a formula calculates with', () => {
  const READ: [string, number][] = [
    // the name of a month right beside its day or its year (#1537)
    ['MONTH("January"&1)', 1],
    ['MONTH("March"&1)', 3],
    ['MONTH("Sep"&"30")', 9],
    ['DATEVALUE("March2027")', day(2027, 3, 1)],
    ['DATEVALUE("1Mar2027")', day(2027, 3, 1)],
    ['DATEVALUE("1Mar27")', day(2027, 3, 1)],
    ['MONTH("March 1")', 3],
    ['MONTH("6-Mar")', 3],
    ['"1March"+0', day(2026, 3, 1)],
    ['"Dec31"+0', day(2026, 12, 31)],
    ['"March 1"+0', day(2026, 3, 1)],
    ['"1/March"+0', day(2026, 3, 1)],
    ['"March 1st"+0', day(2026, 3, 1)],
    ['"6-Mar 18:00"+0', day(2026, 3, 6) + 0.75],
    ['"Jan 5 12 PM"+0', day(2026, 1, 5) + 0.5],
    // an hour with AM or PM, minutes over 59 (#1561)
    ['TIMEVALUE("6 PM")', 0.75],
    ['HOUR("9 am")', 9],
    ['"12 AM"+0', 0],
    ['TIMEVALUE("12:60")*24', 13],
    ['TIMEVALUE("6:30 PM")*24', 18.5],
    ['DATEVALUE("31-Dec-2026 6 PM")', 46387],
    // days without a year, months with one, amounts (#1584)
    ['VALUE("Jan-26")', 46048],
    ['"Jan-26"+0', 46048],
    ['VALUE("2-Jan")', 46024],
    ['VALUE("1/2026")', 46023],
    ['DATEVALUE("Jan-26")', 46048],
    ['DATEVALUE("7/5")', day(2026, 7, 5)],
    ['VALUE("5€")', 5],
    ['VALUE("$-5")', -5],
    ['VALUE("-$5")', -5],
    ['VALUE("€1,234.50")', 1234.5],
    ['VALUE("($5)")', -5],
    ['COUNTIF({"5€","2-Jan"},5)', 1],
    // what is shown as text is
    ['LEN(TEXT("Mar 5","@"))', 5],
  ]
  for (const [f, v] of READ) test(`=${f}`, () => expect(value(f)).toBeCloseTo(v, 9))

  for (const t of ['1/2', '3-4', 'Foo1', 'March', '30-Feb', 'Feb 30', '13/2026', '1/5000', '6PM', '13 PM', '0 AM', '12:60 PM', '25:60', '1:00:60', '$-$5', '-$-5', '$5€', '€1.500', '1.500 ₫', '($-5)', '5€5', 'Mar 5 x', 'x Mar 5'])
    test(`"${t}" is no number`, () => expect(value(`VALUE("${t}")`)).toBe('#VALUE!'))

  test('the year is that of the day the formula is computed on', () => {
    expect(value('YEAR("2-Jan")', new Date(2031, 0, 1))).toBe(2031)
    expect(value('YEAR("2-Jan")', new Date(2026, 11, 31))).toBe(2026)
    // (29 February in a year that has none)
    expect(value('VALUE("29-Feb")')).toBe('#VALUE!')
    expect(value('VALUE("29-Feb")', new Date(2028, 0, 1))).toBe(day(2028, 2, 29))
    // (outside a formula it is this one, also after one was computed)
    const before = setThisYear(() => 2040)
    value('"2-Jan"+0')
    expect(parseNumberText('2-Jan')).toBe(day(2040, 1, 2))
    setThisYear(before)
  })

  test('a part of a text cut at a sign stays a text where its number would say nothing', () => {
    expect(value('INDEX(SPLIT("Mar 5,12",","),1,1)')).toBe('Mar 5')
    expect(value('INDEX(SPLIT("Mar 5,12",","),1,2)')).toBe(12)
    expect(value('INDEX(SPLIT("INV;12-2026",";"),1,2)')).toBe('12-2026')
    for (const t of ['Mar 5', '6 PM', '5€', '1/2026', 'DEC2024', '007']) expect(value(`TEXT("${t}","@")`)).toBe(t)
    expect(value('TEXT("6 PM","hh:mm")')).toBe('18:00')
  })

  test('a number alone is no day of this year', () => {
    for (const t of ['5', '12', ' 7 ', '31']) expect(value(`DATEVALUE("${t}")`)).toBe('#VALUE!')
  })

  test('a long text is not looked through for a date', () => {
    const started = performance.now()
    for (const t of ['1/1/2026' + ' '.repeat(32000) + 'a\nb', '- ' + ' '.repeat(32000) + 'x', '$ ' + ' '.repeat(32000) + 'x', 'Mar' + ' '.repeat(32000) + 'x']) expect(parseNumberText(t)).toBeNull()
    expect(performance.now() - started).toBeLessThan(1000)
  })
})

describe('typed into a cell', () => {
  const typed = (t: string, locale = 'en-US') => {
    const n = readTyped(t, locale)
    return n ? n.value : readDateTime(t, { date1904: false, locale, year: 2026 })
  }
  test('an hour with AM or PM, a month with its year, an amount with the sign after the currency (#1561, #1584)', () => {
    expect(typed('6 PM')).toEqual({ serial: 0.75, fmt: 'h:mm AM/PM' })
    expect(typed('9 am')).toEqual({ serial: 0.375, fmt: 'h:mm AM/PM' })
    expect(typed('1/2/2026 6 PM')).toEqual({ serial: 46024.75, fmt: 'm/d/yyyy h:mm AM/PM' })
    expect(typed('1/2026')).toEqual({ serial: 46023, fmt: 'mmm-yy' })
    expect(typed('12/2026', 'de-DE')).toEqual({ serial: 46357, fmt: 'mmm-yy' })
    expect(typed('$-5')).toBe(-5)
  })
  test('what is none stays text', () => {
    for (const t of ['12:60', '6PM', '6 P', '13 PM', '13/2026', '1/5000', '12-2026', '-$-5', '$--5']) expect(typed(t), t).toBeUndefined()
    // (the fields of a file, and an edit of an older version)
    for (const t of ['6 PM', '1/2026']) expect(readDateTime(t, { date1904: false, year: 0 }), t).toBeUndefined()
  })
})

describe('negative numbers in parentheses in a text file (#1557)', () => {
  const point = { decimalComma: false, pointGroups: false }
  const comma = { decimalComma: true, pointGroups: true }
  const READ: [string, number, typeof point][] = [
    ['(40)', -40, point], ['(5.25)', -5.25, point], ['(5.50)', -5.5, point], ['(1,234.50)', -1234.5, point], ['($20.00)', -20, point], ['($1,234.50)', -1234.5, point], ['(5%)', -0.05, point],
    ['5.5 %', 0.055, point], ['-5 %', -0.05, point], ['(5.5 %)', -0.055, point], ['(50 ₫)', -50, point], ['(1.234,50)', -1234.5, comma], ['(12,5)', -12.5, comma],
    // (more characters than General writes)
    ['(123456789.12)', -123456789.12, point], ['(1234567890.12)', -1234567890.12, point], ['(123456789012)', -123456789012, point], ['(123456789,12)', -123456789.12, comma], ['(12345.123456)', -12345.123456, point],
  ]
  for (const [t, v, signs] of READ)
    test(t, () => {
      const { k, fmt } = fieldForm(t, signs)
      expect(k).toBe(v)
      // (shown as the file has it, in the signs of a cell)
      const shown = formatValue(v, fieldFormat(fmt), false).text
      expect(signs.decimalComma ? shown.replace(/[.,]/g, (c) => (c === '.' ? ',' : '.')) : shown).toBe(t)
    })
  for (const t of ['(0)', '(007)', '(-5)', '($-5)', '(+5)', '(1E5)', '(.5)', '(5.)', '()', '(', '(5', '((5))', '(5) x', '(abc)', '(1,2)', '(12345678901234567)', '(1.12345678901234)', '1,234.5 %'])
    test(`${t} stays text`, () => expect(fieldForm(t, point).k).toBeNull())

  test('they count in a sum, and the file is written as it was', async () => {
    const text = 'Item,Amount\nA,100\nB,(40)\nC,"(1,234.50)"\nD,($20.00)\nE,5.5 %\nF,(see note)\n'
    const engine = new Engine(() => {})
    await engine.open(new TextEncoder().encode(text), { name: 'amounts.csv' })
    await engine.call('xlsx.load', [0])
    await engine.call('xlsx.set', [0, [{ r: 0, c: 3, input: '=SUM(B2:B7)' }, { r: 1, c: 3, input: '=COUNT(B2:B7)' }]] as never)
    const block = (await engine.call('xlsx.block', [0, 0, 10] as never)) as unknown as { rows: { cells: [number, string, number, number][] }[] }
    const shown = block.rows.map((row) => row.cells.map((c) => c[1]))
    expect(shown[0].at(-1)).toBe('-1194.445')
    expect(shown[1].at(-1)).toBe('5')
    expect(shown.slice(1).map((r) => r[1])).toEqual(['100', '(40)', '(1,234.50)', '($20.00)', '5.5 %', '(see note)'])
    await engine.call('xlsx.set', [0, [{ r: 0, c: 3, input: '' }, { r: 1, c: 3, input: '' }]] as never)
    const out = (await ((await engine.call('xlsx.text', [0, ','] as never)) as Blob).text()).replace(/^\uFEFF/, '').replace(/\r/g, '')
    expect(out).toBe(text)
  })
})
