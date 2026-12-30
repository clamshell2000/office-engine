/** "Set precision as displayed" (`calcPr fullPrecision="0"`): a cell holds what its number format shows of it (#1310) */
import { expect, test } from 'bun:test'
import { roundAsShown } from '../src/core/xlsx/numfmt'
import { book, openBook, rows } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const CODES = ['0.00', '0%', '#,##0,', '# ?/?', '0.0E+00', 'm/d/yyyy', '0.0;0.000', '0']
const STYLES =
  `<styleSheet xmlns="${NS}"><numFmts count="${CODES.length}">${CODES.map((c, i) => `<numFmt numFmtId="${164 + i}" formatCode="${c}"/>`).join('')}</numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
  `<fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="${CODES.length + 1}"><xf/>${CODES.map((_, i) => `<xf numFmtId="${164 + i}" applyNumberFormat="1"/>`).join('')}</cellXfs></styleSheet>`
const TWO = 1

test('a number is rounded to what the section of its format shows', () => {
  expect(roundAsShown(3.356, '0.00')).toBe(3.36)
  expect(roundAsShown(1.005, '0.00')).toBe(1.01)
  expect(roundAsShown(-2.5, '0')).toBe(-3)
  expect(roundAsShown(0.123456, '0.0%')).toBe(0.123)
  expect(roundAsShown(1234567, '#,##0,')).toBe(1235000)
  expect(roundAsShown(1234567, '0.0,,"M"')).toBe(1200000)
  expect(roundAsShown(123456, '0.0E+00')).toBe(120000)
  expect(roundAsShown(0.34, '# ?/?')).toBeCloseTo(1 / 3, 12)
  expect(roundAsShown(12.34, '?/8')).toBe(12.375)
  expect(roundAsShown(-3.14159, '0.0;0.000')).toBe(-3.142)
  expect(roundAsShown(0.5, '[>1]0;0.00')).toBe(0.5)
  for (const same of ['General', '@', '', 'm/d/yyyy', 'h:mm', '[h]:mm', ';;;', '"ok"', undefined]) expect(roundAsShown(45000.123456, same)).toBe(45000.123456)
})

async function open(flag = ' fullPrecision="0"') {
  const amount = (r: number) => ({ f: `B${r}*10%`, s: TWO })
  return openBook(
    await book({
      styles: STYLES,
      calcPr: `<calcPr${flag}/>`,
      sheets: [{ name: 'S', rows: rows([['Item', 'Amount', 'Share'], ['a', 10.5, amount(2)], ['b', 20.5, amount(3)], ['c', 8.55, amount(4)], ['Total', null, { f: 'SUM(C2:C4)', s: TWO }]]) }],
    }),
  )
}
const value = async (o: Awaited<ReturnType<typeof open>>, ref: string) => {
  const r = Number(ref.slice(1)) - 1
  const c = ref.charCodeAt(0) - 65
  const b: any = await o.engine.call('xlsx.block', [0, r, r + 1])
  return b.rows[0]?.cells.find((x: any) => x[0] === c)?.[1]
}
const stored = async (o: Awaited<ReturnType<typeof open>>, ref: string) => {
  const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
  return Number(new RegExp(`<c r="${ref}"[^>]*>(?:<f>[^<]*</f>|<f/>)?<v>([^<]*)</v>`).exec(xml)?.[1])
}

test('the total of the issue: of the numbers as they are shown', async () => {
  const o = await open()
  await o.set(0, 'B2', '33.56')
  await o.set(0, 'B3', '12.46')
  expect(await value(o, 'C5')).toBe('5.47')
  expect(await stored(o, 'C5')).toBe(5.47)
  expect(await stored(o, 'C2')).toBe(3.36)
  // the option stays in the file
  expect(await (await o.save()).text('xl/workbook.xml')).toContain('fullPrecision="0"')
  const without = await open('')
  await without.set(0, 'B2', '33.56')
  await without.set(0, 'B3', '12.46')
  expect(await value(without, 'C5')).toBe('5.46')
})

test('a typed constant is rounded as it is typed', async () => {
  const o = await open()
  await o.set(0, 'C2', '1.23456')
  expect(await stored(o, 'C2')).toBe(1.23)
  // General keeps every digit
  await o.set(0, 'E2', '1.23456')
  expect(await stored(o, 'E2')).toBe(1.23456)
})

test('a changed format rounds anew, what reads it too, and Undo brings the digits back', async () => {
  const o = await open()
  await o.set(0, 'D1', '=C2*1000')
  await o.set(0, 'E1', '2.55')
  const format = (ref: string, numFmt: string) => o.engine.call('xlsx.format', [0, { r0: Number(ref.slice(1)) - 1, c0: ref.charCodeAt(0) - 65, r1: Number(ref.slice(1)) - 1, c1: ref.charCodeAt(0) - 65 }, { numFmt }])
  await format('C2', '0')
  expect([await stored(o, 'C2'), await stored(o, 'D1'), await stored(o, 'C5')]).toEqual([1, 1000, 3.91])
  await format('E1', '0')
  expect(await stored(o, 'E1')).toBe(3)
  await o.engine.call('xlsx.undo', [])
  expect(await stored(o, 'E1')).toBe(2.55)
  await o.engine.call('xlsx.undo', [])
  expect([await stored(o, 'C2'), await stored(o, 'D1'), await stored(o, 'C5')]).toEqual([1.05, 1050, 3.96])
  await o.engine.call('xlsx.redo', [])
  expect([await stored(o, 'C2'), await stored(o, 'D1'), await stored(o, 'C5')]).toEqual([1, 1000, 3.91])
})

test('a file that asks to be computed when it is opened is rounded as it is read', async () => {
  const o = await openBook(await book({ styles: STYLES, calcPr: '<calcPr fullPrecision="0" fullCalcOnLoad="1"/>', sheets: [{ name: 'S', rows: rows([[1.239, { f: 'A1*2', s: TWO, v: 9 }, { f: 'SEQUENCE(1,1)*A1', s: TWO }]]) }] }))
  expect(await value(o, 'B1')).toBe('2.48')
  expect(await value(o, 'C1')).toBe('1.24')
  // (seen with every digit)
  const full: any = await o.engine.call('xlsx.cell', [0, 0, 1])
  expect(String(full.value ?? full.input ?? '')).not.toContain('2.478')
})
