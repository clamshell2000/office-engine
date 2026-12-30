/** #1372: an address typed in the Name box is read by the view itself; the worker, which reads names too, must say the same */
import { expect, test } from 'bun:test'
import { addressed } from '../src/react/xlsx/selection'
import { book, openBook, rows } from './xlsx-builder'

const SHEETS = ['Data', 'Second one', "It's", 'A1', 'Größe', '2027']
const quoted = (n: string) => `'${n.replace(/'/g, "''")}'`
const open = async () =>
  (
    await openBook(
      await book({
        sheets: SHEETS.map((name) => ({ name, rows: rows([[1, 2], [3, 4]]) })),
        names: '<definedName name="Rate">Data!$B$1</definedName><definedName name="Both">Data!$A$1,Data!$B$2</definedName><definedName name="Total2027x">Data!$B$2</definedName>',
      }),
    )
  ).engine
type Place = { sheet: number; r0: number; c0: number; r1: number; c1: number; more?: unknown[] } | undefined

test('addresses of this sheet and of others', () => {
  const at = (text: string, sheet = 0) => {
    const p = addressed(text, SHEETS.map((name) => ({ name })), sheet)
    return p && [p.sheet, p.r0, p.c0, p.r1, p.c1]
  }
  expect(at('b7')).toEqual([0, 6, 1, 6, 1])
  expect(at(' =$B$7 ', 2)).toEqual([2, 6, 1, 6, 1])
  expect(at('C9:A2')).toEqual([0, 1, 0, 8, 2])
  expect(at("'second ONE'!D4")).toEqual([1, 3, 3, 3, 3])
  expect(at("'It''s'!D4:D5")).toEqual([2, 3, 3, 4, 3])
  for (const other of ['', 'Rate', 'A1,B2', 'A1 A2', 'XFE1', 'A1048577', 'A0', 'Nowhere!A1', "'Data:It''s'!A1", '[1]Data!A1', 'SUM(A1)', 'A1+1', 'Rate:A5', '#REF!', 'A1:B2:C3', 'A1 : B2']) expect([other, at(other)]).toEqual([other, undefined])
})

test('random texts: what the view reads as an address is what the worker finds', async () => {
  const e = await open()
  let seed = 1372
  const n = (k: number) => (seed = (seed * 48271) % 2147483647) % k
  const one = <T>(of: readonly T[]) => of[n(of.length)]
  const cell = () => `${one(['', '$'])}${one(['A', 'b', 'Z', 'AA', 'xfd', 'XFE', 'RC', 'R', 'C'])}${one(['', '', '$'])}${one(['1', '2', '09', '300', '1048576', '1048577', '0', ''])}`
  const lone = () => one([cell, cell, () => `${cell()}:${cell()}`, () => `${one(['A', '$C', 'xfd'])}:${one(['B', '$A', 'XFE'])}`, () => `${one(['1', '$3', '1048576'])}:${one(['2', '$9', '1048577'])}`, () => one(['Rate', 'rate', 'Both', 'Total2027x', 'TRUE', '1.5', '"A1"', '#REF!', 'R1C1', 'r[1]c'])])()
  const text = () => {
    const sheet = one(['', '', '', one(SHEETS) + '!', quoted(one(SHEETS)) + '!', quoted(one(SHEETS)).toUpperCase() + '!', 'Data:A1!', 'Nope!'])
    return one(['', '', '', ' ', '=', '=+', '(']) + sheet + lone() + one(['', '', '', '', ' ', ',' + lone(), ' ' + lone(), ':' + lone(), ' : ' + lone(), '!', ')', '#'])
  }
  const seen = new Set<string>()
  let read = 0
  for (let i = 0; i < 20_000; i++) {
    const t = text()
    const sheet = n(SHEETS.length)
    if (seen.has(`${sheet} ${t}`)) continue
    seen.add(`${sheet} ${t}`)
    const here = addressed(t, SHEETS.map((name) => ({ name })), sheet)
    if (!here) continue
    read++
    const there = (await e.call('xlsx.placeOf', [sheet, t, { r: 4, c: 4 }])) as Place
    expect([t, sheet, here as Place]).toEqual([t, sheet, there])
  }
  expect(read).toBeGreaterThan(1000)
})
