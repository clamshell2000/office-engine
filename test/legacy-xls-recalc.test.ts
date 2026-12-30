/**
 * LibreOffice writes the number 0 where a formula's result is a text (#1241). In a file whose calculation engine is old
 * or unnamed (RECALCID), a formula stored as 0 is computed, and a text it gives takes the place of the 0. Nothing else
 * in the file is computed: Excel 97-2003 is an old engine too, and its results are the right ones.
 */
import { describe, expect, test } from 'bun:test'
import { convert } from '../packages/convert/src/index'
import { convertCfb } from '../src/core/legacy'
import { BlobSource } from '../src/core/source'
import { Engine } from '../src/core/worker/engine'
import type { BlockOut, SheetProgress } from '../src/core/xlsx/types'
import { ZipArchive } from '../src/core/zip'
import { cat, formula, label, number, ptg, rec, str16, stringRec, u16, u32, u8, xlsFile, type Bytes } from './xls-builder'

const recalcId = (build: number) => rec(0x01c1, u16(0x01c1), u16(0), u32(build))
const LIBRE = recalcId(101716)
const name = (s: string) => [u8(s.length), u8(0), [...s].map((c) => c.charCodeAt(0))].flat()
// an add-in function this engine does not have, and a reference into another workbook
const links = [
  rec(0x01ae, u16(1), u16(0x3a01)),
  rec(0x0023, u16(0), u32(0), name('MYFUNC'), u16(2), u8(0x1c), u8(0x17)),
  rec(0x01ae, u16(1), u16(5), u8(0), [...'other'].map((c) => c.charCodeAt(0)), str16('Sheet1')),
  rec(0x0017, u16(2), u16(0), u16(0xfffe), u16(0xfffe), u16(1), u16(0), u16(0)),
]
const passFail = (r: number) => cat(ptg.ref(r, 0), ptg.int(5), ptg.op(0x0c), ptg.attrIf(10), ptg.str('Pass'), ptg.str('Fail'), ptg.funcVar(1, 3))
const concat = (text: string, r: number, c: number) => cat(ptg.str(text), ptg.ref(r, c), ptg.op(0x08))

const file = (records: Bytes[], head: Bytes[] = [LIBRE]) => xlsFile({ head, sheets: [{ name: 'S', records }] })

async function open(bytes: Uint8Array<ArrayBuffer>) {
  const progress: SheetProgress[] = []
  const engine = new Engine((event, data) => event === 'xlsx:progress' && progress.push(data as SheetProgress))
  await engine.open(new Blob([bytes]), { name: 'book.xls' })
  await engine.call('xlsx.load', [0])
  for (const from = Date.now(); !progress.some((p) => p.done) && Date.now() - from < 4000; ) await new Promise((r) => setTimeout(r, 5))
  await engine.call('xlsx.stats', [0, { r0: 0, c0: 0, r1: 0, c1: 0 }])
  const rows = async () => ((await engine.call('xlsx.block', [0, 0, 20])) as BlockOut).rows
  const at = async (r: number, c: number) => (await rows()).find((x) => x.r === r)?.cells.find((x) => x[0] === c)?.[1] ?? ''
  return { engine, at }
}
const values = async (bytes: Uint8Array<ArrayBuffer>, ...cells: [number, number][]) => {
  const x = await open(bytes)
  const out: string[] = []
  for (const [r, c] of cells) out.push(String(await x.at(r, c)))
  return out
}
const converted = async (bytes: Uint8Array) => {
  const zip = await ZipArchive.open(new BlobSource((await convertCfb(bytes)).file))
  return { sheet: await zip.text('xl/worksheets/sheet1.xml'), book: await zip.text('xl/workbook.xml'), strings: zip.list().some((e) => e.name.includes('sharedStrings')) }
}

/** A1 = 8; what LibreOffice leaves of B1 (a text), C1 (a text), D1 (an add-in), E1 (another file), F1 (a real 0) */
const ISSUE = [
  number(0, 0, 8),
  formula(0, 1, passFail(0)),
  formula(0, 2, concat('x: ', 0, 0)),
  formula(0, 3, cat(ptg.nameX(0, 1), ptg.ref(0, 0), ptg.funcVar(255, 2)), 0),
  formula(0, 4, cat(ptg.ref3d(1, 0, 0)), 0),
  formula(0, 5, cat(ptg.ref(0, 0), ptg.int(8), ptg.op(0x04))),
  // (reads a 0 that becomes a text; its own result is a text)
  formula(0, 6, concat('got ', 0, 1)),
  // (reads it and gives a number, which the file holds wrong: it stays)
  formula(0, 7, cat(ptg.ref(0, 0), ptg.int(2), ptg.op(0x05)), 3),
  label(1, 0, 'end'),
]
const ALL: [number, number][] = [[0, 1], [0, 2], [0, 3], [0, 4], [0, 5], [0, 6], [0, 7]]

describe('xls: a formula stored as 0 whose result is a text (#1241)', () => {
  for (const [what, head] of [['LibreOffice’s engine', [LIBRE]], ['no engine named', []]] as const) {
    test(`${what}: the text takes the place of the 0, and nothing else changes`, async () => {
      expect(await values(file(ISSUE, [...links, ...head]), ...ALL)).toEqual(['Pass', 'x: 8', '0', '0', '0', 'got Pass', '3'])
      // the file says it: whatever reads the converted package has the texts, without computing
      const out = await converted(file(ISSUE, [...links, ...head]))
      expect(out.book).not.toContain('fullCalcOnLoad')
      expect(out.sheet).toContain('<v>Pass</v>')
    })
  }

  test('an Excel’s own engine (114210 and later): the file is taken as it is', async () => {
    for (const build of [114210, 191029]) expect(await values(file(ISSUE, [...links, recalcId(build)]), ...ALL)).toEqual(['0', '0', '0', '0', '0', '0', '3'])
  })

  test('an empty text takes the place of the 0 too, an error does not', async () => {
    const x = await values(file([number(0, 0, 8), formula(0, 1, ptg.str('')), formula(0, 2, cat(ptg.str('a'), ptg.int(2), ptg.op(0x05))), formula(0, 3, cat(ptg.ref(0, 1), ptg.str('.'), ptg.op(0x08)))]), [0, 1], [0, 2], [0, 3])
    expect(x).toEqual(['', '0', '.'])
  })

  test('what reads a 0 whose own result could not be had stays as it is stored', async () => {
    const rows = [
      number(0, 0, 8),
      formula(0, 3, cat(ptg.nameX(0, 1), ptg.ref(0, 0), ptg.funcVar(255, 2)), 0), // an add-in
      formula(0, 4, cat(ptg.ref3d(1, 0, 0)), 0), // another file
      formula(0, 5, cat(ptg.str('a'), ptg.int(2), ptg.op(0x05))), // an error here
      formula(0, 6, cat(ptg.ref(0, 0), ptg.int(8), ptg.op(0x04))), // a real 0
      ...[3, 4, 5, 6].map((c) => formula(1, c, concat('Total: ', 0, c))),
      // (and what reads that one, or a range with it)
      formula(2, 3, concat('It says ', 1, 3)),
      formula(2, 4, cat(ptg.str('Sum '), ptg.area(0, 1, 0, 6), ptg.funcVar(4, 1), ptg.op(0x08))),
      formula(2, 6, concat('It says ', 1, 6)),
    ]
    expect(await values(file(rows, [...links, LIBRE]), [1, 3], [1, 4], [1, 5], [1, 6], [2, 3], [2, 4], [2, 6])).toEqual(['0', '0', '0', 'Total: 0', '0', '0', 'It says Total: 0'])
  })

  test('a file with its results keeps them, whatever this engine would make of them', async () => {
    // the sheet's own name, a comma for the decimal point, and a result of numbers as they are shown
    const rows = [
      number(0, 0, 8),
      number(2, 0, 1.004),
      formula(0, 1, cat(ptg.str(']'), ptg.str('filename'), ptg.ref(0, 0), ptg.funcVar(125, 2), ptg.funcVar(124, 2), ptg.int(1), ptg.op(0x03)), [0, 0]),
      stringRec('S'),
      formula(1, 1, cat(ptg.str('1,5'), ptg.func(33)), 1.5),
      formula(2, 1, cat(ptg.str('1,5'), ptg.int(2), ptg.op(0x05)), 3),
      formula(3, 1, cat(ptg.ref(1, 1), ptg.ref(2, 1), ptg.op(0x03)), 44197.5),
      formula(4, 1, cat(ptg.ref(2, 0), ptg.int(1000), ptg.op(0x05)), 1000),
    ]
    const want = ['S', '1.5', '3', '44197.5', '1000']
    for (const head of [[], [rec(0x000e, u16(0))]]) expect(await values(file(rows, head), [0, 1], [1, 1], [2, 1], [3, 1], [4, 1])).toEqual(want)
  })

  test('the cells of an array formula, each its own', async () => {
    const array = rec(0x0221, u16(0), u16(1), u8(1), u8(1), u16(0), u32(0), u16(9), ptg.area(0, 1, 0, 0), u8(0x17), u8(0), u8(0), u8(0x08))
    const of = (second: Bytes) => values(file([label(0, 0, 'a'), second, formula(0, 1, ptg.exp(0, 1)), array, formula(1, 1, ptg.exp(0, 1))]), [0, 1], [1, 1])
    expect(await of(label(1, 0, 'b'))).toEqual(['a', 'b'])
    // (a number is no text: its 0 stays)
    expect(await of(number(1, 0, 2))).toEqual(['a', '0'])
  })

  test('in CSV, in a saved .xlsx, and for a formula that reads the cell when it is edited', async () => {
    const bytes = file([number(0, 0, 8), formula(0, 1, passFail(0)), formula(0, 2, concat('', 0, 1), [0, 0]), stringRec('Pass')])
    expect(new TextDecoder().decode((await convert(bytes, { name: 'a.xls', to: 'csv' })).data).replace('\ufeff', '').trim()).toBe('8,Pass,Pass')
    const x = await open(bytes)
    const saved = (await x.engine.call('save', [])) as Blob
    expect(await (await ZipArchive.open(new BlobSource(saved))).text('xl/worksheets/sheet1.xml')).toContain('<v>Pass</v>')
    await x.engine.call('xlsx.set', [0, [{ r: 0, c: 3, input: '=B1&"!"' }]])
    expect(await x.at(0, 3)).toBe('Pass!')
  })

  test('tens of thousands of them take their time by their number', async () => {
    const time = async (n: number) => {
      const bytes = file(Array.from({ length: n }, (_, r) => [number(r, 0, r % 9), formula(r, 1, passFail(r))].flat()))
      const from = performance.now()
      await convertCfb(bytes)
      return performance.now() - from
    }
    const [few, many] = [await time(15_000), await time(60_000)]
    console.log(`15,000: ${few.toFixed(0)} ms, 60,000: ${many.toFixed(0)} ms`)
    expect(many).toBeLessThan(Math.max(few, 100) * 10)
  }, 60_000)

  test('many array formulas beside many of them take their time by their number', async () => {
    const one = (r: number) => [formula(r, 2, ptg.exp(r, 2), 1), rec(0x0221, u16(r), u16(r), u8(2), u8(2), u16(0), u32(0), u16(3), ptg.int(1))].flat()
    const time = async (n: number) => {
      const bytes = file([...Array.from({ length: n }, (_, r) => one(r)), ...Array.from({ length: n * 3 }, (_, r) => formula(r, 1, ptg.int(0)))])
      const from = performance.now()
      await convertCfb(bytes)
      return performance.now() - from
    }
    const [few, many] = [await time(5_000), await time(20_000)]
    console.log(`5,000: ${few.toFixed(0)} ms, 20,000: ${many.toFixed(0)} ms`)
    expect(many).toBeLessThan(Math.max(few, 100) * 10)
  }, 60_000)
})
