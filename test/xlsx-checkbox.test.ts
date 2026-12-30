/** Checkboxes of cells (#1282) */
import { describe, expect, test } from 'bun:test'
import type { DrawItem } from '../src/core/draw/types'
import { workbookPages } from '../src/core/xlsx/draw'
import { Engine } from '../src/core/worker/engine'
import { FontBook } from '../src/core/font/book'
import { testFont } from './font-builder'
import { checkboxComplements } from '../src/core/xlsx/checkbox'
import { parseXml } from '../src/core/xml'
import type { SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { at, book, openBook, type BookSpec, type Opened } from './xlsx-builder'
import { checks } from './xlsx-checkbox-book'

const range = (ref: string) => {
  const [a, b = a] = ref.split(':').map(at)
  return { r0: a.r, c0: a.c, r1: b.r, c1: b.c }
}
const open = async (extra = {}) => openBook(await book(checks(extra)))
const boxes = (o: Opened, ref = 'B1:B10') => o.engine.call('xlsx.checks', [0, [range(ref)]]) as Promise<{ r: number; c: number; on: boolean }[]>
const op = (o: Opened, x: SheetOp) => o.engine.call('xlsx.sheetOp', [0, x])
const del = (o: Opened, ref: string) => op(o, { op: 'clear', range: range(ref), checks: true })

describe('checkboxes', () => {
  test('the complements that are checkboxes, of the bag part', () => {
    const bag = (type: string) => parseXml(`<FeaturePropertyBags><bag type="${type}"/><bag type="XFControls"><bagId k="CellControl">0</bagId></bag><bag type="XFComplement"><bagId k="XFControls">1</bagId></bag><bag type="XFComplements"><a k="MappedFeaturePropertyBags"><bagId>2</bagId></a></bag></FeaturePropertyBags>`)
    expect([...checkboxComplements(bag('Checkbox'))]).toEqual([0])
    expect([...checkboxComplements(bag('Other'))]).toEqual([])
  })

  test('those a key turns: not a formula’s, not a text in that format; an empty one is unticked', async () => {
    const o = await open()
    expect((await boxes(o)).map((x) => [x.r + 1, x.on])).toEqual([[2, true], [3, false], [4, true], [8, false]])
  })

  test('turned by an ordinary entry, the format stays; one step of Undo', async () => {
    const o = await open()
    const all = await boxes(o, 'B2:B4')
    await o.engine.call('xlsx.set', [0, all.map(({ r, c }) => ({ r, c, input: 'FALSE' }))])
    expect((await boxes(o, 'B2:B4')).map((x) => x.on)).toEqual([false, false, false])
    expect(await o.shown(0, 6, 1)).toBe('0')
    await o.engine.call('xlsx.undo', [])
    expect((await boxes(o, 'B2:B4')).map((x) => x.on)).toEqual([true, false, true])
    expect(await o.shown(0, 6, 1)).toBe('2')
  })

  test('Delete unticks, and with none ticked takes the boxes away; each one step', async () => {
    const o = await open()
    await del(o, 'A2:B4')
    expect((await boxes(o, 'B2:B4')).map((x) => x.on)).toEqual([false, false, false])
    expect(await o.shown(0, 1, 0)).toBe('')
    await del(o, 'B2:B4')
    expect(await boxes(o, 'B2:B4')).toEqual([])
    await o.engine.call('xlsx.undo', [])
    expect((await boxes(o, 'B2:B4')).map((x) => x.on)).toEqual([false, false, false])
    await o.engine.call('xlsx.undo', [])
    expect((await boxes(o, 'B2:B4')).map((x) => x.on)).toEqual([true, false, true])
    expect(await o.shown(0, 1, 0)).toBe('one')
  })

  test('a clear of another kind (a cut, a host) empties as before and keeps the format', async () => {
    const o = await open()
    await op(o, { op: 'clear', range: range('B2:B4') })
    expect((await boxes(o, 'B2:B4')).map((x) => x.on)).toEqual([false, false, false])
  })

  test('a protected sheet: an unlocked box is turned, a locked one says why not; Delete keeps the box', async () => {
    const rows = checks().sheets[0].rows!.replace('<c r="B2" s="1"', '<c r="B2" s="2"')
    const o = await open({ sheets: [{ name: 'S', rows, tail: '<sheetProtection sheet="1"/>' }] })
    await o.engine.call('xlsx.set', [0, [{ r: 1, c: 1, input: 'FALSE' }]])
    await expect(o.engine.call('xlsx.set', [0, [{ r: 2, c: 1, input: 'TRUE' }]])).rejects.toThrow(/protected/)
    await del(o, 'B2')
    expect((await boxes(o, 'B2')).length).toBe(1)
  })

  test('the file keeps the bag and the formats that name it, also with new formats added', async () => {
    const o = await open()
    await o.engine.call('xlsx.format', [0, range('B2'), { b: true, numFmt: '0.00' }])
    await op(o, { op: 'insertRows', at: 1, n: 1 })
    const saved = await o.save()
    expect(await saved.text('xl/featurePropertyBag/featurePropertyBag.xml')).toContain('type="Checkbox"')
    const again = await openBook(saved.blob)
    expect((await boxes(again)).map((x) => [x.r + 1, x.on])).toEqual([[3, true], [4, false], [5, true], [9, false]])
  })

  test('copied and filled, the cells are boxes as they were', async () => {
    const o = await open()
    const clip = (await o.engine.call('xlsx.copy', [0, range('B2:B3'), false])) as XlsxClip
    await op(o, { op: 'paste', range: range('D2:D3'), cells: clip.cells, from: { sheet: clip.sheet, r0: 1, c0: 1 } })
    expect((await boxes(o, 'D2:D3')).map((x) => x.on)).toEqual([true, false])
    await op(o, { op: 'fill', range: range('D3:D5'), dir: 'down' })
    expect((await boxes(o, 'D3:D5')).map((x) => x.on)).toEqual([false, false, false])
  })

  /** the texts and the number of ticks on the first printed page */
  async function printed(extra: Partial<BookSpec> = {}, more: { showFormulas?: boolean } = {}) {
    const engine = new Engine(() => {})
    await engine.open(await book(checks(extra)), { name: 'book.xlsx' })
    const wb = (engine as unknown as { xlsx: Parameters<typeof workbookPages>[0] }).xlsx
    const fonts = new FontBook([{ family: 'Calibri', src: testFont({ family: 'Calibri', advance: 500, space: 250 }) }])
    const { pages } = await workbookPages(wb, [0], { fonts, part: async () => null, date: new Date(0), file: 'book.xlsx', onWarning: () => {}, ...more })
    const texts: string[] = []
    let [ticks, boxes] = [0, 0]
    const walk = (items: DrawItem[]) => {
      for (const it of items) {
        if (it.t === 'group') walk(it.items)
        else if (it.t === 'text') texts.push(it.text)
        // (a tick is the one stroked path of two lines from one point, a box the one of a rectangle)
        else if (it.t === 'path' && it.stroke && it.d.length === 3 && it.d[2].k === 'L') ticks++
        else if (it.t === 'path' && it.stroke && it.d.at(-1)!.k === 'Z') boxes++
      }
    }
    walk(pages[0].items)
    return { texts, ticks, boxes }
  }

  test('the printed page draws a box for each, ticked ones with their tick, and no TRUE or FALSE', async () => {
    const { texts, ticks, boxes } = await printed()
    expect(texts.filter((t) => /TRUE|FALSE/.test(t))).toEqual([])
    expect(texts).toContain('n/a')
    expect([ticks, boxes]).toEqual([2, 5])
  })

  test('printed with formulas shown, the value stands there as in the grid', async () => {
    const { texts, boxes } = await printed({}, { showFormulas: true })
    expect(boxes).toBe(0)
    expect(texts.filter((t) => /^(TRUE|FALSE)$/.test(t))).toEqual(['TRUE', 'FALSE', 'TRUE'])
  })
})

test('a bag part of a hundred thousand entries does not hold the opening up', () => {
  const root = parseXml(`<FeaturePropertyBags><bag type="XFComplements"><a>${'<bagId>1</bagId>'.repeat(100_000)}</a></bag><bag>${'<bagId k="z">0</bagId>'.repeat(100_000)}</bag></FeaturePropertyBags>`)
  const from = performance.now()
  expect(checkboxComplements(root).size).toBe(0)
  expect(performance.now() - from).toBeLessThan(3000)
})
