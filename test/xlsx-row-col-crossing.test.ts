import { describe, expect, test } from 'bun:test'
import type { CellFormat } from '../src/core/xlsx/types'
import { MAX_COL, MAX_ROWS } from '../src/core/xlsx/workbook'
import { book, openBook, rows, type Opened } from './xlsx-builder'

const COL_C = { r0: 0, c0: 2, r1: MAX_ROWS - 1, c1: 2 }
const ROW_3 = { r0: 2, c0: 0, r1: 2, c1: MAX_COL - 1 }
const ALL_BORDERS = { border: 'all' }
const OUTLINE_BORDER = { border: 'outer' }
const LEFT_BORDER = { lines: { left: { style: 'thin' } } }

const format = (o: Opened, range: object, patch: object) => o.engine.call('xlsx.format', [0, range, patch]) as Promise<any>
const formatOf = (o: Opened, r: number, c: number) => o.engine.call('xlsx.formatOf', [0, { r0: r, c0: c, r1: r, c1: c }]) as Promise<CellFormat>
const undo = (o: Opened) => o.engine.call('xlsx.undo', [])

const fresh = async () => openBook(await book({ sheets: [{ name: 'Sheet1', rows: rows([['a']]) }] }))
const reopen = async (o: Opened) => openBook((await o.save()).blob)

const expectAllFourBorders = (f: CellFormat) => {
  for (const side of ['top', 'bottom', 'left', 'right'] as const) {
    expect(f.lines[side]?.style).toBe('thin')
  }
}

describe('whole-row formatting preserves styled column crossings (#1486)', () => {
  test('column C yellow + all borders, then row 3 all borders keeps C3 yellow and bordered (including after save/reopen and undo)', async () => {
    const o = await fresh()
    await format(o, COL_C, { fill: '#ffff00' })
    await format(o, COL_C, ALL_BORDERS)
    await format(o, ROW_3, ALL_BORDERS)

    const c3 = await formatOf(o, 2, 2)
    expect(c3.fill).toBe('#ffff00')
    expectAllFourBorders(c3)
    expect((await formatOf(o, 1, 2)).fill).toBe('#ffff00')
    expect((await formatOf(o, 3, 2)).fill).toBe('#ffff00')
    const a3 = await formatOf(o, 2, 0)
    expect(a3.fill).toBeNull()
    expectAllFourBorders(a3)

    // Survives save + reopen
    const o2 = await reopen(o)
    const c3Saved = await formatOf(o2, 2, 2)
    expect(c3Saved.fill).toBe('#ffff00')
    expectAllFourBorders(c3Saved)

    // Undo removes row 3's borders and keeps column C yellow + all borders
    await undo(o)
    const c3Undone = await formatOf(o, 2, 2)
    expect(c3Undone.fill).toBe('#ffff00')
    expectAllFourBorders(c3Undone)
    expect((await formatOf(o, 2, 0)).lines.top).toBeNull()
  })

  test('column C yellow + all borders, then row 3 outline border keeps C3 yellow and all four borders', async () => {
    const o = await fresh()
    await format(o, COL_C, { fill: '#ffff00' })
    await format(o, COL_C, ALL_BORDERS)
    await format(o, ROW_3, OUTLINE_BORDER)

    const o2 = await reopen(o)
    const c3 = await formatOf(o2, 2, 2)
    expect(c3.fill).toBe('#ffff00')
    expectAllFourBorders(c3)
  })

  test('column C yellow + all borders, then row 3 left border keeps C3 yellow and all four borders', async () => {
    const o = await fresh()
    await format(o, COL_C, { fill: '#ffff00' })
    await format(o, COL_C, ALL_BORDERS)
    await format(o, ROW_3, LEFT_BORDER)

    const o2 = await reopen(o)
    const c3 = await formatOf(o2, 2, 2)
    expect(c3.fill).toBe('#ffff00')
    expectAllFourBorders(c3)
  })

  test('column C yellow + bold, then row 3 bold keeps C3 yellow and bold', async () => {
    const o = await fresh()
    await format(o, COL_C, { fill: '#ffff00' })
    await format(o, COL_C, { b: true })
    await format(o, ROW_3, { b: true })

    const o2 = await reopen(o)
    const c3 = await formatOf(o2, 2, 2)
    expect(c3.fill).toBe('#ffff00')
    expect(c3.b).toBe(true)
    expect((await formatOf(o2, 2, 0)).b).toBe(true)
  })

  test('column C bold only, then row 3 bold does not materialize a redundant C3 cell', async () => {
    const o = await fresh()
    await format(o, COL_C, { b: true })
    await format(o, ROW_3, { b: true })

    const saved = await o.save()
    expect(await saved.text('xl/worksheets/sheet1.xml')).not.toContain('r="C3"')
    const o2 = await openBook(saved.blob)
    expect((await formatOf(o2, 2, 2)).b).toBe(true)
  })
})
