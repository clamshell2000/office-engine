/** Ctrl/⌘+Shift+D and Ctrl/⌘+Shift+R do not write over cells: Ctrl/⌘+D and Ctrl/⌘+R fill (#1288) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, xlsxSheet } from './harness'

useBrowser()

for (const [name, key, platform] of [['Ctrl', 'Control', 'Linux x86_64'], ['⌘ on a Mac', 'Meta', 'MacIntel']] as const)
  test(`${name}: with Shift the cells keep what they hold, without it they are filled`, async () => {
    const file = await book({ sheets: [{ name: 'S', rows: rows([[1, 'Paris', 4, 40000], [2, 'Rome', 5, 50000], [3, 'Oslo', 6, 60000]]) }] })
    const v = await viewer(
      { src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'x.xlsx', editable: true, onSave: true },
      { setup: (v) => v.page.addInitScript((p) => Object.defineProperty(navigator, 'platform', { get: () => p }), platform) },
    )
    // (whether the browser is kept from the key: Ctrl+Shift+R reads its page again, and what was changed is gone)
    await v.page.evaluate(() => {
      const w = window as unknown as { __left: string[] }
      w.__left = []
      window.addEventListener('keydown', (e) => void (/^[dr]$/i.test(e.key) && !e.defaultPrevented && w.__left.push(e.key)))
    })
    const press = async (...keys: string[]) => {
      for (const k of keys) await v.page.keyboard.press(`${key}+${k}`)
    }
    // one cell, a row, and a block with a first row and column of its own
    await v.clickCell('D1')
    await press('Shift+R')
    await v.clickCell('B2')
    await press('Shift+D')
    await v.selectRange('A2', 'D2')
    await press('Shift+D')
    await v.selectRange('A1', 'D3')
    await press('Shift+D', 'Shift+R')
    // (the first thing that is done: nothing before it)
    await v.typeCell('F1', 'x')
    await v.waitShown('F1', 'x')
    await press('z')
    await v.waitShown('F1', '')
    expect(await v.btn('Undo').isDisabled()).toBe(true)
    const all = ['A1', 'B1', 'C1', 'D1', 'A2', 'B2', 'C2', 'D2', 'A3', 'B3', 'C3', 'D3']
    const seen = []
    for (const ref of all) seen.push(await v.shown(ref))
    expect(seen).toEqual(['1', 'Paris', '4', '40000', '2', 'Rome', '5', '50000', '3', 'Oslo', '6', '60000'])
    // without Shift: as before
    await v.clickCell('D1')
    await press('r')
    await v.waitShown('D1', '4')
    await v.selectRange('B1', 'B3')
    await press('d')
    await v.waitShown('B3', 'Paris')
    expect(await v.page.evaluate(() => (window as unknown as { __left: string[] }).__left)).toEqual([])
    const s = await xlsxSheet((await v.save()).bytes)
    expect(all.map((c) => s.cell(c)).join('|')).toBe('1|Paris|4|4|2|Paris|5|50000|3|Paris|6|60000')
    expect(v.errors).toEqual([])
  })
