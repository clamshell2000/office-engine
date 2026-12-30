/** The borders of one cell in a bordered range cleared, or given another color: all four of its edges show it (#1278) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

/** the color of the line on each edge of a cell ('' where there is none) */
const around = (v: Viewer, col: string, row: string) =>
  v.page.evaluate(([col, row]) => {
    const head = (kind: string, s: string) => [...document.querySelectorAll(kind)].find((h) => h.textContent === s)?.getBoundingClientRect()
    const c = head('.de-head-c', col)
    const r = head('.de-head-r', row)
    // (not scrolled there yet)
    if (!c || !r) return {}
    const lines = [...document.querySelectorAll('.de-bd')].map((el) => ({ b: el.getBoundingClientRect(), css: getComputedStyle(el) }))
    const [x, y] = [c.left + c.width / 2, r.top + r.height / 2]
    const at = (px: number, py: number) => {
      const l = lines.find(({ b }) => px >= b.left - 2 && px <= b.right + 2 && py >= b.top - 2 && py <= b.bottom + 2)
      return l ? [l.css.borderTopColor, l.css.borderLeftColor, l.css.backgroundColor].find((k) => k === 'rgb(255, 0, 0)') ?? 'line' : ''
    }
    return { top: at(x, r.top), right: at(c.right, y), bottom: at(x, r.bottom), left: at(c.left, y) }
  }, [col, row])

test('all four lines around a cell go, also where the rows above it are read apart from it, and Undo brings them back', async () => {
  const file = await book({ sheets: [{ name: 'S', rows: rows(Array.from({ length: 140 }, (_, r) => [r, 1, 2, 3])) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'list.xlsx', editable: true })
  const go = async (to: string) => {
    await v.page.locator('.de-fx-ref').click()
    await v.page.keyboard.type(to)
    await v.page.keyboard.press('Enter')
  }
  const borders = async (which: string) => {
    await v.btn('Borders').click()
    await v.page.locator(`button[aria-label="${which}"]`).click()
  }
  const until = async (row: string, want: Record<string, string>) => {
    let got = {}
    for (let i = 0; i < 60 && JSON.stringify((got = await around(v, 'C', row))) !== JSON.stringify(want); i++) await v.page.waitForTimeout(50)
    expect(got).toEqual(want)
  }
  const all = { top: 'line', right: 'line', bottom: 'line', left: 'line' }
  await v.page.locator('.de-ebar').waitFor()
  await go('A1:D140')
  await borders('All borders')
  // (rows 1 to 128 are one block of the grid, the rows from 129 on another)
  await go('C138')
  await go('C129')
  await until('129', all)
  await borders('Clear borders')
  await until('129', { top: '', right: '', bottom: '', left: '' })
  await until('131', all)
  await v.page.keyboard.press('ControlOrMeta+z')
  await until('129', all)
  expect(v.errors).toEqual([])
})
