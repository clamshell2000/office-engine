/** Sort keeps the header of a list of texts on top, and asks where it cannot tell (#616) */
import { expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const TEAMS = [['Name', 'Team'], ['Dora', 'North'], ['Alice', 'South'], ['Carl', 'North'], ['Bob', 'South']]
const open = async (name: string, body: Buffer) => {
  const v = await viewer({ src: `gen/${name}`, name, editable: true }, { viewport: { width: 1000, height: 600 }, setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
  await v.page.locator('.de-ebar').first().waitFor()
  return v
}
const xlsx = async (tail = '') => Buffer.from(await (await book({ sheets: [{ name: 'S', rows: rows(TEAMS), tail }] })).arrayBuffer())
type V = Awaited<ReturnType<typeof open>>
const sort = async (v: V, cell: string, item: RegExp) => {
  const p = await v.cellPoint(cell)
  await v.page.mouse.click(p.x, p.y)
  await v.page.mouse.click(p.x, p.y, { button: 'right' })
  await v.page.locator('.de-ctx').getByText(item).click()
}
const names = async (v: V, list: string[]) => {
  for (const [i, text] of list.entries()) await v.waitShown(`A${i + 1}`, text)
}
const dialog = (v: V) => v.page.locator('[role="alertdialog"]')

test('a CSV of names, phone numbers and dates: the header stays', async () => {
  const v = await open('contacts.csv', Buffer.from('Name,Phone,Joined\nCara,0912345678,2026-05-02\nAda,0913000111,2025-11-20\nBen,0987654321,2026-01-15\n'))
  await sort(v, 'A2', /A → Z/)
  await names(v, ['Name', 'Ada', 'Ben', 'Cara'])
  expect(await dialog(v).count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('a list with a filter: its first row stays, in both directions', async () => {
  const v = await open('sort.xlsx', await xlsx('<autoFilter ref="A1:B5"/>'))
  await sort(v, 'A3', /A → Z/)
  await names(v, ['Name', 'Alice', 'Bob', 'Carl', 'Dora'])
  await sort(v, 'A3', /Z → A/)
  await names(v, ['Name', 'Dora', 'Carl', 'Bob', 'Alice'])
  expect(await dialog(v).count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('a note typed beside a filter goes with its row; a filter on the header alone has the rows under it', async () => {
  const cells = [['Name', 'Qty', 'Note'], ['Cara', 3, 'note-Cara'], ['Ada', 1, 'note-Ada'], ['Ben', 2, 'note-Ben']]
  for (const [ref, cell] of [['A1:B4', 'A2'], ['A1:A4', 'A2'], ['A1:C1', 'A1']]) {
    const body = Buffer.from(await (await book({ sheets: [{ name: 'S', rows: rows(cells), tail: `<autoFilter ref="${ref}"/>` }] })).arrayBuffer())
    const v = await open(`noted-${ref.replace(':', '-')}.xlsx`, body)
    await sort(v, cell, /A → Z/)
    await names(v, ['Name', 'Ada', 'Ben', 'Cara'])
    for (const [i, text] of ['Note', 'note-Ada', 'note-Ben', 'note-Cara'].entries()) await v.waitShown(`C${i + 1}`, text)
    expect(await dialog(v).count()).toBe(0)
    expect(v.errors).toEqual([])
  }
})

test('all words: asked whether the first row is a header', async () => {
  const v = await open('teams.xlsx', await xlsx())
  // Escape: nothing is sorted, and the keyboard is back in the grid
  await sort(v, 'A3', /A → Z/)
  await dialog(v).waitFor()
  expect(await dialog(v).innerText()).toContain('Name · Team')
  await v.page.keyboard.press('Escape')
  await dialog(v).waitFor({ state: 'detached' })
  await names(v, ['Name', 'Dora', 'Alice'])
  await v.page.keyboard.press('ArrowDown')
  await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')?.textContent === 'A4')
  // Enter: it stays on top
  await sort(v, 'A3', /A → Z/)
  await dialog(v).waitFor()
  await v.page.keyboard.press('Enter')
  await names(v, ['Name', 'Alice', 'Bob', 'Carl', 'Dora'])
  // sorted with the others
  await sort(v, 'A3', /Z → A/)
  await dialog(v).getByRole('button', { name: 'Sort it too' }).click()
  await names(v, ['Name', 'Dora', 'Carl', 'Bob', 'Alice'])
  await sort(v, 'A3', /A → Z/)
  await dialog(v).getByRole('button', { name: 'Sort it too' }).click()
  await names(v, ['Alice', 'Bob', 'Carl', 'Dora', 'Name'])
  // rows chosen without the first one: no question
  await v.selectRange('A2', 'A4')
  const p = await v.cellPoint('A3')
  await v.page.mouse.click(p.x, p.y, { button: 'right' })
  await v.page.locator('.de-ctx').getByText(/Z → A/).click()
  await names(v, ['Alice', 'Dora', 'Carl', 'Bob', 'Name'])
  expect(await dialog(v).count()).toBe(0)
  expect(v.errors).toEqual([])
})

test('a formula that gives an empty text is sorted among the texts, a cell with nothing in it last (#1714)', async () => {
  const body = Buffer.from(await (await book({ sheets: [{ name: 'S', rows: rows([['Value', 'What'], ['b', 'text'], [{ f: '""', v: '' }, 'formula'], [null, 'nothing'], [3, 'number'], ['a', 'text']]), tail: '<autoFilter ref="A1:B6"/>' }] })).arrayBuffer())
  const v = await open('empty.xlsx', body)
  const order = async (list: string[]) => {
    for (const [i, text] of list.entries()) await v.waitShown(`B${i + 2}`, text)
  }
  await sort(v, 'A2', /A → Z/)
  await order(['number', 'formula', 'text', 'text', 'nothing'])
  await v.waitShown('A4', 'a')
  await sort(v, 'A2', /Z → A/)
  await order(['text', 'text', 'formula', 'number', 'nothing'])
  await v.waitShown('A2', 'b')
  expect(v.errors).toEqual([])
})
