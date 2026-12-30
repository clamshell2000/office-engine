/** a comment longer than Excel reads is refused with a message, and what was typed stays in its box (#1374) */
import { expect, test } from 'bun:test'
import type { DocComment } from '../src/core/comments'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, xlsxSheet } from './harness'

useBrowser()

const MAX = 32_767

test('a new comment, an answer and a change of 33,600 characters are refused; shortened, they are taken', async () => {
  const file = await book({ sheets: [{ name: 'S', rows: rows([['a', 1]]) }] })
  const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'x.xlsx', editable: true, onSave: true, me: 'Ann', meId: 'u1' })
  const notice = v.page.locator('.de-cm-notice')
  const refused = 'A comment holds at most 32,767 characters, and this one has 33,600: it was not saved.'
  const cards = v.page.locator('.de-cm-panel .de-cm-card[data-thread]')
  await v.clickCell('B2')
  await v.page.keyboard.press(process.platform === 'darwin' ? 'Meta+Alt+KeyM' : 'Control+Alt+KeyM')
  const draft = v.page.locator('.de-cm-draft textarea')
  await draft.fill('x'.repeat(33_600))
  await draft.press('Enter')
  await notice.getByText(refused).waitFor()
  expect(await cards.count()).toBe(0)
  expect((await draft.inputValue()).length).toBe(33_600)
  await draft.fill('x'.repeat(MAX))
  await draft.press('Enter')
  await cards.first().waitFor()
  expect(await notice.count()).toBe(0)

  // an answer to a resolved thread: it stays resolved
  await cards.first().getByRole('button', { name: 'Resolve' }).click()
  await v.page.getByText('Resolved (1)').click()
  await cards.first().click()
  const box = cards.first().locator('textarea')
  await box.fill('y'.repeat(33_600))
  await box.press('Enter')
  await notice.getByText(refused).waitFor()
  expect((await box.inputValue()).length).toBe(33_600)
  const { engine } = await xlsxSheet((await v.save()).bytes)
  const list = (await engine.call('comments.list', [])) as DocComment[]
  expect(list.map((c) => [c.text.length, !!c.done])).toEqual([[MAX, true]])
  await box.fill('Shorter')
  await box.press('Enter')
  await cards.first().getByText('Shorter').waitFor()
  expect(await notice.count()).toBe(0)

  // a change that is given up takes the message along
  await cards.first().getByRole('button', { name: 'More' }).first().click()
  await v.page.getByRole('menuitem', { name: 'Edit' }).click()
  const change = cards.first().locator('textarea').first()
  await change.fill('z'.repeat(33_600))
  await change.press('Enter')
  await notice.getByText(refused).waitFor()
  await change.press('Escape')
  await v.page.waitForFunction(() => !document.querySelector('.de-cm-notice'))
  expect(v.errors).toEqual([])
})
