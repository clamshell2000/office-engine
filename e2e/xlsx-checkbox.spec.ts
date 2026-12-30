/** Checkboxes of cells: drawn, turned by Space and by a click, on the web page (#1282) */
import { expect, test } from 'bun:test'
import { book } from '../test/xlsx-builder'
import { checks } from '../test/xlsx-checkbox-book'
import { useBrowser, viewer } from './harness'

useBrowser()

const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'

test('boxes are drawn, Space turns those of the selection, a click one, and Undo takes it back', async () => {
  const file = await book(checks())
  const v = await viewer({ src: `data:${CT}.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'checks.xlsx', editable: true })
  const cell = (ref: string) => v.page.locator(`[role="gridcell"][aria-rowindex="${Number(ref.slice(1)) + 1}"][aria-colindex="${ref.charCodeAt(0) - 63}"]`).first()
  const box = (ref: string) => cell(ref).getByRole('checkbox')
  const state = async () => {
    const out: (string | null)[] = []
    for (const ref of ['B2', 'B3', 'B4', 'B5', 'B6', 'B8']) out.push((await box(ref).count()) ? await box(ref).getAttribute('aria-checked') : await cell(ref).innerText())
    return out
  }
  const until = async (want: (string | null)[]) => {
    for (let i = 0; i < 100 && JSON.stringify(await state()) !== JSON.stringify(want); i++) await v.page.waitForTimeout(50)
    expect(await state()).toEqual(want)
  }
  await box('B2').waitFor()
  await until(['true', 'false', 'true', 'false', 'n/a', 'false'])
  // B2..B4: one is ticked, so all are unticked first; then all ticked, and the formula's box follows B3
  await cell('A2').click()
  await v.page.keyboard.press('ArrowRight')
  await v.page.keyboard.press('Shift+ArrowDown')
  await v.page.keyboard.press('Shift+ArrowDown')
  await v.page.keyboard.press('Space')
  await until(['false', 'false', 'false', 'false', 'n/a', 'false'])
  await v.page.keyboard.press('Space')
  await until(['true', 'true', 'true', 'true', 'n/a', 'false'])
  await v.page.keyboard.press('ControlOrMeta+z')
  await until(['false', 'false', 'false', 'false', 'n/a', 'false'])
  // a click on the box turns that one; beside the box it only selects
  await box('B3').click()
  await until(['false', 'true', 'false', 'true', 'n/a', 'false'])
  await cell('B4').click({ position: { x: 3, y: 3 } })
  await box('B8').click()
  await until(['false', 'true', 'false', 'true', 'n/a', 'true'])
  // Space on a box's neighbour types as ever
  await cell('A8').click()
  await v.page.keyboard.press('Space')
  await v.page.keyboard.press('Escape')
  await until(['false', 'true', 'false', 'true', 'n/a', 'true'])

  const { text } = await v.downloadAs('Web page (current sheet)')
  const page = await v.page.context().newPage()
  await page.setContent(text)
  expect(await page.getByRole('checkbox').evaluateAll((all) => all.map((x) => x.getAttribute('aria-checked')))).toEqual(['false', 'true', 'false', 'true', 'true'])
  await page.close()
})
