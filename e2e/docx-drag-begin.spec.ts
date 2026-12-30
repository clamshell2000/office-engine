/** What is dragged over begins where the button went down, also when the pointer leaves the text before anything is selected */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const open = async (body: string) => {
  const b64 = Buffer.from(await (await bareDocx(body)).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1400, height: 1000 } })
}
/** both ends of the selection: `text:offset` */
const ends = (v: Viewer) =>
  v.page.evaluate(() => {
    const s = getSelection()!
    return [[s.anchorNode!, s.anchorOffset] as const, [s.focusNode!, s.focusOffset] as const].map(([n, o]) => `${n.textContent}:${o}`)
  })
type Spot = { x: number; y: number }
/** goes there in steps of 3 px, as a hand does: over all that lies between */
const go = async (v: Viewer, a: Spot, b: Spot) => {
  const n = Math.ceil(Math.hypot(b.x - a.x, b.y - a.y) / 3)
  for (let i = 1; i <= n; i++) await v.page.mouse.move(a.x + ((b.x - a.x) * i) / n, a.y + ((b.y - a.y) * i) / n)
}

test('cells: from the empty part of one over the edges of the columns', async () => {
  const v = await open(para('top') + table([['Name', 'Room', 'Phone'], ['Ann', '12', '555']], { widths: [2000, 2000, 2000] }) + para('bottom'))
  const mid = (i: number) => v.page.locator('.de-page-inner td').nth(i).boundingBox().then((b) => ({ x: b!.x + b!.width / 2, y: b!.y + b!.height / 2 }))
  const tinted = (cells: string[]) => v.page.waitForFunction((w) => JSON.stringify([...document.querySelectorAll('td.de-cell-sel')].map((e) => e.textContent)) === w, JSON.stringify(cells))
  const [name, phone] = [await mid(0), await mid(2)]
  await v.page.mouse.move(name.x, name.y)
  await v.page.mouse.down()
  await go(v, name, phone)
  expect(await ends(v)).toEqual(['Name:4', 'Phone:5'])
  await tinted(['Name', 'Room', 'Phone'])
  // (and back: the last cell is let go of again)
  await go(v, phone, await mid(1))
  await v.page.mouse.up()
  await tinted(['Name', 'Room'])
  // the next one begins anew
  const ann = await mid(3)
  await v.page.mouse.move(ann.x, ann.y)
  await v.page.mouse.down()
  await go(v, ann, await mid(4))
  await v.page.mouse.up()
  await tinted(['Ann', '12'])
  expect(v.errors).toEqual([])
})

test('text: from the last line of a page over its margin to the next page', async () => {
  const v = await open(Array.from({ length: 90 }, (_, i) => para(`line ${i}`)).join(''))
  await v.page.mouse.move(700, 500)
  await v.page.mouse.wheel(0, 600)
  await v.page.waitForFunction(() => document.querySelectorAll('.de-page-inner')[1]?.querySelectorAll('[data-pa]').length > 1)
  await v.page.waitForTimeout(500)
  const [last, first, there] = await v.page.evaluate(() => {
    const on = (i: number) => [...document.querySelectorAll('.de-page-inner')[i].querySelectorAll('[data-pa]')]
    const at = (e: Element) => ({ text: e.textContent!, x: e.getBoundingClientRect().x + 20, y: e.getBoundingClientRect().y + 8 })
    const [one, two] = [on(0), on(1)]
    return [at(one[one.length - 1]), at(two[0]), at(two[1])]
  })
  expect(first.y - last.y).toBeGreaterThan(100)
  await v.page.mouse.move(last.x, last.y)
  await v.page.mouse.down()
  await go(v, last, there)
  // (the page may have been scrolled meanwhile: where it ends is not asked)
  await v.page.mouse.up()
  const [a, f] = await ends(v)
  expect(a.split(':')[0]).toBe(last.text)
  expect(Number(f.match(/\d+/)![0])).toBeGreaterThan(Number(last.text.slice(5)))
  expect(v.errors).toEqual([])
})
