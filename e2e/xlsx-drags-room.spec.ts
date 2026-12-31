/**
 * What is dragged in a sheet, and the tag a fill leaves, stay with their cells while a collaborator puts in and deletes
 * rows and columns (#1175): they wrote over the cells that had come to the old places.
 */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { strFromU8, unzipSync } from 'fflate'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, xlsxSheet, type Viewer } from './harness'

useBrowser()

const PORT = 25_000 + Math.floor(Math.random() * 1000)
const HTTP = `http://localhost:${PORT}`
let server: ReturnType<typeof Bun.spawn> | null = null
beforeAll(async () => {
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  for (let i = 0; i < 100; i++) {
    try {
      if ((await fetch(HTTP)).ok) return
    } catch {
      // not listening yet
    }
    await Bun.sleep(100)
  }
  throw new Error('no collaboration server')
})
afterAll(() => server?.kill())

/** Ann and Bob in a workbook whose first column is a heading, 1, 2, and a line far below; the others hold their names */
async function pair() {
  const id = `d${Math.random().toString(36).slice(2, 8)}`
  const file = await book({ sheets: [{ name: 'Data', rows: rows(Array.from({ length: 12 }, (_, r) => [r === 0 ? 'No.' : r < 3 ? r : r === 11 ? 'Total' : null, `B${r + 1}`, `C${r + 1}`, `D${r + 1}`])) }] })
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: file, headers: { 'X-File-Name': 'a.xlsx' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'a.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true })
    await v.page.locator('.de-collab-live').waitFor()
    return v
  }
  return [await join('Ann'), await join('Bob')] as const
}
const change = async (v: Viewer, ref: string, item: string) => {
  await v.clickCell(ref)
  await v.pick('Insert, delete or hide rows & columns', item)
}
const put = async (v: Viewer, ref: string, text: string) => {
  await v.clickCell(ref)
  await v.page.keyboard.type(text)
  await v.page.keyboard.press('Enter')
}
/** the cells of a column from its first row on, `-` for an empty one */
const column = async (v: Viewer, col = 'A', n = 14) => {
  const s = await xlsxSheet((await v.save()).bytes)
  return Array.from({ length: n }, (_, r) => s.cell(col + (r + 1)) || '-').join(' ')
}
const both = async (vs: readonly Viewer[], want: string, col = 'A') => {
  for (const v of vs) {
    let got = ''
    for (let i = 0; i < 60 && (got = await column(v, col)) !== want; i++) await Bun.sleep(100)
    expect(got).toBe(want)
  }
}
const middle = async (v: Viewer, what: string) => {
  const b = (await v.page.locator(what).first().boundingBox())!
  return { x: b.x + b.width / 2, y: b.y + b.height / 2 }
}
/** takes the fill handle of the selection as far as `to`, and does not let it go */
const pull = async (v: Viewer, to: string) => {
  const [h, q] = [await middle(v, '.de-fill-handle'), await v.cellPoint(to)]
  await v.page.mouse.move(h.x, h.y)
  await v.page.mouse.down()
  await v.page.mouse.move(q.x, q.y, { steps: 5 })
}
const fill = async (v: Viewer, to: string) => {
  await pull(v, to)
  await v.page.mouse.up()
  await v.page.locator('[data-fill-tag]').waitFor()
}
const copyCells = async (v: Viewer) => {
  await v.page.locator('[data-fill-tag]').click()
  await v.page.getByRole('menuitem', { name: 'Copy cells' }).or(v.page.getByRole('menuitemradio', { name: 'Copy cells' })).first().click()
}
/** the widths of the columns from the second on (or heights of the rows), as they are drawn: from edge to edge; 0 for one that is hidden */
const sizes = (v: Viewer, axis: 'col' | 'row', n = 4) =>
  v.page.evaluate(([axis, n]) => {
    const at: number[] = []
    for (let i = 0; i <= n; i++) at.push(document.querySelector(`[data-grip-${axis}="${i}"]`)?.getBoundingClientRect()[axis === 'col' ? 'x' : 'y'] ?? at[i - 1])
    return at.slice(1).map((x, i) => Math.round(x - at[i]))
  }, [axis, n] as const)
const clean = (...all: Viewer[]) => {
  for (const v of all) expect(v.errors).toEqual([])
}

test('the tag of a fill makes it again where the cells are, a row or a column put in before them', async () => {
  const [ann, bob] = await pair()
  await ann.selectRange('A2', 'A3')
  await fill(ann, 'A9')
  await both([bob], 'No. 1 2 3 4 5 6 7 8 - - Total - -')
  await change(bob, 'A1', 'Insert row above')
  await ann.waitShown('A2', 'No.')
  await change(bob, 'A1', 'Insert column left')
  await ann.waitShown('B2', 'No.')
  await copyCells(ann)
  await both([ann, bob], '- No. 1 2 1 2 1 2 1 2 - - Total -', 'B')
  await both([ann, bob], '- B1 B2 B3 B4 B5 B6 B7 B8 B9 B10 B11 B12 -', 'C')
  // one step for the reader, wherever it is by now
  await ann.page.keyboard.press('ControlOrMeta+z')
  await both([ann, bob], '- No. 1 2 - - - - - - - - Total -', 'B')
  clean(ann, bob)
})

test('the tag goes once somebody writes in the filled cells, puts a row in between or sorts them, and stays for the rest', async () => {
  const [ann, bob] = await pair()
  const tag = ann.page.locator('[data-fill-tag]')
  await ann.selectRange('A2', 'A3')
  await fill(ann, 'A9')
  await put(bob, 'C5', 'other')
  await ann.waitShown('C5', 'other')
  expect(await tag.count()).toBe(1)
  await put(bob, 'A6', 'mine')
  await ann.waitShown('A6', 'mine')
  await tag.waitFor({ state: 'detached' })
  await ann.selectRange('B2', 'B3')
  await fill(ann, 'B9')
  await change(bob, 'A5', 'Insert row above')
  await ann.waitShown('A7', 'mine')
  await tag.waitFor({ state: 'detached' })
  clean(ann, bob)
})

test('a fill being dragged is made of the cells it began on', async () => {
  const [ann, bob] = await pair()
  await ann.selectRange('A2', 'A3')
  await pull(ann, 'A9')
  await change(bob, 'A1', 'Insert row above')
  await ann.waitShown('A2', 'No.')
  // (let go without another move: it reaches the cell it had come to)
  await ann.page.mouse.up()
  await both([ann, bob], '- No. 1 2 3 4 5 6 7 8 - - Total -')
  clean(ann, bob)
})

test('a fill dragged on after the change reaches the cell under the pointer', async () => {
  const [ann, bob] = await pair()
  await ann.selectRange('A2', 'A3')
  await pull(ann, 'A9')
  await change(bob, 'A1', 'Insert row above')
  await ann.waitShown('A2', 'No.')
  await change(bob, 'A1', 'Insert column left')
  await ann.waitShown('B2', 'No.')
  const q = await ann.cellPoint('B7')
  await ann.page.mouse.move(q.x, q.y, { steps: 3 })
  await ann.page.mouse.up()
  await both([ann, bob], '- No. 1 2 3 4 5 - - - - - Total -', 'B')
  clean(ann, bob)
})

test('a fill being dragged from cells that are deleted fills nothing', async () => {
  const [ann, bob] = await pair()
  await ann.clickCell('A3')
  await pull(ann, 'A8')
  await change(bob, 'A3', 'Delete row(s)')
  await ann.waitShown('B3', 'B4')
  await ann.page.locator('.de-fill-preview').waitFor({ state: 'detached' })
  await ann.page.mouse.up()
  await both([ann, bob], 'No. 1 - - - - - - - - Total - - -')
  clean(ann, bob)
})

test('a fill being dragged past rows that are deleted is as far as those before them', async () => {
  const [ann, bob] = await pair()
  await ann.selectRange('A2', 'A3')
  await pull(ann, 'A9')
  await change(bob, 'A9', 'Delete row(s)')
  await ann.waitShown('B9', 'B10')
  expect(await ann.page.locator('.de-fill-preview').count()).toBe(1)
  await ann.page.mouse.up()
  await both([ann, bob], 'No. 1 2 3 4 5 6 7 - - Total - - -')
  clean(ann, bob)
})

test('a fill being dragged while its rows are sorted reaches no cells it was not dragged over', async () => {
  const [ann, bob] = await pair()
  // (the last of a list, dragged on past its end: sorted, that one is the first)
  await ann.clickCell('B12')
  await pull(ann, 'B14')
  await bob.selectRange('B2', 'B12')
  await bob.pick('Sort', 'Sort range Z → A')
  await ann.waitShown('B2', 'B9')
  await ann.page.mouse.up()
  // (Z → A as text: B9 … B2, B12, B11, B10; the cell the drag began on holds the last by now)
  await both([ann, bob], 'B1 B9 B8 B7 B6 B5 B4 B3 B2 B12 B11 B10 B11 B12', 'B')
  clean(ann, bob)
})

test('cells cut away while a fill is dragged: from them nothing is filled, and the end of a fill does not go with them', async () => {
  const [ann, bob] = await pair()
  const cut = async (from: string, to: string) => {
    await bob.clickCell(from)
    await bob.page.keyboard.press('ControlOrMeta+x')
    await bob.clickCell(to)
    await bob.page.keyboard.press('ControlOrMeta+v')
  }
  await ann.clickCell('A3')
  await pull(ann, 'A5')
  await cut('A3', 'C3')
  await ann.waitShown('C3', '2')
  await ann.page.locator('.de-fill-preview').waitFor({ state: 'detached' })
  await ann.page.mouse.up()
  await ann.clickCell('B3')
  await pull(ann, 'B5')
  await cut('B5', 'B14')
  await ann.waitShown('B14', 'B5')
  await ann.page.mouse.up()
  await both([ann, bob], 'B1 B2 B3 B4 B5 B6 B7 B8 B9 B10 B11 B12 - B5', 'B')
  await both([ann, bob], 'C1 C2 2 C4 C5 C6 C7 C8 C9 C10 C11 C12 - -', 'C')
  await both([ann, bob], 'No. 1 - - - - - - - - - Total - -')
  clean(ann, bob)
})

test('the keyboard is with the cells again when the tag it was on is taken away', async () => {
  const [ann, bob] = await pair()
  await ann.selectRange('A2', 'A3')
  await fill(ann, 'A9')
  await copyCells(ann)
  await both([ann, bob], 'No. 1 2 1 2 1 2 1 2 - - Total - -')
  await put(bob, 'A6', 'mine')
  await ann.waitShown('A6', 'mine')
  await ann.page.locator('[data-fill-tag]').waitFor({ state: 'detached' })
  await ann.page.keyboard.press('ControlOrMeta+z')
  await both([ann, bob], 'No. 1 2 - - mine - - - - - Total - -')
  // and with its menu open
  await ann.selectRange('B2', 'B3')
  await fill(ann, 'B5')
  await ann.page.locator('[data-fill-tag]').focus()
  await ann.page.keyboard.press('Enter')
  await ann.page.locator('.de-ctx').waitFor()
  await put(bob, 'B4', 'theirs')
  await ann.page.locator('.de-ctx').waitFor({ state: 'detached' })
  await ann.page.keyboard.press('ControlOrMeta+Home')
  await ann.page.keyboard.type('Nr.')
  await ann.page.keyboard.press('Enter')
  await both([ann, bob], 'Nr. 1 2 - - mine - - - - - Total - -')
  // one's own undo from the tag, twice
  await ann.selectRange('C2', 'C3')
  await fill(ann, 'C5')
  await copyCells(ann)
  await both([bob], 'C1 C2 C3 C2 C3 C6 C7 C8 C9 C10 C11 C12 - -', 'C')
  await ann.page.keyboard.press('ControlOrMeta+z')
  await both([bob], 'C1 C2 C3 C4 C5 C6 C7 C8 C9 C10 C11 C12 - -', 'C')
  await ann.page.keyboard.press('ControlOrMeta+z')
  await both([ann, bob], 'No. 1 2 - - mine - - - - - Total - -')
  clean(ann, bob)
})

test('an edge dragged to the very width a text file was given for its column', async () => {
  const v = await viewer({ src: 'gen/a.csv', name: 'a.csv', editable: true }, { setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: 'name,x\nInternational Business WWWWWWWW,1\nb,2\n', contentType: 'text/csv' })) })
  await v.waitShown('A1', 'name')
  await v.page.waitForTimeout(300)
  const g = await middle(v, '[data-grip-col="0"]')
  await v.page.mouse.move(g.x, g.y)
  await v.page.mouse.down()
  // (whatever that is with the fonts of this machine: every width on the way)
  for (let by = 1; by < 90; by++) await v.page.mouse.move(g.x - by, g.y)
  await v.page.waitForTimeout(200)
  await v.page.mouse.up()
  expect(Math.round((await middle(v, '[data-grip-col="0"]')).x)).toBe(Math.round(g.x - 89))
  clean(v)
})

test('the edge being dragged is that of its column or row, with the size it was given', async () => {
  const [ann, bob] = await pair()
  const drag = async (axis: 'col' | 'row', i: number, by: number) => {
    const g = await middle(ann, `[data-grip-${axis}="${i}"]`)
    await ann.page.mouse.move(g.x, g.y)
    await ann.page.mouse.down()
    await ann.page.mouse.move(g.x + (axis === 'col' ? by : 0), g.y + (axis === 'row' ? by : 0), { steps: 4 })
  }
  const wait = async (v: Viewer, axis: 'col' | 'row', want: number[]) => {
    let got: number[] = []
    for (let i = 0; i < 50 && String((got = await sizes(v, axis, want.length))) !== String(want); i++) await Bun.sleep(100)
    expect(got).toEqual(want)
  }
  const [w] = await sizes(ann, 'col')
  const [h] = await sizes(ann, 'row')
  await drag('col', 1, 60)
  await change(bob, 'A1', 'Insert column left')
  await ann.waitShown('C2', 'B2')
  await wait(ann, 'col', [w, w + 60, w, w])
  await ann.page.mouse.up()
  for (const v of [ann, bob]) await wait(v, 'col', [w, w + 60, w, w])
  await drag('row', 2, 30)
  await change(bob, 'A1', 'Insert row above')
  await ann.waitShown('C3', 'B2')
  await ann.page.mouse.up()
  for (const v of [ann, bob]) await wait(v, 'row', [h, h, h + 30, h])
  // its column deleted: no other gets the width
  await drag('col', 3, 40)
  await change(bob, 'D1', 'Delete column(s)')
  await ann.waitShown('D3', 'D2')
  await ann.page.mouse.up()
  await put(bob, 'F1', 'x')
  await ann.waitShown('F1', 'x')
  for (const v of [ann, bob]) await wait(v, 'col', [w, w + 60, w, w])
  // its column hidden: it stays so
  await drag('col', 3, 40)
  await change(bob, 'D1', 'Hide column(s)')
  await wait(ann, 'col', [w, w + 60, 0, w])
  await ann.page.mouse.up()
  await put(bob, 'F2', 'y')
  await ann.waitShown('F2', 'y')
  for (const v of [ann, bob]) await wait(v, 'col', [w, w + 60, 0, w])
  await bob.page.keyboard.press('ControlOrMeta+z')
  await bob.page.keyboard.press('ControlOrMeta+z')
  await wait(ann, 'col', [w, w + 60, w, w])
  expect(strFromU8(unzipSync(new Uint8Array((await ann.save()).bytes))['xl/worksheets/sheet1.xml']).match(/<col /g)?.length).toBe(1)
  clean(ann, bob)
})

test('an edge let go of the moment its column is hidden by somebody else: the column stays hidden', async () => {
  const [ann, bob] = await pair()
  const [w] = await sizes(ann, 'col')
  const g = await middle(ann, '[data-grip-col="3"]')
  await ann.page.mouse.move(g.x, g.y)
  await ann.page.mouse.down()
  await ann.page.mouse.move(g.x + 40, g.y, { steps: 4 })
  // (as soon as the page has it, before anything else runs)
  await ann.page.evaluate(() => {
    const grip = () => document.querySelector('[data-grip-col="3"]')?.getBoundingClientRect().x
    const was = grip()
    const seen = new MutationObserver(() => {
      if (grip() === was) return
      seen.disconnect()
      window.dispatchEvent(new MouseEvent('mouseup'))
    })
    seen.observe(document.querySelector('[data-grip-col="3"]')!.parentElement!, { subtree: true, childList: true, attributes: true })
  })
  await change(bob, 'D1', 'Hide column(s)')
  await put(bob, 'F2', 'y')
  await ann.waitShown('F2', 'y')
  await ann.page.mouse.up()
  await put(ann, 'F3', 'z')
  await bob.waitShown('F3', 'z')
  for (const v of [ann, bob]) expect(await sizes(v, 'col')).toEqual([w, w, 0, w])
  clean(ann, bob)
})
