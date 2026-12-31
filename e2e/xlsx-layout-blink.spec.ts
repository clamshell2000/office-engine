/** a sheet whose layout an edit changes keeps its cells on the screen while they are read again */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 22_000 + Math.floor(Math.random() * 1000)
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
    await Bun.sleep(50)
  }
  throw new Error('collab server did not start')
})
afterAll(() => server?.kill())

/** a workbook with `a1` to `c4` in A1:C4 */
const file = async () => Buffer.from(await (await book({ sheets: [{ name: 'S', rows: rows([1, 2, 3, 4].map((r) => ['a', 'b', 'c'].map((c) => c + r))) }] })).arrayBuffer())
/** the cells as each frame shows them from here on: a picture for every time one of them is elsewhere, comes or goes */
const watch = (v: Viewer) => v.page.evaluate(() => {
  const seen: string[] = ((window as unknown as { seen: string[] }).seen = [])
  let last = ''
  const look = () => {
    const cells = [...document.querySelectorAll<HTMLElement>('.de-cell')].filter((x) => x.innerText).map((x) => ({ text: x.innerText, x: Math.round(x.getBoundingClientRect().x), y: Math.round(x.getBoundingClientRect().y) }))
    cells.sort((a, b) => a.y - b.y || a.x - b.x)
    const now = JSON.stringify(cells)
    if (now !== last) seen.push(cells.map((c, i) => (i ? (c.y > cells[i - 1].y ? ' | ' : ' ') : '') + c.text).join(''))
    last = now
    requestAnimationFrame(look)
  }
  look()
})
const pictures = (v: Viewer) => v.page.evaluate(() => (window as unknown as { seen: string[] }).seen)

const bar = (label: RegExp) => (v: Viewer) => v.pick('Insert, delete or hide rows & columns', label)
const undo = (v: Viewer) => v.page.keyboard.press('ControlOrMeta+z')
const whole = 'a1 b1 c1 | a2 b2 c2 | a3 b3 c3 | a4 b4 c4'
/** the cells of row 3 or column B taken out: the rest is what stays */
const [noRow, noCol] = ['a1 b1 c1 | a2 b2 c2 | a4 b4 c4', 'a1 c1 | a2 c2 | a3 c3 | a4 c4']

/** B3 is in hand. What is done first, then what is looked at, and the pictures the cells make from before it to its end: any of the ways */
const EDITS: [string, ((v: Viewer) => Promise<void>) | null, (v: Viewer) => Promise<void>, ...string[][]][] = [
  ['a row put in', null, bar(/^Insert row above/), [whole, whole]],
  ['a column put in', null, bar(/^Insert column left/), [whole, whole]],
  ['a row deleted', null, bar(/^Delete row/), [whole, noRow]],
  ['a column deleted', null, bar(/^Delete column/), [whole, noCol]],
  ['a row hidden', null, bar(/^Hide row/), [whole, noRow]],
  ['a row put in, undone', bar(/^Insert row above/), undo, [whole, whole]],
  ['a column put in, undone', bar(/^Insert column left/), undo, [whole, whole]],
  // (what comes back is not at hand: its place may be empty for a frame or two, the rest is where it goes at once)
  ['a row deleted, undone', bar(/^Delete row/), undo, [noRow, whole], [noRow, noRow, whole]],
  ['a column deleted, undone', bar(/^Delete column/), undo, [noCol, whole], [noCol, noCol, whole]],
]

for (const [what, before, edit, ...ways] of EDITS)
  test(`${what}: the cells that stay never leave the screen`, async () => {
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${(await file()).toString('base64')}`, name: 'b.xlsx', editable: true })
    await v.waitShown('C4', 'c4')
    await v.clickCell('B3')
    if (before) {
      await before(v)
      await v.page.waitForTimeout(400)
    }
    await watch(v)
    await edit(v)
    // (the edit is on the screen, and a while later nothing has changed any more)
    await v.page.waitForFunction(([n, end]) => {
      const { seen } = window as unknown as { seen: string[] }
      return seen.length >= Number(n) && seen.at(-1) === end
    }, [ways[0].length, ways[0].at(-1)]).catch(() => {})
    await v.page.waitForTimeout(400)
    expect(ways).toContainEqual(await pictures(v))
    expect(v.errors).toEqual([])
  })

test('in a room, two put a row in at the same moment: the cells never leave the screen of either', async () => {
  const id = 'blink-' + Math.random().toString(36).slice(2, 8)
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: await file(), headers: { 'X-File-Name': 'b.xlsx' } })
  const join = (user: string) => viewer({ src: `${HTTP}/rooms/${id}/file?seq=0`, name: 'b.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true })
  const both = [await join('Ann'), await join('Bob')]
  for (const v of both) {
    await v.page.locator('.de-collab-live').waitFor({ timeout: 30_000 })
    await v.waitShown('C4', 'c4')
    await v.clickCell('B3')
    await watch(v)
  }
  await Promise.all(both.map((v) => v.pick('Insert, delete or hide rows & columns', /^Insert row above/)))
  // (what one makes is made again around what the other did meanwhile)
  for (const v of both) await v.waitShown('C6', 'c4')
  await both[0].page.waitForTimeout(300)
  for (const v of both) {
    expect([...new Set(await pictures(v))]).toEqual([whole])
    expect(v.errors).toEqual([])
  }
})
