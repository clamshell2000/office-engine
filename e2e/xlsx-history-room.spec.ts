/** What is typed behind an Undo that waits for the room is not held back with it (#1157) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { book } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const PORT = 19_000 + Math.floor(Math.random() * 1000)
const HTTP = `http://localhost:${PORT}`
const MODK = process.platform === 'darwin' ? 'Meta' : 'Control'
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

test('with the room gone, what follows the Undo of an inserted row is entered, and a save ends', async () => {
  const blob = await book({ sheets: [{ name: 'S', rows: '<row r="1"><c r="A1"><v>1</v></c></row><row r="2"><c r="A2"><v>2</v></c></row>' }] })
  const id = 'vh-' + Math.random().toString(36).slice(2, 8)
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: Buffer.from(await blob.arrayBuffer()), headers: { 'X-File-Name': 'r.xlsx' } })
  const { snapshot } = (await (await fetch(`${HTTP}/rooms/${id}`)).json()) as { snapshot: number }
  const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=${snapshot}`, name: 'r.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user: 'Ann', me: 'Ann', base: snapshot, editable: true, onSave: true })
  await v.page.locator('.de-collab-live').waitFor({ timeout: 20_000 })
  await v.clickCell('A2')
  await v.pick('Insert, delete or hide rows & columns', /Insert row above/)
  await v.waitShown('A3', '2')
  server!.kill()
  await v.page.locator('.de-collab-live').waitFor({ state: 'detached', timeout: 20_000 })
  await v.clickCell('C1')
  await v.page.keyboard.press(`${MODK}+z`)
  await v.page.keyboard.type('typed offline')
  await v.page.keyboard.press('Enter')
  await v.waitShown('C1', 'typed offline')
  await v.page.keyboard.press('Escape')
  await v.clickCell('B1')
  await v.page.keyboard.type('more')
  await v.page.keyboard.press('Enter')
  await v.waitShown('B1', 'more')
  await v.save()
  expect(v.errors.filter((e) => !String(e).includes('WebSocket'))).toEqual([])
}, 90_000)
