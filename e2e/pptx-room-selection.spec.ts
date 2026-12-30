/** What a person has selected in a text box stays on it while another adds a line right above, and Delete takes that alone (#1457) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const PORT = 18_000 + Math.floor(Math.random() * 1000)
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

const LINES = ['First paragraph', 'Second paragraph', 'Third paragraph']

/** the sample's first slide with one text box of these lines, or a table of one cell with them */
function deck(cell: boolean) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  const text = `<a:bodyPr/><a:lstStyle/>${LINES.map((l) => `<a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${l}</a:t></a:r></a:p>`).join('')}`
  const at = '<a:off x="914400" y="914400"/><a:ext cx="6000000" cy="2400000"/>'
  const box = cell
    ? `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>${at}</p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="6000000"/></a:tblGrid><a:tr h="2400000"><a:tc><a:txBody>${text}</a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
    : `<p:sp><p:nvSpPr><p:cNvPr id="2" name="T"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm>${at}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody>${text}</p:txBody></p:sp>`
  z['ppt/slides/slide1.xml'] = strToU8(`${xml.slice(0, xml.indexOf('<p:grpSpPr'))}<p:grpSpPr/>${box}${xml.slice(xml.indexOf('</p:spTree>'))}`)
  return new Uint8Array(zipSync(z))
}

/** the fingerprints of its document each copy told the hub, by the state of the room they are of */
const told = new WeakMap<Viewer, Map<number, string>>()

/** Ann and Bob in one room, both with the text open; `lag`: how far away the hub is (ms, each way) */
async function pair(cell = false, lag = 0) {
  const id = `s${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: deck(cell), headers: { 'X-File-Name': 'a.pptx' } })
  const join = async (user: string) => {
    const digests = new Map<number, string>()
    const v = await viewer(
      { src: `${HTTP}/rooms/${id}/file?base=0`, name: 'a.pptx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true },
      {
        setup: (v) =>
          v.page.routeWebSocket(/\/collab/, (ws) => {
            const to = ws.connectToServer()
            // (in order, each `lag` ms after it was sent)
            const delayed = (send: (m: string | Buffer) => void) => {
              let chain = Promise.resolve()
              return (m: string | Buffer) => {
                const at = Date.now() + lag
                chain = chain.then(() => Bun.sleep(Math.max(0, at - Date.now()))).then(() => send(m))
              }
            }
            const up = delayed((m) => to.send(m))
            ws.onMessage((m) => {
              const said = JSON.parse(String(m)) as { t: string; seq: number; d: string }
              if (said.t === 'digest') digests.set(said.seq, said.d)
              up(m)
            })
            to.onMessage(delayed((m) => ws.send(m)))
          }),
      },
    )
    told.set(v, digests)
    await v.page.locator('.de-collab-live').waitFor()
    await v.page.locator('.de-slide-frame[data-slide="1"]').getByText(LINES[0]).click()
    await v.page.locator('.de-txt-edit').waitFor()
    return v
  }
  return [await join('Ann'), await join('Bob')] as const
}
const lines = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-txt-edit [data-pa]')].map((e) => e.innerText.replace(/[\u200b\n]/g, '')))
const selected = (v: Viewer) => v.page.evaluate(() => getSelection()!.toString().trim())
const until = async (what: () => Promise<unknown>, want: unknown) => {
  for (let i = 0; i < 80 && JSON.stringify(await what()) !== JSON.stringify(want); i++) await Bun.sleep(100)
  expect(await what()).toEqual(want)
}
/** the two documents are the same, by what the copies themselves told of the last state of the room; no errors */
async function alike(a: Viewer, b: Viewer) {
  const last = (v: Viewer) => [...told.get(v)!].at(-1)
  for (let i = 0; i < 100 && !(last(a) && last(a)?.[0] === last(b)?.[0]); i++) await Bun.sleep(100)
  expect(last(a)).toBeDefined()
  expect(last(b)).toEqual(last(a)!)
  for (const v of [a, b]) {
    expect(await v.page.locator('.de-collab-live').count()).toBe(1)
    expect(v.errors).toEqual([])
  }
}
/** the caret of `v` at one end of line `n` */
async function caret(v: Viewer, n: number, end: boolean) {
  await v.page.locator(`.de-txt-edit [data-pa="${n}"]`).click()
  await v.page.keyboard.press(process.platform === 'darwin' ? `Meta+Arrow${end ? 'Right' : 'Left'}` : end ? 'End' : 'Home')
}

for (const cell of [false, true])
  test(`a line added right above what is selected ${cell ? 'in a table cell' : 'in a text box'}: Delete leaves it`, async () => {
    const [ann, bob] = await pair(cell)
    await ann.page.locator('.de-txt-edit [data-pa="1"]').click({ clickCount: 3, position: { x: 20, y: 8 } })
    await until(() => selected(ann), LINES[1])
    await caret(bob, 0, true)
    await bob.page.keyboard.press('Enter')
    await bob.page.keyboard.type('above')
    await until(() => lines(ann), [LINES[0], 'above', ...LINES.slice(1)])
    await until(() => selected(ann), LINES[1])
    await ann.page.keyboard.press('Delete')
    for (const v of [ann, bob]) await until(async () => (await lines(v)).filter(Boolean), [LINES[0], 'above', LINES[2]])
    // (what is typed next goes where it was: three clicks take the line with its end)
    await ann.page.keyboard.type('new')
    for (const v of [ann, bob]) await until(() => lines(v), [LINES[0], 'above', `new${LINES[2]}`])
    await alike(ann, bob)
  }, 60_000)

test('a caret at the start of a line stays in it when a line is added above', async () => {
  const [ann, bob] = await pair()
  await caret(ann, 1, false)
  await caret(bob, 0, true)
  await bob.page.keyboard.press('Enter')
  await bob.page.keyboard.type('above')
  await until(() => lines(ann), [LINES[0], 'above', ...LINES.slice(1)])
  await ann.page.keyboard.type('My ')
  for (const v of [ann, bob]) await until(() => lines(v), [LINES[0], 'above', `My ${LINES[1]}`, LINES[2]])
  await alike(ann, bob)
}, 60_000)

test('the hub 100 ms away: the line comes, stays unselected, and Delete leaves it', async () => {
  const [ann, bob] = await pair(false, 100)
  await ann.page.locator('.de-txt-edit [data-pa="1"]').click({ clickCount: 3, position: { x: 20, y: 8 } })
  await caret(bob, 0, true)
  await bob.page.keyboard.press('Enter')
  await bob.page.keyboard.type('above', { delay: 60 })
  await until(() => lines(ann), [LINES[0], 'above', ...LINES.slice(1)])
  await ann.page.keyboard.press('Delete')
  for (const v of [ann, bob]) await until(() => lines(v), [LINES[0], 'above', LINES[2]])
  await alike(ann, bob)
}, 60_000)
