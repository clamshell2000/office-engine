/**
 * In a room, the caret of a person stays at its text when somebody else joins or splits the paragraph (#430), and stays
 * where they put it while a change of somebody else comes in (in a slide's text box too)
 */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { bareDocx, para } from '../test/docx-builder'
import { SAMPLES, docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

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
    await Bun.sleep(100)
  }
  throw new Error('no collaboration server')
})
afterAll(() => server?.kill())

/**
 * A page that can keep React's next draw waiting (`window.held`), as a busy browser does for a few ms: what the reader
 * does in that time is then done on purpose. `window.heard` counts the changes of others that have arrived.
 * `window.cut()` loses the room's server until `window.cut(false)`.
 */
const holdable = (v: Viewer) =>
  v.page.addInitScript(() => {
    const w = window as unknown as { held?: (() => void)[]; heard: number; cut: (off?: boolean) => void }
    w.heard = 0
    const rooms: WebSocket[] = []
    let off = false
    w.cut = (cut = true) => {
      off = cut
      if (cut) for (const s of rooms.splice(0)) s.close()
    }
    const Channel = window.MessageChannel
    // (React posts a task of its own to draw what was changed outside an event)
    window.MessageChannel = class extends Channel {
      constructor() {
        super()
        const post = this.port2.postMessage.bind(this.port2) as (m: unknown) => void
        this.port2.postMessage = (m: unknown) => void (w.held ? w.held.push(() => post(m)) : post(m))
      }
    }
    const Socket = window.WebSocket
    window.WebSocket = class extends Socket {
      constructor(url: string | URL, protocols?: string | string[]) {
        // (a port nothing listens on; the dev server's own socket is left alone)
        const room = String(url).includes('/collab')
        super(room && off ? 'ws://localhost:9/' : url, protocols)
        if (room) rooms.push(this)
        this.addEventListener('message', (e) => {
          if (String(e.data).startsWith('{"t":"batch"')) w.heard++
          // (another's caret, sent a moment after their change, would draw it all: not while the draw is held)
          else if (w.held && String(e.data).startsWith('{"t":"presence"')) e.stopImmediatePropagation()
        })
      }
    }
  })
const hold = (v: Viewer) => v.page.evaluate(() => void ((window as unknown as { held: unknown[] }).held = []))
const release = (v: Viewer) =>
  v.page.evaluate(() => {
    const w = window as unknown as { held?: (() => void)[] }
    const held = w.held ?? []
    w.held = undefined
    for (const go of held) go()
  })
/** `act`, and `at` has the change it makes, with the time to take it in */
async function arrives(at: Viewer, act: () => Promise<unknown>) {
  const heard = () => at.page.evaluate(() => (window as unknown as { heard: number }).heard)
  const was = await heard()
  await act()
  await at.page.waitForFunction((n) => (window as unknown as { heard: number }).heard > n, was)
  await at.page.waitForTimeout(300)
}
/** where the page shows character `o` of the paragraph that begins with `text` now */
const place = (v: Viewer, text: string, o: number) =>
  v.page.evaluate(
    ([t, n]) => {
      const p = [...document.querySelectorAll('.de-pages [data-pa]')].find((e) => e.textContent!.startsWith(t as string))!
      const node = document.createTreeWalker(p, NodeFilter.SHOW_TEXT).nextNode()!
      const r = document.createRange()
      r.setStart(node, n as number)
      r.setEnd(node, (n as number) + 1)
      const box = r.getClientRects()[0]!
      return { x: box.left + 1, y: box.top + box.height / 2 }
    },
    [text, o] as const,
  )
/** a click before that character */
async function click(v: Viewer, text: string, o: number) {
  const at = await place(v, text, o)
  await v.page.mouse.click(at.x, at.y)
}

/** Ann and Bob in a room with a document of these paragraphs */
async function pair(...texts: string[]) {
  const id = `c${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: await bareDocx(texts.map((t) => para(t)).join('')), headers: { 'X-File-Name': 'a.docx' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'a.docx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true, onSave: true }, { setup: holdable })
    await v.page.locator('.de-collab-live').waitFor()
    return v
  }
  return [await join('Ann'), await join('Bob')] as const
}
const lines = (v: Viewer) => v.page.evaluate(() => [...document.querySelectorAll('.de-pages [data-pa]')].map((e) => e.textContent!.replace(/\u200b|\ufeff/g, '')))
const shows = (v: Viewer, want: string[]) =>
  v.page
    .waitForFunction((w) => JSON.stringify([...document.querySelectorAll('.de-pages [data-pa]')].map((e) => e.textContent!.replace(/\u200b|\ufeff/g, ''))) === w, JSON.stringify(want), { timeout: 8000 })
    .catch(async () => expect(await lines(v)).toEqual(want))

async function both(vs: readonly Viewer[], want: string[]) {
  for (const v of vs) {
    await shows(v, want)
    expect((await docxParas((await v.save()).bytes)).map(paraText)).toEqual(want)
    expect(v.errors).toEqual([])
  }
}

test('the paragraph is joined to the one before: what is typed next stands where the caret was', async () => {
  const [ann, bob] = await pair('Alpha one', 'Beta two')
  await bob.selectText('Beta', 'end')
  await ann.selectText('Beta', 'start')
  await ann.page.keyboard.press('Backspace')
  await shows(bob, ['Alpha oneBeta two'])
  await bob.page.keyboard.type('QQQ')
  await both([ann, bob], ['Alpha oneBetaQQQ two'])
})

test('the paragraph is split before the caret, and typing goes on through it', async () => {
  const [ann, bob] = await pair('HelloWorld')
  await bob.selectText('Wor', 'end')
  await ann.selectText('Hello', 'end')
  const typing = bob.page.keyboard.type('0123456789', { delay: 40 })
  await ann.page.waitForFunction(() => /Wor\d\d/.test(document.querySelector('.de-pages')!.textContent!))
  await ann.page.keyboard.press('Enter')
  await typing
  await both([ann, bob], ['Hello', 'Wor0123456789ld'])
})

test('a caret put elsewhere as another’s change comes in stays there', async () => {
  const [ann, bob] = await pair('Alpha one', 'Beta two', 'Gamma three')
  await bob.selectText('Gamma', 'end')
  await ann.selectText('Gamma', 'start')
  await hold(bob)
  await arrives(bob, () => ann.page.keyboard.type('X'))
  // (by a script, with no press and no key: nothing tells React to draw first)
  await bob.selectText('Beta', 'end')
  await release(bob)
  await bob.page.keyboard.type('QQQ')
  await both([ann, bob], ['Alpha one', 'BetaQQQ two', 'XGamma three'])
})

test('an arrow key as another’s change comes in moves the caret for good', async () => {
  const [ann, bob] = await pair('Alpha one', 'Beta two')
  await bob.selectText('Beta two', 'end')
  await ann.selectText('Alpha', 'start')
  await hold(bob)
  await arrives(bob, () => ann.page.keyboard.type('X'))
  await bob.page.keyboard.press('ArrowLeft')
  await release(bob)
  await bob.page.keyboard.type('Q')
  await both([ann, bob], ['XAlpha one', 'Beta twQo'])
})

test('a paragraph put in above as the reader clicks: what is typed goes into the paragraph clicked', async () => {
  const [ann, bob] = await pair('Alpha one', 'Beta two', 'Gamma three')
  await ann.selectText('Alpha one', 'end')
  await hold(bob)
  await arrives(bob, () => ann.page.keyboard.press('Enter'))
  await click(bob, 'Beta', 3)
  await bob.page.keyboard.type('QQQ')
  await release(bob)
  await both([ann, bob], ['Alpha one', '', 'BetQQQa two', 'Gamma three'])
})

test('a selection being made with the mouse goes on from where it began as another types', async () => {
  const [ann, bob] = await pair('Alpha one', 'Beta two and three', 'Gamma')
  // (elsewhere, then in the paragraph being selected, whose text is drawn anew)
  for (const [at, want] of [['Gamma', 'BetQ three'], ['Q three', 'BZree']] as const) {
    await ann.selectText(at, 'end')
    const [from, to] = [await place(bob, 'Be', at === 'Gamma' ? 3 : 1), await place(bob, 'Be', at === 'Gamma' ? 12 : 7)]
    await bob.page.mouse.move(from.x, from.y)
    await bob.page.mouse.down()
    for (const x of [from.x + 20, to.x]) {
      await arrives(bob, () => ann.page.keyboard.type('!'))
      await bob.page.mouse.move(x, to.y, { steps: 3 })
    }
    await arrives(bob, () => ann.page.keyboard.type('!'))
    await bob.page.mouse.up()
    await bob.page.keyboard.type(at === 'Gamma' ? 'Q' : 'Z')
    await both([ann, bob], at === 'Gamma' ? ['Alpha one', want, 'Gamma!!!'] : ['Alpha one', `${want}!!!`, 'Gamma!!!'])
  }
})

test('a copy that comes back takes in several changes: the caret stays at its text', async () => {
  const [ann, bob] = await pair('Alpha one', 'Beta two', 'Gamma three')
  await bob.selectText('Gamma three', 'end')
  const cut = (off: boolean) => bob.page.evaluate((o) => (window as unknown as { cut: (o: boolean) => void }).cut(o), off)
  await cut(true)
  await ann.selectText('Alpha one', 'end')
  // (one after the other, each a change of its own in the room's log)
  for (const key of ['Enter', 'X', 'Y']) {
    await ann.page.keyboard.press(key)
    await ann.page.waitForTimeout(100)
  }
  await cut(false)
  await bob.page.waitForFunction(() => document.querySelector('.de-pages')!.textContent!.includes('XY'), null, { timeout: 15_000 })
  await bob.page.keyboard.type('QQQ')
  const want = ['Alpha one', 'XY', 'Beta two', 'Gamma threeQQQ']
  // (the lost connection is logged by the browser)
  bob.errors.splice(0, bob.errors.length, ...bob.errors.filter((e) => !e.includes('ws://localhost:9/')))
  await both([ann, bob], want)
})

test('an arrow key in a slide’s text box as another’s change comes in moves the caret for good', async () => {
  const id = `p${Math.random().toString(36).slice(2, 8)}`
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: readFileSync(`${SAMPLES}/sample.pptx`), headers: { 'X-File-Name': 'sample.pptx' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'a.pptx', collab: `ws://localhost:${PORT}/collab`, room: id, user, editable: true }, { setup: holdable })
    await v.page.locator('.de-collab-live').waitFor()
    await v.page.locator('.de-slide-frame[data-slide="1"] [data-sid]').filter({ hasText: /\w/ }).first().click()
    await v.page.locator('.de-txt-edit').waitFor()
    return v
  }
  const [ann, bob] = [await join('Ann'), await join('Bob')]
  const box = (v: Viewer) => v.page.locator('.de-txt-edit').innerText()
  const text = await box(bob)
  await bob.page.keyboard.press('End')
  await ann.page.keyboard.press('Home')
  await hold(bob)
  await arrives(bob, () => ann.page.keyboard.type('X'))
  await bob.page.keyboard.press('ArrowLeft')
  await release(bob)
  await bob.page.keyboard.type('Q')
  const want = `X${text.slice(0, -1)}Q${text.slice(-1)}`
  for (const v of [ann, bob]) {
    await v.page.waitForFunction((w) => document.querySelector<HTMLElement>('.de-txt-edit')?.innerText === w, want, { timeout: 8000 }).catch(async () => expect(await box(v)).toBe(want))
    expect(v.errors).toEqual([])
  }
})
