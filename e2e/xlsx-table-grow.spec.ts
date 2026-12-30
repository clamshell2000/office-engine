/** A table grows as it is typed beside, and Tab in its last cell adds a row (#417). */
import { afterAll, beforeAll, describe, expect, test } from 'bun:test'
import type { WebSocketRoute } from 'playwright-core'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, xlsxSheet, fromB64, type Viewer } from './harness'

useBrowser()

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'

async function open(below: (string | number)[] = [], tail = '', params: Record<string, boolean> = {}, beside?: string) {
  const blob = await book({
    sheets: [{ name: 'Data', rows: rows([['Item', 'Qty', null, { f: 'SUM(List[Qty])' }], ['Pen', 2], ['Ink', 3], ['Pad', 4, ...(beside ? [beside] : [])], ...(below.length ? [below] : [])]), tail: tail + '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="List" displayName="List" ref="A1:B4"><autoFilter ref="A1:B4"/><tableColumns count="2"><tableColumn id="1" name="Item"/><tableColumn id="2" name="Qty"/></tableColumns></table>`,
    },
  })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'list.xlsx', editable: true, ...params })
}

/** from now on the worker hears what is sent to it `ms` later, in order: a row is long in coming */
const slowWorker = (v: Viewer, ms: number) =>
  v.page.evaluate((ms) => {
    const post = Worker.prototype.postMessage
    let chain = Promise.resolve()
    Worker.prototype.postMessage = function (this: Worker, message: unknown, transfer?: unknown) {
      const at = Date.now() + ms
      chain = chain.then(async () => {
        await new Promise((r) => setTimeout(r, Math.max(0, at - Date.now())))
        post.call(this, message, transfer as StructuredSerializeOptions)
      })
    } as typeof post
  }, ms)
/** whether leaving the page now would be asked about */
const asksToStay = (v: Viewer) => v.page.evaluate(() => !window.dispatchEvent(new Event('beforeunload', { cancelable: true })))
/** the note of what was not entered */
const noted = async (v: Viewer) => (await v.page.locator('.de-toast', { hasText: 'Not entered' }).first().innerText()).trim()
const editor = (v: Viewer) => v.page.evaluate(() => document.querySelector<HTMLTextAreaElement>('textarea.de-cell-edit')?.value ?? null)
/** another file dropped on the grid: the document is to be replaced */
const dropAnother = (v: Viewer) =>
  v.page.evaluate(() => {
    const data = new DataTransfer()
    data.items.add(new File(['a,b'], 'other.csv', { type: 'text/csv' }))
    const grid = document.querySelector('.de-grid')!
    const b = grid.getBoundingClientRect()
    const at = { bubbles: true, cancelable: true, composed: true, clientX: b.x + 60, clientY: b.y + 60, dataTransfer: data }
    for (const type of ['dragover', 'drop']) grid.dispatchEvent(new DragEvent(type, at))
  })

/** the address the name box shows once it is `ref` */
const selected = (v: Viewer, ref: string) => v.page.locator(`.de-fx[data-shown="${ref}"]`).waitFor()

describe('xlsx: tables that grow', () => {
  test('a row typed under the table is in its sum; Undo takes the growth, then the typing', async () => {
    const v = await open()
    await v.typeCell('B5', '5')
    await v.waitShown('D1', '14')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.waitShown('D1', '9')
    expect(await v.shown('B5')).toBe('5')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.waitShown('B5', '')
    expect(v.errors).toEqual([])
  })

  test('Tab in the last cell adds a row and goes to its first cell, from the grid and from the cell being typed in', async () => {
    const v = await open()
    await v.clickCell('B4')
    await v.page.keyboard.press('Tab')
    await selected(v, 'A5')
    await v.page.keyboard.type('Cup')
    await v.page.keyboard.press('Tab')
    await selected(v, 'B5')
    await v.page.keyboard.type('6')
    await v.page.keyboard.press('Tab')
    await selected(v, 'A6')
    await v.waitShown('D1', '15')
    await v.page.keyboard.type('Box')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('1')
    await v.page.keyboard.press('Enter')
    await v.waitShown('D1', '16')
    expect(v.errors).toEqual([])
  })

  test('Tab on a value the cell refuses adds nothing; on an accepted one the row is inserted and the selection goes to it', async () => {
    const v = await open(['below'], '<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="B2:B4"><formula1>"1,2,3,4"</formula1></dataValidation></dataValidations>')
    await v.clickCell('B4')
    await v.page.keyboard.type('500')
    await v.page.keyboard.press('Tab')
    expect(await v.toast()).not.toBe('')
    // (the editor is back on the cell, and no row was inserted)
    await selected(v, 'B4')
    await v.page.keyboard.press('Escape')
    expect([await v.shown('A5'), await v.shown('B4')]).toEqual(['below', '4'])
    await v.clickCell('B4')
    await v.page.keyboard.type('2')
    await v.page.keyboard.press('Tab')
    await selected(v, 'A5')
    await v.waitShown('A6', 'below')
    await v.page.keyboard.type('Cup')
    await v.page.keyboard.press('Enter')
    await v.waitShown('A5', 'Cup')
    expect(v.errors.filter((e) => !String(e).includes('office-engine'))).toEqual([])
  })

  test('Tab where a row cannot be inserted goes on as in any cell', async () => {
    const v = await open(['below', '', '', '', 'aside'])
    await v.clickCell('B4')
    await v.page.keyboard.press('Tab')
    await selected(v, 'C4')
    expect(await v.shown('A5')).toBe('below')
    expect(v.errors).toEqual([])
  })
})

// ---------------------------------------------------------------- what is done while the row is not there yet

const PORT = 19_000 + Math.floor(Math.random() * 1000)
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

/** A1:B4 with a totals row, so that a row of the sheet is inserted for a new one; `formulas`: a sheet slow to insert into */
async function totals(formulas = 0) {
  const more = Array.from({ length: formulas }, (_, i) => [null, null, null, null, null, { f: `B2+${i}` }])
  return book({
    sheets: [{ name: 'Data', rows: rows([['Item', 'Qty'], ['Pen', 2], ['Ink', 3], ['Total', { f: 'SUBTOTAL(109,List[Qty])' }], ...more] as never), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
    types: '<Override PartName="/xl/tables/table1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table1.xml"/></Relationships>`,
      'xl/tables/table1.xml': `<table xmlns="${NS}" id="1" name="List" displayName="List" ref="A1:B4" totalsRowCount="1"><autoFilter ref="A1:B3"/><tableColumns count="2"><tableColumn id="1" name="Item" totalsRowLabel="Total"/><tableColumn id="2" name="Qty" totalsRowFunction="sum"/></tableColumns></table>`,
    },
  })
}

/** the table above in a room whose hub is `lag` ms away (each way); `cut()` loses the connection, until `heal()` */
async function room(lag: number, params: Record<string, boolean> = {}) {
  const id = 'g' + Math.random().toString(36).slice(2, 8)
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: new Uint8Array(await (await totals()).arrayBuffer()), headers: { 'X-File-Name': 'list.xlsx' } })
  const link = { lag, down: false, open: [] as WebSocketRoute[] }
  const v = await viewer(
    { src: `${HTTP}/rooms/${id}/file?base=0`, name: 'list.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user: 'Ann', base: 0, editable: true, ...params },
    {
      setup: (v) =>
        v.page.routeWebSocket(/\/collab/, (ws) => {
          if (link.down) return void ws.close()
          link.open.push(ws)
          const to = ws.connectToServer()
          // (in order, each `lag` ms after it was sent)
          const delayed = (send: (m: string | Buffer) => void) => {
            let chain = Promise.resolve()
            return (m: string | Buffer) => {
              const at = Date.now() + link.lag
              chain = chain.then(async () => {
                await Bun.sleep(Math.max(0, at - Date.now()))
                if (!link.down) send(m)
              })
            }
          }
          ws.onMessage(delayed((m) => to.send(m)))
          to.onMessage(delayed((m) => ws.send(m)))
        }),
    },
  )
  await v.page.locator('.de-collab-live').waitFor({ timeout: 30_000 })
  const cut = async () => {
    link.down = true
    for (const ws of link.open) await ws.close().catch(() => {})
  }
  return { v, cut, heal: () => void (link.down = false) }
}

/** the workbook opened without a room (too large for an address: served) */
async function alone(formulas: number, params: Record<string, boolean> = {}, setup?: (v: Viewer) => Promise<void>) {
  const id = 'g' + Math.random().toString(36).slice(2, 8)
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: new Uint8Array(await (await totals(formulas)).arrayBuffer()), headers: { 'X-File-Name': 'list.xlsx' } })
  return viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'list.xlsx', editable: true, ...params }, setup && { setup })
}

/**
 * A slow machine at the one moment that matters, made so that it comes every time: the grid has just drawn something
 * (a scroll, begun here), the effects of that drawing have not run, and now the answer comes that the row is there. React
 * goes on `LATE` ms later, a piece at a time, so whatever those effects ask for is done before the row's cell is drawn
 * as the selected one. `__late.on` begins it; `__late.then` is done right after the answer.
 */
const LATE = 20
const lateDraw = async (v: Viewer) =>
  void (await v.page.addInitScript((ms) => {
    const late: { on: boolean; heard: boolean; then?: () => void } = ((window as any).__late = { on: false, heard: false })
    const post = MessagePort.prototype.postMessage
    MessagePort.prototype.postMessage = function (this: MessagePort, ...a: unknown[]) {
      const go = () => (post as (...a: unknown[]) => void).apply(this, a)
      if (late.on) setTimeout(go, ms)
      else go()
    } as typeof post
    // (React's scheduler ends its turn once 5 ms have gone by its clock)
    const now = performance.now.bind(performance)
    let ahead = 0
    let steps = 0
    performance.now = () => now() + (steps > 0 ? (steps--, (ahead += 3)) : ahead)
    const own = Object.getOwnPropertyDescriptor(Worker.prototype, 'onmessage')!
    Object.defineProperty(Worker.prototype, 'onmessage', {
      ...own,
      set(this: Worker, fn: (e: MessageEvent) => void) {
        own.set!.call(this, (e: MessageEvent) => {
          if (!late.on || e.data?.result?.addedRow === undefined) return fn.call(this, e)
          const grid = document.querySelector('.de-grid')!
          const drawn = new MutationObserver(() => {
            drawn.disconnect()
            late.heard = true
            steps = 400
            fn.call(this, e)
            // (the page hears it in turns of its own)
            void Promise.resolve().then(() => Promise.resolve()).then(() => setTimeout(() => late.then?.()))
          })
          setTimeout(() => {
            drawn.observe(grid, { childList: true, subtree: true })
            grid.scrollTop = 400
          }, 300)
        })
      },
    })
  }, LATE))
/** the machine is quick again, the grid at its top */
const inTime = async (v: Viewer) => {
  await v.page.waitForFunction(() => (window as any).__late.heard)
  await v.page.waitForTimeout(600)
  await v.page.evaluate(() => {
    ;(window as any).__late.on = false
    document.querySelector('.de-grid')!.scrollTop = 0
  })
  await v.page.waitForTimeout(300)
}

/** types `text`, a tab character being the key */
async function keys(v: Viewer, text: string) {
  for (const [i, part] of text.split('\t').entries()) {
    if (i) await v.page.keyboard.press('Tab')
    await v.page.keyboard.type(part)
  }
}

const column = async (v: Viewer, ...refs: string[]) => Promise.all(refs.map((ref) => v.shown(ref)))

describe('xlsx: what is done between Tab and the row it adds', () => {
  /** `7`, `Tab`, a pause, then `Cup` at 60 ms a key */
  const typed = async (v: Viewer, pause: number) => {
    await v.clickCell('B3')
    await v.page.keyboard.type('7')
    await v.page.keyboard.press('Tab')
    await v.page.waitForTimeout(pause)
    await v.page.keyboard.type('Cup', { delay: 60 })
    await v.page.keyboard.press('Enter')
    await v.waitShown('A4', 'Cup')
    expect(await column(v, 'B3', 'A4', 'A5')).toEqual(['7', 'Cup', 'Total'])
  }

  for (const lag of [0, 100, 300])
    test(`what is typed goes into the new row, however long it takes: hub ${lag} ms away`, async () => {
      for (const pause of [0, 50, 100, 200, 300]) {
        const { v } = await room(lag)
        await typed(v, pause)
        expect(v.errors).toEqual([])
        await v.ctx.close()
      }
    })

  test('and in a large workbook', async () => {
    for (const pause of [0, 100, 300]) {
      const v = await alone(30_000)
      await typed(v, pause)
      await v.ctx.close()
    }
  })

  test('and where the grid is drawn late: not into the cell Tab was pressed in (#1456)', async () => {
    const v = await alone(300, {}, lateDraw)
    await v.clickCell('B3')
    await v.page.evaluate(() => void ((window as any).__late.on = true))
    await v.page.keyboard.press('Tab')
    await keys(v, 'Cup\t40')
    await v.page.keyboard.press('Enter')
    await inTime(v)
    expect(await column(v, 'A3', 'B3', 'A4', 'B4', 'A5', 'B5')).toEqual(['Ink', '3', 'Cup', '40', 'Total', '45'])
    expect(v.errors).toEqual([])
  })

  test('nor where the user goes elsewhere, or saves, before it is drawn (#1456)', async () => {
    for (const then of ['press', 'save'] as const) {
      const v = await alone(300, { controller: true, onSave: true }, lateDraw)
      await v.clickCell('B3')
      await v.page.evaluate((then) => {
        const late = (window as any).__late
        late.on = true
        late.then = () => {
          if (then === 'save') return void window.__ctl.save()
          const { x, y } = document.querySelector('.de-grid')!.getBoundingClientRect()
          document.elementFromPoint(x + 300, y + 200)!.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true, composed: true, clientX: x + 300, clientY: y + 200, button: 0, buttons: 1 }))
          window.dispatchEvent(new MouseEvent('mouseup', { bubbles: true, clientX: x + 300, clientY: y + 200 }))
        }
      }, then)
      await v.page.keyboard.press('Tab')
      await keys(v, 'Cup\t40')
      await inTime(v)
      await v.waitShown('B5', '45')
      expect(await column(v, 'A3', 'B3', 'A4', 'B4', 'A5')).toEqual(['Ink', '3', 'Cup', '40', 'Total'])
      if (then === 'save') {
        const sheet = await xlsxSheet(fromB64((await v.waitEvent('save')).b64))
        expect(['B3', 'A4', 'B4'].map(sheet.cell)).toEqual(['3', 'Cup', '40'])
      }
      expect(v.errors).toEqual([])
      await v.ctx.close()
    }
  })

  test('keys that end or move an entry keep their place: Tab Cup Tab 5 Enter, typed at once', async () => {
    const { v } = await room(300)
    await v.clickCell('B3')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('Cup')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('40')
    await v.page.keyboard.press('Enter')
    await v.waitShown('B5', '45')
    expect(await column(v, 'B3', 'A4', 'B4', 'B5')).toEqual(['3', 'Cup', '40', '45'])
    // (Enter after Tab: back to the column the entries began in)
    await selected(v, 'A5')
    expect(v.errors).toEqual([])
  })

  test('the date and the time by their keys go into the new row, once though the first is held (#1369)', async () => {
    const { v } = await room(300)
    await v.clickCell('B3')
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.down('Control')
    for (let i = 0; i < 3; i++) await v.page.keyboard.down('Semicolon')
    await v.page.keyboard.up('Semicolon')
    await v.page.keyboard.up('Control')
    await v.page.keyboard.type(' ')
    await v.page.keyboard.press('Control+Shift+Semicolon')
    await keys(v, '\t40')
    await v.page.keyboard.press('Enter')
    await v.waitShown('B5', '45')
    expect(await column(v, 'B3', 'B4', 'B5')).toEqual(['3', '40', '45'])
    expect(await v.formula('A4')).toMatch(/^\d{4}-\d\d-\d\d \d\d:\d\d(:00)?$/)
    expect(v.errors).toEqual([])
  })

  test('two rows typed ahead, and Ctrl+Z among them', async () => {
    const { v } = await room(200)
    await v.clickCell('B3')
    await v.page.keyboard.press('Tab')
    await keys(v, 'Cup\t40\tBox\t601')
    await v.page.keyboard.press('Backspace')
    await v.page.keyboard.press('Enter')
    await v.waitShown('B6', '105')
    expect(await column(v, 'A4', 'B4', 'A5', 'B5', 'A6')).toEqual(['Cup', '40', 'Box', '60', 'Total'])
    expect(v.errors).toEqual([])
  })

  test('text composed by an IME while the row is awaited, and across its arrival', async () => {
    for (const commitAfter of [0, 1500]) {
      const { v } = await room(400)
      const ime = await v.ctx.newCDPSession(v.page)
      await v.clickCell('B3')
      await v.page.keyboard.press('Tab')
      await ime.send('Input.imeSetComposition', { text: 'に', selectionStart: 1, selectionEnd: 1 })
      await v.page.waitForTimeout(commitAfter)
      await ime.send('Input.imeSetComposition', { text: 'にほ', selectionStart: 2, selectionEnd: 2 })
      await ime.send('Input.insertText', { text: '日本' })
      await v.page.keyboard.press('Enter')
      await v.waitShown('A4', '日本')
      expect(await column(v, 'B3', 'A4')).toEqual(['3', '日本'])
      expect(v.errors).toEqual([])
      await v.ctx.close()
    }
  })

  test('a click elsewhere ends the wait: the row comes with what was typed, the selection stays', async () => {
    const { v } = await room(500)
    await v.clickCell('B3')
    await v.page.keyboard.press('Tab')
    await keys(v, 'Cup\t40')
    await v.clickCell('D8')
    await v.waitShown('B5', '45')
    expect(await column(v, 'B3', 'A4', 'B4', 'A5')).toEqual(['3', 'Cup', '40', 'Total'])
    await selected(v, 'D8')
    await v.page.keyboard.type('here')
    await v.page.keyboard.press('Enter')
    await v.waitShown('D8', 'here')
    expect(v.errors).toEqual([])
  })

  test('a save during the wait has what was typed', async () => {
    const { v } = await room(500, { controller: true, onSave: true })
    await v.clickCell('B3')
    await v.page.keyboard.press('Tab')
    await keys(v, 'Cup\t5')
    await v.page.evaluate(() => window.__ctl.save())
    const sheet = await xlsxSheet(fromB64((await v.waitEvent('save')).b64))
    expect(['A4', 'B4', 'B3'].map(sheet.cell)).toEqual(['Cup', '5', '3'])
    expect(v.errors).toEqual([])
  })

  test('the connection lost during the wait: all typed ahead is said, none of it written', async () => {
    const { v, cut, heal } = await room(600)
    await v.clickCell('B3')
    await v.page.keyboard.press('Tab')
    await keys(v, 'Cux')
    await v.page.keyboard.press('Backspace')
    await keys(v, 'p\t5\tTAIL\n')
    await cut()
    expect(await noted(v)).toBe('Not entered: Cup 5 TAIL')
    await selected(v, 'B3')
    expect(await editor(v)).toBeNull()
    // (back again: the row that was asked for comes, empty)
    heal()
    await v.page.locator('.de-collab-live').waitFor({ timeout: 60_000 })
    await v.waitShown('A5', 'Total')
    expect(await column(v, 'B3', 'C3', 'C1', 'A4', 'B4')).toEqual(['3', '', '', '', ''])
  }, 90_000)

  const LIST = '<dataValidations count="1"><dataValidation type="list" showErrorMessage="1" sqref="B2:B4"><formula1>"1,4"</formula1></dataValidation></dataValidations>'

  test('refused with text typed ahead: all of it is said, the refused value is back in its cell', async () => {
    const v = await open([], LIST)
    await v.clickCell('B4')
    await slowWorker(v, 1000)
    await keys(v, '9\tCup\t77\n')
    expect(await noted(v)).toBe('Not entered: Cup 77')
    // (why the value was refused is still to be read, not under the note)
    await v.page.locator('.de-toast', { hasText: 'its list' }).click({ trial: true, timeout: 1000 })
    await selected(v, 'B4')
    await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('textarea.de-cell-edit')?.value === '9')
    expect(await column(v, 'C4', 'A5', 'B5')).toEqual(['', '', ''])
    expect(v.errors.filter((e) => !String(e).includes('office-engine'))).toEqual([])
  })

  test('refused, then a click: nothing is written over the cell beside the table', async () => {
    const v = await open([], LIST, {}, 'K4')
    await v.clickCell('B4')
    await slowWorker(v, 1000)
    await keys(v, '9\tCup')
    await v.page.waitForTimeout(3500)
    await v.clickCell('A2')
    await v.page.waitForTimeout(2500)
    expect(await column(v, 'C4', 'B4', 'A5')).toEqual(['K4', '4', ''])
  })

  test('gone elsewhere during the wait: Ctrl+Enter enters, and Undo takes back the entry before it', async () => {
    const v = await open()
    await v.clickCell('B4')
    await slowWorker(v, 2000)
    await v.page.keyboard.press('Tab')
    await keys(v, '1')
    await v.page.keyboard.press('ControlOrMeta+Enter')
    await keys(v, '2\ngone\n')
    await v.page.keyboard.press('ControlOrMeta+z')
    await v.clickCell('A2')
    await v.waitShown('A5', '2')
    await v.page.waitForTimeout(3000)
    expect(await column(v, 'A5', 'A6')).toEqual(['2', ''])
  })

  test('an Undo among what was typed ahead: what follows goes where it leaves the selection', async () => {
    const v = await open()
    await v.clickCell('B4')
    await slowWorker(v, 800)
    await v.page.keyboard.press('Tab')
    await keys(v, 'Cup\n')
    await v.page.keyboard.press('ControlOrMeta+z')
    await keys(v, 'new\n')
    await v.waitShown('A5', 'new')
    await v.page.waitForTimeout(3000)
    expect(await column(v, 'A5', 'A6')).toEqual(['new', ''])
  })
  test('with several cells selected, Tab in the table’s last cell adds no row', async () => {
    const v = await alone(0)
    await v.clickCell('B3')
    await v.page.keyboard.down('Shift')
    await v.clickCell('A2')
    await v.page.keyboard.up('Shift')
    await v.page.keyboard.press('Tab')
    await v.page.waitForTimeout(500)
    expect(await column(v, 'A4', 'A5')).toEqual(['Total', ''])
    await v.clickCell('B3')
    await v.page.keyboard.press('Tab')
    await v.waitShown('A5', 'Total')
    expect(v.errors).toEqual([])
  })

  test('known to be offline: no row is asked for, and Tab goes on as in any cell', async () => {
    const { v, cut } = await room(0)
    await v.clickCell('B3')
    await cut()
    await v.page.locator('.de-collab-offline').waitFor()
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('Cup')
    await v.page.keyboard.press('Enter')
    await v.waitShown('C3', 'Cup')
    expect(await column(v, 'B3', 'A4')).toEqual(['3', 'Total'])
  })

  test('leaving the page during the wait is asked about', async () => {
    const v = await open()
    await v.clickCell('B4')
    expect(await asksToStay(v)).toBe(false)
    await slowWorker(v, 2000)
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('Cup')
    expect(await asksToStay(v)).toBe(true)
    // (and still so once it is in the editor of the new row)
    await v.page.waitForFunction(() => document.querySelector<HTMLTextAreaElement>('textarea.de-cell-edit')?.value === 'Cup')
    expect(await asksToStay(v)).toBe(true)
  })

  test('another file during the wait: asked about once what was typed is in the row', async () => {
    const v = await open()
    await v.clickCell('B4')
    await slowWorker(v, 1500)
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('Cup')
    await dropAnother(v)
    await v.page.locator('.de-dialog').waitFor({ timeout: 30_000 })
    expect(await v.shown('A5')).toBe('Cup')
    await v.page.locator('.de-dialog button', { hasText: 'Cancel' }).click()
    expect(await v.shown('A5')).toBe('Cup')
    expect(v.errors).toEqual([])
  })

  test('Undo from outside the grid during the wait takes back what was typed for the row, not the row first', async () => {
    const v = await open([], '', { controller: true })
    await v.clickCell('B4')
    await slowWorker(v, 1500)
    await v.page.keyboard.press('Tab')
    await v.page.keyboard.type('Cup')
    await v.page.evaluate(() => window.__ctl.undo())
    // (the row arrives, what was typed goes into it, and that is what is taken back: the row is left, empty)
    await v.page.waitForTimeout(8000)
    expect(await v.shown('A5')).toBe('')
    await v.clickCell('A5')
    await v.page.keyboard.press('ArrowRight')
    await selected(v, 'B5')
    expect(await column(v, 'A4', 'A5')).toEqual(['Pad', ''])
    expect(v.errors).toEqual([])
  })
})
