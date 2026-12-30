/**
 * #1372: the worker may be busy (a large sheet still being read, a recalculation) when a place is typed in the Name box.
 * An address needs no answer of it; for a name, what is done meanwhile waits and is for the cells named.
 */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { checks } from '../test/xlsx-checkbox-book'
import { testTime, useBrowser, viewer, type Params, type Viewer } from './harness'

useBrowser()

const COLS = ['A', 'B', 'C', 'D', 'E']
const file = () =>
  book({
    sheets: [
      { name: 'Data', rows: rows(Array.from({ length: 12 }, (_, r) => COLS.map((c) => `${c.toLowerCase()}${r + 1}`))) },
      { name: 'Second one', rows: rows(Array.from({ length: 12 }, (_, r) => COLS.map((c) => `${c}${r + 1}`))) },
      { name: 'Third', rows: rows([['t']]) },
    ],
    names: "<definedName name=\"Rates\">Data!$B$2:$B$4</definedName><definedName name=\"Away\">'Second one'!$C$3</definedName>",
  })

/** the worker's answers to where a name is come only once `answer` is called; with `fail`, as errors */
const open = async (params: Params = {}) => {
  const v = await viewer(
    { src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await (await file()).arrayBuffer()).toString('base64')}`, type: 'xlsx', editable: true, onSave: true, controller: true, ...params },
    {
      viewport: { width: 1100, height: 600 },
      setup: (v) =>
        v.page.addInitScript(() => {
          const asked = new Set<number>()
          const held: ((fail: boolean) => void)[] = []
          const post = Worker.prototype.postMessage
          Worker.prototype.postMessage = function (this: Worker, m: { id: number; method?: string }, ...more: never[]) {
            if (m?.method === 'xlsx.placeOf') asked.add(m.id)
            return post.call(this, m, ...more)
          } as typeof post
          const set = Object.getOwnPropertyDescriptor(Worker.prototype, 'onmessage')!.set!
          Object.defineProperty(Worker.prototype, 'onmessage', {
            set(on: (e: { data: unknown }) => void) {
              set.call(this, (e: MessageEvent) => {
                if (asked.has(e.data?.id)) held.push((fail) => on(fail ? { data: { id: e.data.id, ok: false, error: 'lost' } } : e))
                else on(e)
              })
            },
          })
          ;(window as unknown as { __answer: (fail: boolean) => boolean }).__answer = (fail) => {
            const one = held.shift()
            one?.(fail)
            return !!one
          }
        }),
    },
  )
  return v
}
const answer = (v: Viewer, fail = false) => v.page.waitForFunction((fail) => (window as unknown as { __answer: (fail: boolean) => boolean }).__answer(fail), fail, { timeout: 10_000 })
/** in a room the question itself waits: a real answer is never older than the edits shown before it */
const asks = (v: Viewer) =>
  v.page.addInitScript(() => {
    const held: (() => void)[] = []
    const post = Worker.prototype.postMessage
    const kept: Set<Worker> = ((window as unknown as { __kept: Set<Worker> }).__kept = new Set())
    Worker.prototype.postMessage = function (this: Worker, m: { method?: string }, ...more: never[]) {
      kept.add(this)
      if (m?.method === 'xlsx.placeOf') return void held.push(() => post.call(this, m, ...more))
      return post.call(this, m, ...more)
    } as typeof post
    ;(window as unknown as { __send: () => boolean }).__send = () => {
      const one = held.shift()
      one?.()
      return !!one
    }
  })
const send = (v: Viewer) => v.page.waitForFunction(() => (window as unknown as { __send: () => boolean }).__send(), null, { timeout: 10_000 })
/** what each worker's copy of the file is, in one number: two people in a room must hold the same */
const digest = (v: Viewer) =>
  v.page.evaluate(() =>
    Promise.all(
      [...(window as unknown as { __kept: Set<Worker> }).__kept].map(
        (w) =>
          new Promise<string>((done) => {
            const id = 9e8 + Math.floor(Math.random() * 1e6)
            w.addEventListener('message', (e) => e.data?.id === id && done(JSON.stringify(e.data)?.replace(String(id), '')))
            w.postMessage({ id, method: 'collab.digest', args: [] })
          }),
      ),
    ),
  )
const remove = async (v: Viewer, sheet: string) => {
  await v.page.locator('.de-tab[role=tab]').filter({ hasText: sheet }).click({ button: 'right' })
  await v.page.locator('.de-ctx').getByText('Delete sheet').click()
  await v.page.locator('[role=alertdialog] button', { hasText: 'Delete' }).click()
}
const box = (v: Viewer) => v.page.locator('.de-fx-ref input')
const says = (v: Viewer, text: string) => v.page.waitForFunction((t) => document.querySelector('.de-fx-ref')?.textContent === t, text, { timeout: 5000 })
const go = async (v: Viewer, text: string) => {
  await box(v).click()
  await v.page.keyboard.type(text)
  await v.page.keyboard.press('Enter')
}
const button = (v: Viewer, title: string) => v.page.locator(`button[title^="${title}"]`).first()
const setSize = async (v: Viewer, pt: string) => {
  await v.page.locator('input[aria-label="Font size"]').click()
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.type(pt)
  await v.page.keyboard.press('Enter')
}
/** the font size of a cell, in points */
const points = (v: Viewer, ref: string) => v.page.locator(`.de-cell[id$="-${Number(ref.slice(1)) - 1}-${ref.charCodeAt(0) - 65}"]`).evaluate((el) => Math.round((parseFloat(getComputedStyle(el).fontSize) * 72) / 96))
const tab = (v: Viewer) => v.page.locator('.de-tab[role=tab][aria-selected=true]').innerText()
/** the cells whose text is bold, and those that do not hold what the file has, on the sheet shown */
const state = (v: Viewer) =>
  v.page.evaluate(() => {
    const [bold, other]: string[][] = [[], []]
    const second = document.querySelector('.de-tab[role=tab][aria-selected=true]')!.textContent !== 'Data'
    const there = new Set<string>()
    for (const el of document.querySelectorAll<HTMLElement>('.de-cell[id]')) {
      const [, r, c] = /-(\d+)-(\d+)$/.exec(el.id)!
      const ref = `${'ABCDE'[Number(c)]}${Number(r) + 1}`
      there.add(ref)
      if (Number(getComputedStyle(el).fontWeight) >= 600) bold.push(ref)
      if (el.innerText !== (second ? ref : ref.toLowerCase())) other.push(`${ref}=${el.innerText}`)
    }
    for (let r = 1; r <= 12; r++) for (const c of 'ABCDE') if (!there.has(`${c}${r}`)) other.push(`${c}${r}=`)
    return { bold: bold.sort(), other: other.sort() }
  })
const becomes = async (v: Viewer, bold: string[], other: string[] = []) => {
  for (let i = 0; i < 100 && JSON.stringify(await state(v)) !== JSON.stringify({ bold, other }); i++) await v.page.waitForTimeout(50)
  expect(await state(v)).toEqual({ bold, other })
}

test('an address is gone to without asking the worker: what follows is for the cells named', async () => {
  const v = await open()
  await v.clickCell('A5')
  await go(v, 'B2:B5')
  await button(v, 'Bold').click()
  await says(v, 'B2:B5')
  await becomes(v, ['B2', 'B3', 'B4', 'B5'])
  await v.clickCell('A5')
  await go(v, '$c$6')
  await v.page.keyboard.press('Delete')
  await becomes(v, ['B2', 'B3', 'B4', 'B5'], ['C6='])
  await v.clickCell('A5')
  await go(v, '=D7')
  await v.page.keyboard.type('typed')
  await v.page.keyboard.press('Enter')
  await says(v, 'D8')
  await becomes(v, ['B2', 'B3', 'B4', 'B5'], ['C6=', 'D7=typed'])
  await v.clickCell('A5')
  await go(v, 'E1')
  await v.page.evaluate(() => (window as unknown as { __ctl: { format(c: object): void } }).__ctl.format({ op: 'toggle', mark: 'bold' }))
  await becomes(v, ['B2', 'B3', 'B4', 'B5', 'E1'], ['C6=', 'D7=typed'])
  // on another sheet
  await go(v, "'second one'!A2")
  await button(v, 'Bold').click()
  await says(v, 'A2')
  expect(await tab(v)).toBe('Second one')
  await becomes(v, ['A2'])
  expect(v.errors).toEqual([])
})

test('a name the worker looks up later: a button, keys, text and a size wait for it, and so does the next place typed', async () => {
  const v = await open()
  await v.clickCell('A5')
  await go(v, 'Rates')
  await button(v, 'Bold').click()
  await v.page.keyboard.press('Delete')
  await v.page.keyboard.type('new')
  await v.page.keyboard.press('Enter')
  // (the text gone to is still to be read)
  expect([await box(v).inputValue(), await box(v).evaluate((el) => getComputedStyle(el).opacity)]).toEqual(['Rates', '1'])
  await go(v, 'E8')
  await button(v, 'Bold').click()
  await v.clickCell('D9')
  await v.page.keyboard.press('Delete')
  await v.page.waitForTimeout(300)
  expect(await state(v)).toEqual({ bold: [], other: [] })
  await answer(v)
  await says(v, 'D9')
  await becomes(v, ['B2', 'B3', 'B4', 'E8'], ['B2=new', 'B3=', 'B4=', 'D9='])
  // each is a step of its own, on the cells it was for
  for (let i = 0; i < 5; i++) await v.page.keyboard.press('ControlOrMeta+z')
  await becomes(v, [])
  await v.clickCell('A5')
  await go(v, 'Rates')
  await setSize(v, '20')
  await v.page.evaluate(() => (window as unknown as { __ctl: { format(c: object): void } }).__ctl.format({ op: 'toggle', mark: 'bold' }))
  await answer(v)
  await says(v, 'Rates')
  await becomes(v, ['B2', 'B3', 'B4'])
  expect([await points(v, 'B3'), await points(v, 'A5')]).toEqual([20, 11])
  expect(v.errors).toEqual([])
})

test('a name of cells on another sheet: what waited is done there', async () => {
  const v = await open()
  await v.clickCell('A5')
  await go(v, 'Away')
  await button(v, 'Bold').click()
  await v.page.keyboard.press('ArrowDown')
  await v.page.keyboard.type('x')
  await v.page.keyboard.press('Enter')
  await answer(v)
  await says(v, 'C5')
  expect(await tab(v)).toBe('Second one')
  await becomes(v, ['C3'], ['C4=x'])
  await v.page.locator('.de-tab[role=tab]').first().click()
  await becomes(v, [])
  // a command of the host and a font size, which are no buttons, then a place on the first sheet again
  await v.clickCell('A5')
  await go(v, 'Away')
  await v.page.evaluate(() => (window as unknown as { __ctl: { format(c: object): void } }).__ctl.format({ op: 'toggle', mark: 'bold' }))
  await setSize(v, '20')
  await go(v, 'Data!B7')
  await v.page.evaluate(() => (window as unknown as { __ctl: { format(c: object): void } }).__ctl.format({ op: 'toggle', mark: 'bold' }))
  await answer(v)
  await says(v, 'B7')
  expect(await tab(v)).toBe('Data')
  await becomes(v, ['B7'])
  expect([await points(v, 'C3'), await points(v, 'A5'), await points(v, 'B7')]).toEqual([11, 11, 11])
  await v.page.locator('.de-tab[role=tab]').nth(1).click()
  await becomes(v, [], ['C4=x'])
  expect(await points(v, 'C3')).toBe(20)
  expect(v.errors).toEqual([])
})

test('each goes by what the one before it left, and a field typed in when the answer comes keeps the keyboard', async () => {
  const v = await open()
  await v.clickCell('A5')
  await go(v, 'Rates')
  await button(v, 'Bold').click()
  await button(v, 'Bold').click()
  await v.page.keyboard.type('put')
  await v.page.keyboard.press('Enter')
  // (behind a place typed after it, which waits too: the keys are for the cells all the same)
  await go(v, 'C6')
  await v.page.keyboard.type('six')
  await v.page.keyboard.press('Enter')
  await go(v, 'C6')
  await v.page.locator('.de-fx-input').click()
  await v.page.keyboard.type('!')
  await v.page.keyboard.press('Enter')
  await answer(v)
  await says(v, 'C7')
  await becomes(v, [], ['B2=put', 'C6=six!'])
  await v.clickCell('A5')
  await go(v, 'Rates')
  await button(v, 'Bold').click()
  await v.page.keyboard.type('text')
  await v.page.locator('input[aria-label="Font size"]').click()
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.type('2')
  await answer(v)
  await says(v, 'Rates')
  await becomes(v, ['B2', 'B3', 'B4'], ['B2=text', 'C6=six!'])
  await v.page.keyboard.type('0')
  await v.page.keyboard.press('Enter')
  await v.page.waitForFunction(() => getComputedStyle(document.querySelector('.de-cell[id$="-2-1"]')!).fontSize.startsWith('26'))
  expect([await points(v, 'B2'), await points(v, 'A5')]).toEqual([20, 11])
  await becomes(v, ['B2', 'B3', 'B4'], ['B2=text', 'C6=six!'])
  expect(v.errors).toEqual([])
})

test('text not ended with Enter is of the cell it was typed for, not of the place typed after it', async () => {
  const v = await open()
  await v.clickCell('A5')
  await go(v, 'Rates')
  await v.page.keyboard.type('q')
  await go(v, 'C7')
  await v.page.keyboard.type('r')
  await go(v, 'Away')
  await v.page.keyboard.type('s')
  await v.page.keyboard.press('Enter')
  await answer(v)
  await answer(v)
  await says(v, 'C4')
  expect(await tab(v)).toBe('Second one')
  await becomes(v, [], ['C3=s'])
  await v.page.locator('.de-tab[role=tab]').first().click()
  await becomes(v, [], ['B2=q', 'C7=r'])
  // (nor of the one that has a size since)
  await v.clickCell('A5')
  await go(v, 'Rates')
  await v.page.keyboard.type('s')
  await setSize(v, '14')
  await v.page.keyboard.type('t')
  await v.page.keyboard.press('Enter')
  await answer(v)
  await says(v, 'Rates')
  await becomes(v, [], ['B2=t', 'C7=r'])
  expect(await points(v, 'B3')).toBe(14)
  await v.page.keyboard.press('ControlOrMeta+z')
  await becomes(v, [], ['B2=s', 'C7=r'])
  expect(v.errors).toEqual([])
})

test('what is typed behind a command that opens a field, a dialog or a menu is in no cell', async () => {
  const v = await open()
  const opened = { 'ControlOrMeta+f': '.de-find input', 'ControlOrMeta+h': '.de-find input', 'ControlOrMeta+k': '[role=dialog] input', 'ControlOrMeta+1': '[role=dialog]', ContextMenu: '.de-ctx' }
  for (const [key, field] of Object.entries(opened)) {
    await v.clickCell('A5')
    await go(v, 'Rates')
    await v.page.keyboard.press(key)
    await v.page.keyboard.type('c3')
    await answer(v)
    await v.page.locator(field).first().waitFor()
    if (field.endsWith('input')) await v.page.waitForFunction((at) => document.querySelector<HTMLInputElement>(at)?.value === 'c3', field)
    await v.page.waitForTimeout(200)
    expect([key, await state(v)]).toEqual([key, { bold: [], other: [] }])
    await v.page.keyboard.press('Escape')
    await v.page.locator(field).first().waitFor({ state: 'detached' })
  }
  // a press on a cell after it is of that cell again
  await go(v, 'Rates')
  await v.page.keyboard.press('ControlOrMeta+f')
  await v.page.keyboard.type('c3')
  await v.clickCell('D4')
  await v.page.keyboard.type('mine')
  await v.page.keyboard.press('Enter')
  await answer(v)
  await says(v, 'D5')
  await becomes(v, [], ['D4=mine'])
  expect(v.errors).toEqual([])
})

test('text composed while the answer comes is in the cell named, and not before what is typed next', async () => {
  const v = await open()
  const ime = await v.page.context().newCDPSession(v.page)
  await v.clickCell('A5')
  await go(v, 'Rates')
  await ime.send('Input.imeSetComposition', { text: 'ni', selectionStart: 2, selectionEnd: 2 })
  await answer(v)
  await says(v, 'Rates')
  await v.page.waitForTimeout(200)
  await ime.send('Input.insertText', { text: '你' })
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('x')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('y')
  await v.page.keyboard.press('Enter')
  await v.clickCell('D6')
  await v.page.keyboard.type('z')
  await v.page.keyboard.press('Enter')
  const want = ['B2=你', 'B3=x', 'B4=y', 'D6=z']
  await becomes(v, [], want)
  const { bytes } = await v.save()
  const again = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(bytes).toString('base64')}`, type: 'xlsx' }, { viewport: { width: 1100, height: 600 } })
  await again.waitShown('B2', '你')
  await becomes(again, [], want)
  expect(v.errors).toEqual([])
})

test('a menu and the formula bar opened meanwhile are of the cells they are for', async () => {
  const v = await open()
  await v.clickCell('A5')
  await go(v, 'Rates')
  await button(v, 'Bold').click()
  const p = await v.cellPoint('D3')
  await v.page.mouse.click(p.x, p.y, { button: 'right' })
  await v.page.waitForTimeout(200)
  expect(await v.page.locator('.de-ctx').count()).toBe(0)
  await answer(v)
  await v.page.locator('.de-ctx').waitFor()
  await says(v, 'D3')
  await v.page.keyboard.press('Escape')
  await becomes(v, ['B2', 'B3', 'B4'])
  await v.clickCell('A5')
  await go(v, 'Rates')
  await v.page.locator('.de-fx-input').click()
  await v.page.keyboard.type('!')
  await v.page.keyboard.press('Enter')
  await answer(v)
  await becomes(v, ['B2', 'B3', 'B4'], ['B2=b2!'])
  expect(v.errors).toEqual([])
})

test('a name that is none, or no answer: nothing is done to the cell selected before, and the text stays to be put right', async () => {
  const v = await open()
  for (const fail of [false, true]) {
    await v.clickCell('A5')
    await go(v, 'Nope')
    await button(v, 'Bold').click()
    await v.page.keyboard.press('Delete')
    await v.page.keyboard.type('lost')
    await answer(v, fail)
    await v.page.waitForFunction(() => document.querySelector('.de-toast')?.textContent?.includes('Nope'))
    await v.page.waitForFunction(() => document.activeElement?.matches('.de-fx-ref input'))
    expect(await box(v).inputValue()).toBe('Nope')
    // (all of it is selected: typed over)
    await v.page.keyboard.type(fail ? 'C2' : 'C1')
    await v.page.keyboard.press('Enter')
    await button(v, 'Bold').click()
    await becomes(v, fail ? ['C1', 'C2'] : ['C1'])
  }
  // what is for a cell chosen since is done, and the keyboard stays there
  await go(v, 'Nope')
  await v.page.keyboard.press('Delete')
  await v.clickCell('D6')
  await v.page.keyboard.type('mine')
  await v.page.keyboard.press('Enter')
  await answer(v)
  await says(v, 'D7')
  await becomes(v, ['C1', 'C2'], ['D6=mine'])
  await v.page.keyboard.press('Delete')
  await becomes(v, ['C1', 'C2'], ['D6=mine', 'D7='])
  expect(v.errors).toEqual([])
})

test('another sheet clicked meanwhile stays; what was typed is in the cell named, what is typed in the Name box too', async () => {
  const v = await open()
  await v.clickCell('A5')
  await go(v, 'Rates')
  await v.page.keyboard.type('late')
  await v.page.locator('.de-tab[role=tab]').nth(2).click()
  await answer(v)
  await v.page.waitForTimeout(300)
  expect(await tab(v)).toBe('Third')
  await v.page.locator('.de-tab[role=tab]').first().click()
  await becomes(v, [], ['B2=late'])
  await v.clickCell('A5')
  // for a name of another sheet: that one is not shown any more
  await go(v, 'Away')
  await v.page.locator('.de-tab[role=tab]').nth(2).click()
  await answer(v)
  await v.page.waitForTimeout(300)
  expect(await tab(v)).toBe('Third')
  await v.page.locator('.de-tab[role=tab]').first().click()
  // the box is typed in again before the first name is found
  await go(v, 'Rates')
  await box(v).click()
  await v.page.keyboard.type('E')
  await answer(v)
  await says(v, 'Rates')
  await v.page.waitForTimeout(200)
  await v.page.keyboard.type('9')
  expect(await box(v).inputValue()).toBe('E9')
  await v.page.keyboard.press('Enter')
  await says(v, 'E9')
  await becomes(v, [], ['B2=late'])
  expect(v.errors).toEqual([])
})

test('a sheet that is only read, and a save, wait for the name too', async () => {
  const r = await open({ editable: false })
  await go(r, 'Rates')
  await r.page.keyboard.press('ArrowDown')
  await answer(r)
  await says(r, 'B3')
  expect(r.errors).toEqual([])
  const v = await open()
  await v.clickCell('A5')
  await go(v, 'Rates')
  await v.page.keyboard.type('saved')
  const done = v.page.evaluate(() => (window as unknown as { __ctl: { save(): Promise<unknown> } }).__ctl.save().then(() => 'saved'))
  await v.page.waitForTimeout(200)
  await answer(v)
  expect(await done).toBe('saved')
  await becomes(v, [], ['B2=saved'])
  expect(v.errors).toEqual([])
})

test('the Menu key opens the menu at the cell named', async () => {
  const v = await open()
  await v.clickCell('A9')
  await go(v, 'Rates')
  await v.page.keyboard.press('ContextMenu')
  await answer(v)
  await v.page.locator('.de-ctx').waitFor()
  await says(v, 'Rates')
  // (where it opens without a wait too)
  const waited = await v.page.locator('.de-ctx').boundingBox()
  await v.page.keyboard.press('Escape')
  await v.clickCell('B2')
  await v.page.keyboard.press('ContextMenu')
  await v.page.locator('.de-ctx').waitFor()
  expect(waited).toEqual(await v.page.locator('.de-ctx').boundingBox())
  expect(v.errors).toEqual([])
})

const PORT = 20_100 + Math.floor(Math.random() * 800)
const HTTP = `http://localhost:${PORT}`
let server: ReturnType<typeof Bun.spawn> | null = null
beforeAll(async () => {
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  for (let i = 0; i < 100; i++) {
    const up = await fetch(HTTP).then((r) => r.ok, () => false)
    if (up) return
    await Bun.sleep(50)
  }
  throw new Error('collab server did not start')
})
afterAll(() => server?.kill())

test('in a room: rows another person puts in meanwhile, and the sheet named or the one shown deleted', async () => {
  const id = 'name-' + Math.random().toString(36).slice(2, 8)
  await fetch(`${HTTP}/rooms/${id}/file`, { method: 'PUT', body: await (await file()).arrayBuffer(), headers: { 'X-File-Name': 'n.xlsx' } })
  const join = async (user: string) => {
    const v = await viewer({ src: `${HTTP}/rooms/${id}/file?base=0`, name: 'n.xlsx', collab: `ws://localhost:${PORT}/collab`, room: id, user, base: 0, editable: true }, { wait: false, viewport: { width: 1100, height: 600 }, setup: asks })
    await v.page.locator('.de-collab-live').waitFor({ timeout: 40_000 })
    await v.page.locator('.de-cell').first().waitFor()
    return v
  }
  const a = await join('Ann')
  const b = await join('Bob')
  await a.clickCell('A9')
  await go(a, 'Rates')
  await button(a, 'Bold').click()
  await a.page.keyboard.type('typed')
  await a.page.keyboard.press('Enter')
  await b.page.locator('.de-head-r').filter({ hasText: /^1$/ }).first().click({ button: 'right' })
  await b.page.locator('.de-ctx').getByText(/^Insert 1 row above|^Insert row above/).click()
  await a.waitShown('A2', 'a1')
  await send(a)
  for (const v of [a, b]) await v.waitShown('B3', 'typed')
  expect(await a.shown('B2')).toBe('b1')
  await says(a, 'Rates')
  expect((await state(a)).bold).toEqual(['B3', 'B4', 'B5'])
  // the sheet a name is on goes: there is no such place, and the cell selected is left as it is
  await a.clickCell('A9')
  await go(a, 'Away')
  await a.page.keyboard.press('Delete')
  await remove(b, 'Second one')
  await a.page.waitForFunction(() => document.querySelectorAll('.de-tab[role=tab]').length === 2)
  await send(a)
  await a.page.waitForFunction(() => document.querySelector('.de-toast')?.textContent?.includes('Away'))
  expect(await a.shown('A9')).toBe('a8')
  // the sheet shown goes: said to be entered nowhere, and the viewer goes on
  await a.page.keyboard.press('Escape')
  await a.clickCell('A9')
  await go(a, 'Rates')
  await a.page.keyboard.type('nowhere')
  await a.page.keyboard.press('Enter')
  await remove(b, 'Data')
  await a.page.waitForFunction(() => document.querySelectorAll('.de-tab[role=tab]').length === 1)
  await send(a)
  await a.page.waitForTimeout(300)
  await a.clickCell('B1')
  await button(a, 'Bold').click()
  await a.page.keyboard.type('here')
  await a.page.keyboard.press('Enter')
  await b.waitShown('B1', 'here')
  expect(await b.shown('A1')).toBe('t')
  const of = await digest(a)
  expect(of.join()).toContain('"ok":true')
  expect(await digest(b)).toEqual(of)
  expect([...a.errors, ...b.errors]).toEqual([])
  await a.ctx.close()
  await b.ctx.close()
}, testTime(90_000))

test('the grid gone before the name is found: what was typed behind a click or another name is not in its cells', async () => {
  for (const then of ['click', 'name'] as const) {
    const v = await open()
    await v.clickCell('A5')
    await go(v, 'Rates')
    if (then === 'click') await v.clickCell('D9')
    else await go(v, 'E8')
    await v.page.keyboard.type('mine')
    await v.page.keyboard.press('Enter')
    await v.page.locator('.de-tab[role=tab]').filter({ hasText: 'Third' }).click()
    // (what is written nowhere is said)
    if (then === 'name') expect(await v.toast()).toContain('mine')
    await answer(v)
    await v.page.waitForTimeout(300)
    await v.page.locator('.de-tab[role=tab]').filter({ hasText: 'Data' }).click()
    await becomes(v, [], then === 'click' ? ['D9=mine'] : [])
    expect(v.errors).toEqual([])
    await v.ctx.close()
  }
})

test('a size that waited is not set in a sheet that is read only by then', async () => {
  const v = await open()
  await v.clickCell('A5')
  await go(v, 'Rates')
  await setSize(v, '20')
  await v.page.evaluate(() => window.__setProps({ editable: false }))
  await answer(v)
  await v.page.waitForTimeout(600)
  expect(await points(v, 'B3')).toBe(11)
  expect(v.errors).toEqual([])
})

test('a checkbox turned by Space or a click while a name is looked up: in its turn, not typed over', async () => {
  const names = '<definedName name="One">S!$B$3</definedName><definedName name="Three">S!$B$2:$B$4</definedName>'
  const src = `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await (await book(checks({ names }))).arrayBuffer()).toString('base64')}`
  const ticked = (v: Viewer) => v.page.locator('[role=checkbox]').evaluateAll((all) => all.slice(0, 3).map((x) => x.getAttribute('aria-checked') === 'true'))
  const v = await open({ src })
  await v.clickCell('A2')
  await go(v, 'One')
  await v.page.keyboard.press('Space')
  await v.page.waitForTimeout(200)
  await answer(v)
  await v.page.waitForTimeout(800)
  expect(await ticked(v)).toEqual([true, true, true])
  await v.ctx.close()
  const w = await open({ src })
  await w.clickCell('A2')
  await go(w, 'Three')
  await w.page.keyboard.press('Delete')
  await w.page.locator('[role=checkbox]').first().click()
  await answer(w)
  await w.page.waitForTimeout(800)
  expect(await ticked(w)).toEqual([true, false, false])
  expect([...v.errors, ...w.errors]).toEqual([])
})
