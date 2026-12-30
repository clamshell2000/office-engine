import { describe, expect, test } from 'bun:test'
import { book, unzip } from '../test/xlsx-builder'
import { chartBook } from '../test/xlsx-chartsheet'
import { useBrowser, viewer } from './harness'

const MODK = process.platform === 'darwin' ? 'Meta' : 'Control'

useBrowser()

const num = (ref: string, v: number) => `<c r="${ref}"><v>${v}</v></c>`

async function open(rows: string, ...more: string[]) {
  const blob = await book({ sheets: [{ name: 'S', rows }, ...more.map((name) => ({ name, rows: '' }))] })
  const body = Buffer.from(await blob.arrayBuffer())
  const v = await viewer({ src: 'gen/view.xlsx', name: 'view.xlsx', editable: true, onSave: true, me: 'Ann' }, { setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
  await v.page.locator('.de-cell').first().waitFor()
  const active = () => v.page.locator('.de-fx-ref').innerText()
  return { v, active }
}

describe('the view and its history (#1157)', () => {
  test('a comment is taken back by Undo and made again by Redo', async () => {
    const { v } = await open(`<row r="1">${num('A1', 1)}</row>`)
    await v.clickCell('B2')
    await v.page.keyboard.press(`${MODK}+Alt+KeyM`)
    await v.page.locator('.de-cm-panel').waitFor()
    await v.page.keyboard.type('Look here')
    await v.page.keyboard.press(`${MODK}+Enter`)
    const cards = v.page.locator('.de-cm-card[data-thread]')
    await cards.first().waitFor()
    await v.clickCell('A1')
    await v.page.keyboard.press(`${MODK}+z`)
    await v.page.waitForFunction(() => !document.querySelector('.de-cm-mark'))
    expect(await cards.count()).toBe(0)
    // (the cell of the comment is selected, as for a cell an Undo changed; a turn after its mark is gone)
    await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')!.textContent === 'B2')
    await v.page.keyboard.press(`${MODK}+y`)
    await cards.first().waitFor()
    expect(await v.page.locator('.de-cm-mark').count()).toBe(1)
    expect(v.errors).toEqual([])
  })

  test('F4 after Freeze does not repeat the command before it', async () => {
    const { v } = await open(`<row r="1">${num('A1', 1)}${num('B1', 2)}</row>`)
    await v.clickCell('A1')
    await v.btn('Bold').click()
    await v.pick('View: freeze', 'Freeze 1 row')
    await v.clickCell('B1')
    await v.page.keyboard.press('F4')
    await v.page.waitForTimeout(500)
    const xml = await (await unzip(new Blob([(await v.save()).bytes]))).text('xl/worksheets/sheet1.xml')
    const style = (ref: string) => new RegExp(`<c r="${ref}"[^>]*? s="([1-9]\\d*)"`).test(xml)
    expect([style('A1'), style('B1')]).toEqual([true, false])
    expect(v.errors).toEqual([])
  })

  test('Ctrl+Arrow right after an entry goes by the cells as they are now', async () => {
    // (formulas enough that the entry is some time on its way)
    const rows = Array.from({ length: 30_000 }, (_, i) => {
      const r = i + 1
      return `<row r="${r}">${r <= 6 && r !== 4 ? num(`A${r}`, r) : ''}<c r="C${r}"><f>SUM($A$1:$A$6)+${r}</f><v>${r}</v></c></row>`
    }).join('')
    const { v, active } = await open(rows)
    await v.clickCell('A4')
    await v.page.keyboard.type('4')
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.press(`${MODK}+Home`)
    await v.page.keyboard.press(`${MODK}+ArrowDown`)
    await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')!.textContent !== 'A1', undefined, { timeout: 30_000 })
    expect(await active()).toBe('A6')
    expect(v.errors).toEqual([])
  })

  /** A4 is typed into, the entry is on its way (formulas enough for that), and A1 is selected */
  const entering = async (...more: string[]) => {
    const rows = Array.from({ length: 30_000 }, (_, i) => {
      const r = i + 1
      return `<row r="${r}">${r <= 6 && r !== 4 ? num(`A${r}`, r) : ''}<c r="C${r}"><f>SUM($A$1:$A$6)+${r}</f><v>${r}</v></c></row>`
    }).join('')
    const { v, active } = await open(rows, ...more)
    await v.clickCell('A4')
    await v.page.keyboard.type('4')
    await v.page.keyboard.press('Enter')
    await v.page.keyboard.press(`${MODK}+Home`)
    const at = (ref: string) => v.page.waitForFunction((r) => document.querySelector('.de-fx-ref')!.textContent === r, ref, { timeout: 30_000 })
    const keys = async (...all: string[]) => {
      for (const k of all) await v.page.keyboard.press(k)
    }
    /** the selection is where it goes, and stays there */
    const ends = async (ref: string) => {
      await at(ref)
      await v.page.waitForTimeout(500)
      expect(await active()).toBe(ref)
    }
    return { v, active, at, keys, ends }
  }

  test('keys pressed while Ctrl+Arrow waits are done after it, in their order', async () => {
    for (const [pressed, ref] of [
      [['ArrowRight'], 'B6'],
      [[`${MODK}+ArrowRight`], 'C6'],
      // (not where it starts from: it is waited for)
      [['ArrowRight', 'ArrowDown', `${MODK}+ArrowUp`, 'ArrowLeft', 'ArrowRight'], 'B1'],
    ] as const) {
      const { v, keys, ends } = await entering()
      await keys(`${MODK}+ArrowDown`, ...pressed)
      await ends(ref)
      expect(v.errors).toEqual([])
      await v.ctx.close()
    }
  })

  test('what is typed while Ctrl+Arrow waits goes into the cell it arrives at', async () => {
    const { v, keys, ends } = await entering()
    await keys(`${MODK}+ArrowDown`)
    await v.page.keyboard.type('9')
    await v.page.waitForFunction(() => document.querySelector('.de-fx-ref')!.textContent === 'A6', undefined, { timeout: 30_000 })
    await v.page.keyboard.type('99')
    await keys('Enter')
    await ends('A7')
    await v.waitShown('A6', '999')
    expect(await v.shown('A1')).toBe('1')
    // (and all typed before it arrives, with what ends the entry)
    await keys(`${MODK}+Home`)
    await v.clickCell('A2')
    await v.page.keyboard.type('2')
    await keys('Enter', `${MODK}+Home`, `${MODK}+ArrowDown`, 'ArrowRight')
    await v.page.keyboard.type('7')
    await keys('Enter')
    await v.waitShown('B6', '7')
    await ends('B7')
    expect(v.errors).toEqual([])
  })

  /** `entering`, with a clipboard that holds what was copied before */
  const withClipboard = async (old = 'OLD') => {
    const x = await entering()
    await x.v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
    await x.v.page.evaluate((t) => navigator.clipboard.writeText(t), old)
    const holds = async (text: string) => {
      const read = () => x.v.page.evaluate(() => navigator.clipboard.readText())
      for (let n = 0; n < 100 && (await read()) !== text; n++) await x.v.page.waitForTimeout(100)
      expect(await read()).toBe(text)
    }
    return { ...x, holds }
  }

  test('a copy or a cut made while Ctrl+Arrow waits is of the cell it arrives at, and can be pasted at once', async () => {
    for (const [key, kept] of [['c', '6'], ['x', '']] as const) {
      const { v, keys, ends, holds } = await withClipboard()
      await keys(`${MODK}+ArrowDown`, `${MODK}+${key}`, 'ArrowRight', `${MODK}+v`)
      await ends('B6')
      await v.waitShown('B6', '6')
      await v.page.waitForFunction((want) => (document.querySelector('[aria-rowindex="7"][aria-colindex="2"]')?.textContent ?? '') === want, kept)
      await holds('6')
      expect(v.errors).toEqual([])
      await v.ctx.close()
    }
  })

  test('a copy made while Ctrl+Arrow reads its rows is not lost, with nothing else on its way', async () => {
    for (const items of [true, false]) {
      const { v, at, keys, holds } = await withClipboard()
      // (as in a browser with no `ClipboardItem`: written once the cells are read)
      if (!items) await v.page.evaluate(() => void (window.ClipboardItem = undefined as never))
      await v.waitShown('C1', String(1 + 2 + 3 + 4 + 5 + 6 + 1))
      await v.clickCell('C1')
      // (each read of rows takes a while: the copy is surely pressed before the key has arrived)
      await v.page.evaluate(() => {
        const post = Worker.prototype.postMessage
        Worker.prototype.postMessage = function (this: Worker, ...args: unknown[]) {
          const send = () => post.apply(this, args as Parameters<typeof post>)
          if ((args[0] as { method?: string })?.method === 'xlsx.block') setTimeout(send, 15)
          else send()
        }
      })
      await keys(`${MODK}+ArrowDown`, `${MODK}+c`)
      await at('C30000')
      await holds(String(21 + 30_000))
      expect(v.errors).toEqual([])
      await v.ctx.close()
    }
  })

  test('Ctrl+Arrow and what is typed right after Undo go on from the cell Undo shows', async () => {
    for (const typing of [false, true]) {
      const { v, keys, ends } = await entering()
      await v.waitShown('C1', String(1 + 2 + 3 + 4 + 5 + 6 + 1))
      await v.clickCell('A1')
      await keys(`${MODK}+z`)
      if (!typing) {
        await keys(`${MODK}+ArrowDown`)
        // (the entry of A4 is taken back: from A4, now empty, the next filled cell)
        await ends('A5')
      } else {
        await v.page.keyboard.type('8')
        await keys('Enter')
        await ends('A5')
        await v.waitShown('A4', '8')
        expect(await v.shown('A1')).toBe('1')
      }
      expect(v.errors).toEqual([])
      await v.ctx.close()
    }
  })

  test('what is typed while Ctrl+Arrow waits is not dropped by a click or Escape that follows', async () => {
    for (const out of ['press', 'Escape'] as const) {
      const { v, keys, ends } = await entering()
      await keys(`${MODK}+ArrowDown`)
      await v.page.keyboard.type('77')
      await keys('Enter')
      if (out === 'press') await v.clickCell('B2')
      else await keys('Escape')
      await v.waitShown('A6', '77')
      await ends(out === 'press' ? 'B2' : 'A7')
      expect(v.errors).toEqual([])
      await v.ctx.close()
    }
  })

  test('what is typed while Ctrl+Arrow waits is entered where it was for, another sheet shown meanwhile', async () => {
    const { v, keys } = await entering('T')
    await keys(`${MODK}+ArrowDown`)
    await v.page.keyboard.type('77')
    await keys('Enter')
    await v.page.getByRole('tab', { name: 'T' }).click()
    await v.page.waitForTimeout(3000)
    await v.page.getByRole('tab', { name: 'S' }).click()
    await v.waitShown('A6', '77')
    expect(v.errors).toEqual([])
  })

  test('a drag begun while Undo is under way selects all it goes over', async () => {
    const { v, keys } = await entering()
    await v.waitShown('C1', String(1 + 2 + 3 + 4 + 5 + 6 + 1))
    const [from, to] = [await v.cellPoint('A1'), await v.cellPoint('A3')]
    await keys(`${MODK}+z`)
    await v.page.mouse.move(from.x, from.y)
    await v.page.mouse.down()
    await v.page.mouse.move(to.x, to.y, { steps: 3 })
    await v.page.mouse.up()
    await keys('Delete')
    for (const ref of ['A1', 'A2', 'A3']) await v.waitShown(ref, '')
    expect(v.errors).toEqual([])
  })

  test('a button of the toolbar pressed after something typed takes its turn after it', async () => {
    const { v, keys } = await entering()
    await keys(`${MODK}+ArrowDown`)
    await v.page.keyboard.type('77')
    await keys('Enter')
    await v.btn('Bold').click()
    await v.waitShown('A6', '77')
    await v.page.waitForTimeout(1000)
    const xml = await (await unzip(new Blob([(await v.save()).bytes]))).text('xl/worksheets/sheet1.xml')
    const style = (ref: string) => new RegExp(`<c r="${ref}"[^>]*? s="([1-9]\\d*)"`).test(xml)
    expect([style('A1'), style('A7')]).toEqual([false, true])
    expect(v.errors).toEqual([])
  })

  test('a save ends where a chart sheet is shown while something waits, and what was typed is saved', async () => {
    for (const typed of [false, true]) {
      const rows = Array.from({ length: 30_000 }, (_, i) => `<row r="${i + 1}">${i < 3 ? num(`A${i + 1}`, i + 1) : ''}<c r="C${i + 1}"><f>SUM($A$1:$A$6)+${i + 1}</f><v>0</v></c></row>`).join('')
      const blob = await chartBook('activeTab="3"', [{ name: 'S', rows }])
      const body = Buffer.from(await blob.arrayBuffer())
      const v = await viewer({ src: 'gen/chart.xlsx', name: 'chart.xlsx', editable: true, onSave: true }, { setup: (v) => v.page.route('**/gen/**', (r) => r.fulfill({ body })) })
      await v.page.locator('.de-cell').first().waitFor()
      await v.clickCell('A4')
      await v.page.keyboard.type('4')
      await v.page.keyboard.press('Enter')
      await v.waitShown('C1', '11')
      await v.clickCell('B2')
      await v.page.keyboard.press(`${MODK}+z`)
      if (typed) {
        await v.page.keyboard.type('987654')
        await v.page.keyboard.press('Enter')
      } else await v.page.keyboard.press('ArrowRight')
      await v.page.getByRole('tab', { name: 'Graph' }).click()
      await v.page.waitForTimeout(1500)
      const xml = await (await unzip(new Blob([(await v.save()).bytes]))).text('xl/worksheets/sheet4.xml')
      expect(xml.includes('<v>987654</v>')).toBe(typed)
      expect(v.errors).toEqual([])
      await v.ctx.close()
    }
  })

  test('Escape, or a press of the mouse, ends the wait', async () => {
    for (const out of ['Escape', 'press'] as const) {
      const { v, keys, ends } = await entering()
      await keys(`${MODK}+ArrowDown`, 'ArrowRight')
      if (out === 'press') await v.clickCell('B2')
      else await keys('Escape')
      // (the entry is in by then: what waited for it is not done)
      await v.page.waitForTimeout(4000)
      await ends(out === 'press' ? 'B2' : 'A1')
      expect(v.errors).toEqual([])
      await v.ctx.close()
    }
  })
})

test('"Copy cells" of the fill tag never takes back a step made after the fill', async () => {
  const { v } = await open(`<row r="1">${num('A1', 1)}</row><row r="2">${num('A2', 2)}</row>`)
  await v.selectRange('A1', 'A2')
  const handle = (await v.page.locator('.de-fill-handle').first().boundingBox())!
  const to = await v.cellPoint('A4')
  await v.page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2)
  await v.page.mouse.down()
  await v.page.mouse.move(to.x, to.y, { steps: 6 })
  await v.page.mouse.up()
  await v.waitShown('A4', '4')
  const tag = v.page.locator('.de-fill-tag')
  await tag.waitFor()
  await v.page.keyboard.press(`${MODK}+Alt+KeyM`)
  await v.page.locator('.de-cm-panel').waitFor()
  await v.page.keyboard.type('Check this')
  await v.page.keyboard.press(`${MODK}+Enter`)
  const cards = v.page.locator('.de-cm-card[data-thread]')
  await cards.first().waitFor()
  // (the comment is on A1, where the fill left the selection; the tag could only take it back. It goes once the comment
  // is written, which can be a moment after its card is there)
  await tag.waitFor({ state: 'detached', timeout: 5000 }).catch(() => {})
  if (await tag.count()) {
    await tag.focus()
    await v.page.keyboard.press('Enter')
    await v.page.getByRole('menuitem', { name: 'Copy cells' }).click()
    await v.page.waitForTimeout(1000)
  }
  expect(await cards.count()).toBe(1)
  expect(await v.shown('A4')).toBe('4')
  expect(v.errors).toEqual([])
})
