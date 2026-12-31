/**
 * Editing round a float that takes no room: its character is in the text and nothing of it is there to see, so the keys
 * pass over it, Backspace and Delete select it before they delete it, and a click selects it where it is drawn.
 */
import { describe, expect, test } from 'bun:test'
import { bareDocx, wordPart, type DocxParts } from '../test/docx-builder'
import { anchor, floatBox, floatParts, floatPicture, type Anchor } from '../test/floats-fixtures'
import { documentXml, geom, ln, picture, solid, wsp } from '../test/shapes-fixtures'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (...runs: string[]) => `<w:p>${runs.join('')}</w:p>`
/** a picture at the right of the page, clear of the text */
const pic = (a: Partial<Anchor> = {}) => floatPicture({ w: 3, h: 2, hRel: 'page', x: 14, vRel: 'paragraph', y: 0, ...a })

async function open(body: string, params: Record<string, string | boolean> = {}) {
  const blob = await bareDocx(body, (await floatParts()) as DocxParts)
  const v = await viewer({ editable: true, onSave: true, ...params }, { wait: false })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'f.docx' }), b64)
  await v.ready('docx')
  await v.page.locator('.de-pages .de-float').first().waitFor()
  await v.edit()
  await v.page.waitForTimeout(300)
  return v
}

const FLOATS = '.de-pages .de-float:not(.de-float-mark)'
const floats = (v: Viewer) => v.page.locator(FLOATS).count()
const selected = (v: Viewer) => v.page.locator('.de-img-sel').count()

/** the paragraphs' texts, without what floats hold */
const texts = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll('.de-pages .de-page-body [data-pa]')].map((el) => {
      const c = el.cloneNode(true) as HTMLElement
      c.querySelectorAll('.de-float').forEach((f) => f.replaceChildren())
      return c.textContent!.replace(/\u200b/g, '')
    }),
  )

/** the caret: its paragraph, and how much of its text is before it */
const caret = (v: Viewer) =>
  v.page.evaluate(() => {
    const s = getSelection()!
    const node = s.focusNode!
    const el = (node.nodeType === 1 ? (node as Element) : node.parentElement!).closest<HTMLElement>('[data-pa]')
    if (!el) return 'none'
    const r = document.createRange()
    r.setStart(el, 0)
    r.setEnd(node, s.focusOffset)
    const c = r.cloneContents()
    c.querySelectorAll('.de-float').forEach((f) => f.replaceChildren())
    return `${el.dataset.pa}:${c.textContent!.replace(/\u200b/g, '').length}`
  })

/** puts the caret at `o` of the text of paragraph `pa` */
async function at(v: Viewer, pa: number | string, o: number) {
  await v.page.evaluate(
    ([pa, o]) => {
      const el = document.querySelector<HTMLElement>(`.de-pages [data-pa="${pa}"]`)!
      const walk = document.createTreeWalker(el, NodeFilter.SHOW_TEXT)
      let left = o
      let last: Text | null = null
      for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null) {
        if (n.parentElement!.closest('.de-float') || n.data === '\u200b') continue
        last = n
        if (left <= n.length) break
        left -= n.length
      }
      el.closest<HTMLElement>('[contenteditable=true]')!.focus()
      getSelection()!.collapse(last ?? el, last ? Math.min(left, last.length) : 0)
    },
    [pa, o] as const,
  )
  await v.page.waitForTimeout(100)
}

/** puts the caret at the end of paragraph `pa`, after what stands there */
async function atEnd(v: Viewer, pa: number) {
  await at(v, pa, 0)
  await v.page.evaluate((pa) => {
    const el = document.querySelector<HTMLElement>(`.de-pages [data-pa="${pa}"]`)!
    getSelection()!.collapse(el, el.childNodes.length)
  }, pa)
  await v.page.waitForTimeout(100)
}

async function press(v: Viewer, key: string) {
  await v.page.keyboard.press(key)
  await v.page.waitForTimeout(120)
}

const undo = (v: Viewer) => press(v, process.platform === 'darwin' ? 'Meta+z' : 'Control+z')

/** selects the float by a click on it */
async function choose(v: Viewer, i: number) {
  const r = (await v.page.locator(FLOATS).nth(i).boundingBox())!
  await v.page.mouse.click(r.x + r.width / 2, r.y + r.height / 2)
  await v.page.waitForTimeout(200)
  expect(await selected(v)).toBe(1)
}

describe('the character of a float in the text', () => {
  test('the arrows go from one paragraph beside a float to the next and back, and into a table before it', async () => {
    const tall = pic({ wrap: '<wp:wrapSquare wrapText="bothSides"/>', hRel: 'column', x: 0, y: 0, h: 5 })
    const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${p(run(text))}</w:tc>`
    const table = (tblpPr = '') => `<w:tbl><w:tblPr>${tblpPr}<w:tblW w:w="4500" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell('tt')}</w:tr></w:tbl>`
    for (const [body, stops] of [
      [p(tall, run('ab')) + p(run('cd')) + p() + p(run('ef')), ['0:0', '0:1', '0:2', '1:0', '1:1', '1:2', '2:0', '3:0', '3:1', '3:2']],
      // (one line high above the text of the paragraph after it, which begins with a block then)
      [p(run('ab'), pic({ wrap: '<wp:wrapTopAndBottom/>', y: 0.6, h: 1 })) + p(run('cd')), ['0:0', '0:1', '0:2', '1:0', '1:1', '1:2']],
      [table('<w:tblpPr w:leftFromText="100" w:rightFromText="100" w:vertAnchor="text" w:horzAnchor="margin" w:tblpY="1"/>') + p(run('cd')) + p(pic({ y: 4 }), run('ef')), ['0.0.0.0:0', '0.0.0.0:1', '0.0.0.0:2', '1:0', '1:1', '1:2', '2:0', '2:1', '2:2']],
    ] as const) {
      const v = await open(body)
      expect(await v.page.locator('.de-pages .de-wrap').count()).toBeGreaterThan(0)
      await at(v, stops[0].split(':')[0], 0)
      const right = [await caret(v)]
      for (const _ of stops.slice(1)) {
        await press(v, 'ArrowRight')
        right.push(await caret(v))
      }
      expect(right).toEqual([...stops])
      const left = [await caret(v)]
      for (const _ of stops.slice(1)) {
        await press(v, 'ArrowLeft')
        left.push(await caret(v))
      }
      expect(left).toEqual([...stops].reverse())
      // (the selection grows over the edge as well, and what is typed then goes where the caret is seen)
      const last = stops.at(-1)!.split(':')[0]
      await at(v, last, 0)
      await press(v, 'Shift+ArrowLeft')
      await press(v, 'Shift+ArrowLeft')
      const chosen = await v.page.evaluate(() => getSelection()!.toString().replace(/[\s\u200b]/g, ''))
      expect(chosen.length).toBe(stops.at(-4) === '2:0' ? 0 : 1)
      await at(v, last, 0)
      await press(v, 'ArrowLeft')
      await v.page.keyboard.type('Q')
      await v.page.waitForTimeout(200)
      expect((await texts(v)).join('|')).toMatch(/Q\|(cd|ef)$/)
      expect(v.errors).toEqual([])
      await v.ctx.close()
    }
  })

  test('the arrows keep the order of the text in a row that a page cuts, beside a float in one of its cells', async () => {
    const lines = (name: string) => Array.from({ length: 12 }, (_, i) => p(run(`${name}${i}`))).join('')
    const float = pic({ wrap: '<wp:wrapSquare wrapText="bothSides"/>', hRel: 'column', x: 0, y: 0, w: 1, h: 1 })
    const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${text}</w:tc>`
    const table = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cell(lines('a'))}${cell(p(run('b'), float, run('c')) + lines('d'))}</w:tr></w:tbl>`
    const v = await open(Array.from({ length: 40 }, () => p(run('f'))).join('') + table)
    // (both pages of the row are drawn)
    await v.page.setViewportSize({ width: 1600, height: 2600 })
    await v.page.locator('.de-pages [data-pa="40.0.0.11"]').waitFor()
    const parts = await v.page.locator('.de-pages [data-pa^="40.0.0."]').evaluateAll((all) => all.map((x) => x.closest('.de-page')!.getAttribute('data-page')))
    expect(new Set(parts).size).toBe(2)
    const step = async (from: string, o: number, key: string) => {
      await at(v, from, o)
      await press(v, key)
      return caret(v)
    }
    // (on from the last paragraph the first cell has on the first page: to its next one, not into the cell beside it)
    const cut = parts.lastIndexOf(parts[0])
    const last = `40.0.0.${cut}`
    expect(await step(last, `a${cut}`.length, 'ArrowRight')).toBe(`40.0.0.${cut + 1}:0`)
    await v.page.keyboard.type('Q')
    await v.page.waitForTimeout(200)
    expect((await texts(v)).join('|')).toContain(`|Qa${cut + 1}|`)
    // (back from the start of the second cell: to the end of the first one, which is on the next page)
    const end = (await v.page.locator('.de-pages [data-pa="40.0.0.11"]').innerText()).length
    expect(await step('40.0.1.0', 0, 'ArrowLeft')).toBe(`40.0.0.11:${end}`)
    expect(v.errors).toEqual([])
  })

  test('the arrows pass over it: every press moves the caret', async () => {
    // (float in the middle of a text, at its start, at its end, and alone in a paragraph)
    const v = await open(p(run('ab'), pic(), run('cd')) + p(pic({ y: 3 }), run('ef')) + p(run('gh'), pic({ y: 3 })) + p(pic({ y: 4 })) + p(run('ij')))
    expect(await floats(v)).toBe(4)
    await at(v, 0, 0)
    const right = [await caret(v)]
    for (let i = 0; i < 14; i++) {
      await press(v, 'ArrowRight')
      right.push(await caret(v))
    }
    expect(right).toEqual(['0:0', '0:1', '0:2', '0:3', '0:4', '1:0', '1:1', '1:2', '2:0', '2:1', '2:2', '3:0', '4:0', '4:1', '4:2'])
    const left = [await caret(v)]
    for (let i = 0; i < 14; i++) {
      await press(v, 'ArrowLeft')
      left.push(await caret(v))
    }
    expect(left).toEqual([...right].reverse())
    // down and up, a line at a time; Home and End
    await at(v, 0, 0)
    const down = [await caret(v)]
    for (let i = 0; i < 4; i++) {
      await press(v, 'ArrowDown')
      down.push((await caret(v)).split(':')[0])
    }
    expect(down).toEqual(['0:0', '1', '2', '3', '4'])
    for (let i = 3; i >= 0; i--) {
      await press(v, 'ArrowUp')
      expect((await caret(v)).split(':')[0]).toBe(`${i}`)
    }
    await at(v, 2, 0)
    // (on a Mac the keys of the line are those with Command)
    const [home, end] = process.platform === 'darwin' ? ['Meta+ArrowLeft', 'Meta+ArrowRight'] : ['Home', 'End']
    await press(v, end)
    expect(await caret(v)).toBe('2:2')
    await press(v, home)
    expect(await caret(v)).toBe('2:0')
    expect(v.errors).toEqual([])
  })

  test('typing beside it goes where the caret is, and the float stays', async () => {
    const v = await open(p(run('ab'), pic(), run('cd')) + p(pic({ y: 3 })) + p(run('gh'), pic({ y: 3 })))
    await at(v, 0, 2)
    await v.page.keyboard.type('x')
    await at(v, 1, 0)
    await v.page.keyboard.type('y')
    await at(v, 2, 2)
    await press(v, 'End')
    await v.page.keyboard.type('z')
    await v.page.waitForTimeout(200)
    expect(await texts(v)).toEqual(['abxcd', 'y', 'ghz'])
    expect(await floats(v)).toBe(3)
    expect(v.errors).toEqual([])
  })

  test('Backspace and Delete act on the text beside it: the float stays', async () => {
    const v = await open(p(run('abcd ef'), pic(), run('gh')) + p(run('end')))
    await at(v, 0, 7)
    await press(v, 'Delete')
    expect(await texts(v)).toEqual(['abcd efh', 'end'])
    await press(v, 'Backspace')
    expect(await texts(v)).toEqual(['abcd eh', 'end'])
    // (from behind it too)
    await at(v, 0, 7)
    await press(v, 'Backspace')
    expect(await texts(v)).toEqual(['abcd e', 'end'])
    expect([await floats(v), await selected(v)]).toEqual([1, 0])
    await undo(v)
    expect(await texts(v)).toEqual(['abcd eh', 'end'])
    expect(v.errors).toEqual([])
  })

  test('the same beside two floats, and beside one behind a field or a picture in the line', async () => {
    const field = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'
    for (const [before, gone] of [[pic({ y: 2.5 }), 'b'], [picture(), ''], [field, '']] as const) {
      const v = await open(p(run('ab'), before, pic({ x: 8 }), run('cd')) + p(run('end')))
      const all = await floats(v)
      const images = () => v.page.locator('.de-pages [data-pa="0"] img').count()
      const drawn = await images()
      // the caret before "cd", behind the floats
      await v.page.evaluate(() => {
        const walk = document.createTreeWalker(document.querySelector('.de-pages [data-pa="0"]')!, NodeFilter.SHOW_TEXT)
        for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null) if (n.data === 'cd') (document.querySelector<HTMLElement>('.de-pages')!.focus(), getSelection()!.collapse(n, 0))
      })
      await press(v, 'Backspace')
      expect(await floats(v)).toBe(all)
      // (what stands before the floats goes: the letter, the picture in the line, the field)
      if (gone) expect((await texts(v))[0]).toBe('acd')
      else expect(await images()).toBeLessThanOrEqual(drawn)
      await press(v, 'Delete')
      expect((await texts(v))[0]).toBe(gone ? 'ad' : 'abd')
      expect(await floats(v)).toBe(all)
      expect(v.errors).toEqual([])
      await v.ctx.close()
    }
  })

  test('a float between the caret and the end of a paragraph counts as nothing', async () => {
    const v = await open(p(run('ab'), pic()) + p(pic({ y: 3 })) + p(pic({ y: 4 }), run('cd')))
    // the start of the third, behind its float: the paragraphs are joined, the float goes along
    await at(v, 2, 0)
    await press(v, 'Backspace')
    expect(await texts(v)).toEqual(['ab', 'cd'])
    // a paragraph that holds only a float joins the one before
    await press(v, 'Backspace')
    expect(await texts(v)).toEqual(['abcd'])
    expect(await floats(v)).toBe(3)
    await v.page.keyboard.type('!')
    await v.page.waitForTimeout(200)
    expect(await texts(v)).toEqual(['ab!cd'])
    await undo(v)
    await undo(v)
    await undo(v)
    // and Delete from before one joins what is behind it
    await atEnd(v, 0)
    await press(v, 'Delete')
    expect(await texts(v)).toEqual(['ab', 'cd'])
    expect(await floats(v)).toBe(3)
    expect(v.errors).toEqual([])
  })

  test('a word and a line are deleted round it', async () => {
    const v = await open(p(run('one two'), pic(), run('three')) + p(run('end')))
    await at(v, 0, 12)
    const mac = process.platform === 'darwin'
    await press(v, mac ? 'Alt+Backspace' : 'Control+Backspace')
    expect(await texts(v)).toEqual(['one ', 'end'])
    expect(await floats(v)).toBe(1)
    await undo(v)
    await at(v, 0, 4)
    await press(v, mac ? 'Alt+Delete' : 'Control+Delete')
    expect(await texts(v)).toEqual(['one ', 'end'])
    expect(await floats(v)).toBe(1)
    if (mac) {
      await undo(v)
      await at(v, 0, 12)
      await press(v, 'Meta+Backspace')
      expect(await texts(v)).toEqual(['', 'end'])
      expect(await floats(v)).toBe(1)
    }
    expect(v.errors).toEqual([])
  })

  /** Ctrl+K as it is on a Mac: from the caret to the end of the line, or the end of the paragraph alone */
  const restOfLine = async (v: Viewer) => {
    const cdp = await v.ctx.newCDPSession(v.page)
    // (a key that nothing else is on: Ctrl+K, which does this on a Mac, asks for a link elsewhere)
    const key = { key: 'F20', code: 'F20', windowsVirtualKeyCode: 131 }
    await cdp.send('Input.dispatchKeyEvent', { type: 'rawKeyDown', ...key, commands: ['deleteToEndOfParagraph'] })
    await cdp.send('Input.dispatchKeyEvent', { type: 'keyUp', ...key })
    await cdp.detach()
    await v.page.waitForTimeout(150)
  }

  test('the rest of a line is deleted, not what floats there; at the end of a paragraph the next one is joined', async () => {
    // (the float at the start of the next paragraph, at the caret, at the end, alone in both, before a line break)
    const cases: [body: string, pa: number, o: number, want: string[], floats: number][] = [
      [p(run('one')) + p(pic(), run('two')) + p(run('end')), 0, 3, ['onetwo', 'end'], 1],
      [p(run('one')) + p(pic(), run('two')) + p(run('end')), 1, 0, ['one', '', 'end'], 1],
      [p(run('one '), pic(), run('two')) + p(run('end')), 0, 2, ['on', 'end'], 1],
      [p(run('one'), pic()) + p(run('two')) + p(run('end')), 0, 3, ['onetwo', 'end'], 1],
      [p(pic()) + p(pic({ y: 3 })) + p(run('end')), 0, 0, ['', 'end'], 2],
      [p(pic(), run('one'), '<w:r><w:br/></w:r>', run('two')) + p(run('end')), 0, 0, ['two', 'end'], 1],
    ]
    for (const [body, pa, o, want, n] of cases) {
      const v = await open(body)
      const before = await texts(v)
      await at(v, pa, o)
      await restOfLine(v)
      expect(await texts(v)).toEqual(want)
      expect(await floats(v)).toBe(n)
      await undo(v)
      expect(await texts(v)).toEqual(before)
      expect(v.errors).toEqual([])
      await v.ctx.close()
    }
  }, 60_000)

  test('a range that holds it deletes it, and it is cut and pasted with its text', async () => {
    const v = await open(p(run('ab'), pic(), run('cd')) + p(run('end')))
    await at(v, 0, 1)
    await press(v, 'Shift+ArrowRight')
    await press(v, 'Shift+ArrowRight')
    const mod = process.platform === 'darwin' ? 'Meta' : 'Control'
    await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
    await press(v, `${mod}+x`)
    expect(await floats(v)).toBe(0)
    expect(await texts(v)).toEqual(['ad', 'end'])
    await at(v, 1, 3)
    await press(v, `${mod}+v`)
    await v.page.waitForTimeout(400)
    expect(await floats(v)).toBe(1)
    expect(await texts(v)).toEqual(['ad', 'endbc'])
    await undo(v)
    expect(await floats(v)).toBe(0)
    await undo(v)
    expect(await floats(v)).toBe(1)
    expect(await texts(v)).toEqual(['abcd', 'end'])
    expect(v.errors).toEqual([])
  })

  test('with Suggesting on the keys mark the text beside it, and it stays', async () => {
    const v = await open(p(run('ab'), pic()) + p(run('end')))
    await v.btn('Track changes').click()
    await atEnd(v, 0)
    await press(v, 'Backspace')
    expect(await v.page.locator('.de-pages [data-pa="0"] [data-tc]').count()).toBeGreaterThan(0)
    expect([await floats(v), await selected(v)]).toEqual([1, 0])
    // selected, it is deleted as a picture in the line is: it stays, marked, until that is accepted
    const struck = () => v.page.locator(`${FLOATS}[data-tc="del"]`).count()
    expect(await struck()).toBe(0)
    await choose(v, 0)
    await press(v, 'Delete')
    expect([await floats(v), await struck()]).toEqual([1, 1])
    await undo(v)
    expect([await floats(v), await struck()]).toEqual([1, 0])
    expect(v.errors).toEqual([])
  })

  test('an input method composing beside it loses nothing', async () => {
    const v = await open(p(run('ab'), pic()) + p(pic({ y: 3 })) + p(run('end')))
    const cdp = await v.ctx.newCDPSession(v.page)
    const compose = async (steps: string[], done: string) => {
      for (const s of steps) await cdp.send('Input.imeSetComposition', { text: s, selectionStart: s.length, selectionEnd: s.length })
      await cdp.send('Input.insertText', { text: done })
      await v.page.waitForTimeout(400)
    }
    await at(v, 0, 2)
    await press(v, 'End')
    await compose(['n', 'ni'], '你')
    await at(v, 1, 0)
    await compose(['h', 'ha'], '好')
    expect(await texts(v)).toEqual(['ab你', '好', 'end'])
    expect(await floats(v)).toBe(2)
    expect(v.errors).toEqual([])
  })
})

describe('a click on a float', () => {
  const middle = async (v: Viewer, i = 0) => {
    const r = (await v.page.locator(FLOATS).nth(i).boundingBox())!
    return { x: r.x + r.width / 2, y: r.y + r.height / 2 }
  }

  test('one in front is selected, also over text; one behind where no text lies over it', async () => {
    const long = 'words of a line that is long enough to go under the pictures of this page '.repeat(3)
    const v = await open(
      p(run(long)) +
        p(pic({ hRel: 'column', x: 1, y: -1 }), pic({ behind: true, y: 5 }), floatBox({ w: 3, h: 2, hRel: 'page', x: 2, vRel: 'page', y: 12, behind: true }, ['boxed'])) +
        p(pic({ behind: true, hRel: 'column', x: 9, y: -2 })) +
        p(run(long)),
    )
    // in front, over the text
    const front = await middle(v)
    await v.page.mouse.click(front.x, front.y)
    await v.page.waitForTimeout(200)
    expect(await selected(v)).toBe(1)
    expect(await v.page.locator('.de-img-h').count()).toBe(8)
    // behind, on the empty part of the page
    for (const i of [1, 2]) {
      await at(v, 3, 0)
      expect(await selected(v)).toBe(0)
      const free = await middle(v, i)
      await v.page.mouse.click(free.x, free.y)
      await v.page.waitForTimeout(200)
      expect(await selected(v)).toBe(1)
      // (a text box has a frame and no handles)
      expect(await v.page.locator('.de-img-h').count()).toBe(i === 1 ? 8 : 0)
    }
    // behind the text: the click is for the text
    const over = (await v.page.locator(FLOATS).nth(3).boundingBox())!
    // a place where a line of the first paragraph lies on the picture
    const under = await v.page.evaluate((f) => {
      const r = document.createRange()
      r.selectNodeContents(document.querySelector('.de-pages [data-pa="0"]')!)
      for (const l of r.getClientRects()) {
        const [x, y] = [f.x + f.width / 2, l.y + l.height / 2]
        if (l.x < x && l.right > x && y > f.y && y < f.y + f.height) return { x, y }
      }
      return null!
    }, over)
    await at(v, 1, 0)
    await v.page.mouse.click(under.x, under.y)
    await v.page.waitForTimeout(200)
    expect(await selected(v)).toBe(0)
    // with Alt it is for the picture, and a press that moves for the text again
    await v.page.keyboard.down('Alt')
    await v.page.mouse.click(under.x, under.y)
    await v.page.keyboard.up('Alt')
    await v.page.waitForTimeout(200)
    expect(await selected(v)).toBe(1)
    const frame = (await v.page.locator('.de-img-sel').boundingBox())!
    expect(Math.abs(frame.x - over.x) + Math.abs(frame.y - over.y)).toBeLessThan(4)
    await v.page.mouse.click(under.x, under.y)
    await v.page.waitForTimeout(200)
    expect(await selected(v)).toBe(0)
    // and the menu of the text has it, but where there is none behind
    const item = v.page.getByRole('menuitem', { name: 'Select object behind the text' })
    await v.page.mouse.click(under.x, under.y, { button: 'right' })
    await item.click()
    await v.page.waitForTimeout(200)
    expect(await selected(v)).toBe(1)
    await v.page.mouse.click(under.x, under.y, { button: 'right' })
    await v.page.getByRole('menuitem').first().waitFor()
    // (it is selected)
    expect(await item.count()).toBe(0)
    await v.page.getByRole('menuitem', { name: 'Delete image' }).click()
    await v.page.waitForTimeout(200)
    expect(await floats(v)).toBe(3)
    const line = (await v.page.locator('.de-pages [data-pa="3"]').boundingBox())!
    await v.page.mouse.click(line.x + 5, line.y + 5, { button: 'right' })
    await v.page.getByRole('menuitem').first().waitFor()
    expect(await item.count()).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('its handles resize it from where it is drawn; Delete deletes it', async () => {
    const v = await open(p(run('text '), pic({ hRel: 'column', x: 2, y: 2 })) + p(run('end')))
    const c = await middle(v)
    await v.page.mouse.click(c.x, c.y)
    await v.page.waitForTimeout(200)
    const before = (await v.page.locator(FLOATS).boundingBox())!
    const frame = (await v.page.locator('.de-img-sel').boundingBox())!
    expect(Math.abs(frame.x - before.x) + Math.abs(frame.y - before.y)).toBeLessThan(4)
    const handle = (await v.page.locator('.de-img-se').boundingBox())!
    await v.page.mouse.move(handle.x + handle.width / 2, handle.y + handle.height / 2)
    await v.page.mouse.down()
    await v.page.mouse.move(handle.x + 80, handle.y + 60, { steps: 5 })
    const during = (await v.page.locator('.de-img-sel').boundingBox())!
    const img = (await v.page.locator(`${FLOATS} img`).boundingBox())!
    expect(Math.abs(during.x - frame.x) + Math.abs(during.y - frame.y)).toBeLessThan(1)
    expect(Math.abs(img.x - before.x) + Math.abs(img.y - before.y)).toBeLessThan(1)
    await v.page.mouse.up()
    await v.page.waitForTimeout(500)
    const after = (await v.page.locator(FLOATS).boundingBox())!
    expect(after.width).toBeGreaterThan(before.width + 40)
    expect(Math.abs(after.x - before.x) + Math.abs(after.y - before.y)).toBeLessThan(1)
    const now = (await v.page.locator('.de-img-sel').boundingBox())!
    expect(Math.abs(now.width - after.width)).toBeLessThan(4)
    await press(v, 'Delete')
    expect(await floats(v)).toBe(0)
    await undo(v)
    expect(await floats(v)).toBe(1)
    expect(v.errors).toEqual([])
  })
})

describe('a float on paper and in a web page', () => {
  test('is where the page on screen has it on paper, and by its paragraph in a web page', async () => {
    const v = await open(p(run('one')) + p(run('two '), pic({ hRel: 'margin', x: 4, y: 3 }), pic({ hRel: 'page', x: 2, vRel: 'page', y: 20, behind: true })) + p(run('three')))
    const boxes = (root: string) =>
      `[...document.querySelectorAll('${root} .de-float img')].map((i) => { const r = i.getBoundingClientRect(); const p = i.closest('.de-page-inner').getBoundingClientRect(); const z = p.width / i.closest('.de-page-inner').offsetWidth; return [Math.round((r.left - p.left) / z), Math.round((r.top - p.top) / z), Math.round(r.width / z)] })`
    const screen = (await v.page.evaluate(boxes('.de-pages'))) as number[][]
    expect(screen.length).toBe(2)
    const { text } = await v.downloadAs('Web page')
    const web = await v.ctx.newPage()
    await web.setViewportSize({ width: 1280, height: 800 })
    await web.setContent(text)
    // (the web page reflows: each stands by its paragraph, the first at its offsets from the margin and the paragraph)
    const there = await web.evaluate(() => [...document.querySelectorAll('.de-flow-float')].map((f) => {
      const [r, p] = [f.querySelector('img')!.getBoundingClientRect(), f.closest('.de-p')!.getBoundingClientRect()]
      return { x: r.left - p.left, y: r.top - p.top, w: r.width, behind: getComputedStyle(f).zIndex }
    }))
    expect(there.map((f) => Math.sign(Number(f.behind)))).toEqual([1, -1])
    const cm = 96 / 2.54
    expect(Math.abs(there[0].x - 4 * cm)).toBeLessThanOrEqual(2)
    expect(Math.abs(there[0].y - 3 * cm)).toBeLessThanOrEqual(2)
    expect(Math.abs(there[0].w - screen[0][2])).toBeLessThanOrEqual(1)
    await v.page.evaluate((b) => {
      const made = new MutationObserver((list) => {
        for (const m of list) for (const n of m.addedNodes) if (n instanceof HTMLIFrameElement) {
          const w = n.contentWindow as any
          w.document.execCommand = () => false
          w.print = () => ((window as any).__printed = w.eval(b))
        }
      })
      made.observe(document.body, { childList: true })
    }, boxes('body'))
    await v.menu(/^Print/)
    await v.page.waitForFunction(() => (window as any).__printed, null, { timeout: 30_000 })
    const printed = (await v.page.evaluate(() => (window as any).__printed)) as number[][]
    for (let i = 0; i < 2; i++) for (let k = 0; k < 3; k++) expect(Math.abs(printed[i][k] - screen[i][k])).toBeLessThanOrEqual(2)
    expect(v.errors).toEqual([])
  })
})

describe('a saved file', () => {
  test('keeps the anchor when the text beside its character is edited', async () => {
    const v = await open(p(run('ab'), pic(), run('cd')) + p(run('end')))
    await at(v, 0, 0)
    await v.page.keyboard.type('x')
    await v.page.waitForTimeout(200)
    const saved = await v.save()
    const xml = await documentXml(new Blob([saved.bytes]))
    expect(xml).toContain('<wp:anchor')
    expect(xml).toContain('relativeFrom="page"')
  })
})



describe('a selected float is an object', () => {
  const inline = () => picture()
  const field = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>'
  const keys = ['Delete', 'Backspace', 'Enter', 'Shift+Enter', ...(process.platform === 'darwin' ? ['Meta+Backspace', 'Alt+Delete', 'Control+d'] : ['Control+Backspace', 'Control+Delete'])]
  for (const [name, before, others] of [
    ['another float', pic({ y: 2.5 }), 1],
    ['a picture in the line', inline(), 0],
    ['a field', field, 0],
  ] as const)
    test(`every key acts on it, ${name} before it`, async () => {
      const v = await open(p(run('ab'), before, pic({ x: 8 }), run('cd')) + p(run('end')))
      const all = await floats(v)
      expect(all).toBe(1 + others)
      const paragraphs = () => v.page.locator('.de-pages .de-page-body [data-pa]').count()
      for (const key of keys) {
        await choose(v, others)
        await press(v, key)
        if (key.endsWith('Enter')) {
          expect([key, await floats(v)]).toEqual([key, all])
          if (key === 'Enter') expect(await paragraphs()).toBe(3)
          else expect(await v.page.locator('.de-pages [data-pa="0"]').textContent()).toContain('\n')
        } else expect([key, await floats(v)]).toEqual([key, all - 1])
        await undo(v)
        expect([key, await floats(v), await paragraphs()]).toEqual([key, all, 2])
      }
      await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
      await choose(v, others)
      await press(v, process.platform === 'darwin' ? 'Meta+x' : 'Control+x')
      expect(await floats(v)).toBe(all - 1)
      expect(v.errors).toEqual([])
    })

  test('a range that holds a float shows it, and Shift+click on one extends the selection', async () => {
    const v = await open(p(run('words before the picture'), pic({ x: 2, y: 1 }), run(' and words after it')) + p(run('end')))
    const held = () => v.page.locator('.de-float[data-held]').count()
    await at(v, 0, 22)
    expect(await held()).toBe(0)
    await press(v, 'Shift+ArrowRight')
    await press(v, 'Shift+ArrowRight')
    await press(v, 'Shift+ArrowRight')
    expect(await held()).toBe(1)
    await at(v, 0, 2)
    expect(await held()).toBe(0)
    const r = (await v.page.locator(FLOATS).boundingBox())!
    await v.page.keyboard.down('Shift')
    await v.page.mouse.click(r.x + r.width / 2, r.y + r.height / 2)
    await v.page.keyboard.up('Shift')
    await v.page.waitForTimeout(200)
    expect(await selected(v)).toBe(0)
    expect(await v.page.evaluate(() => getSelection()!.toString().length)).toBeGreaterThan(10)
    expect(v.errors).toEqual([])
  })

  test('in a cell of turned text it stands in the line, and is a picture in the line to the keys', async () => {
    const cell = (body: string, tcPr = '') => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/>${tcPr}</w:tcPr>${body}</w:tc>`
    const table = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="3000"/></w:trPr>${cell(p(run('ab'), floatPicture({ w: 1, h: 1 }), run('cd')), '<w:textDirection w:val="btLr"/>')}${cell(p(run('x')))}</w:tr></w:tbl>`
    const v = await open(table + p(run('end'), pic()))
    const turned = v.page.locator('.de-pages [data-pa="0.0.0.0"]')
    expect(await turned.locator('img').count()).toBe(1)
    // (not by the arrow keys: which of them goes along a turned line is the system's)
    await at(v, '0.0.0.0', 2)
    // (Delete takes what stands after the caret, the picture, at once)
    await press(v, 'Delete')
    expect(await turned.locator('img').count()).toBe(0)
    expect(v.errors).toEqual([])
  })
})

describe('text and links in floats', () => {
  const box = (content: string, a: Partial<Anchor> = {}) =>
    anchor(`<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">${wsp(geom('rect') + solid('FFFFCC') + ln('000000'), `<wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx>`)}</a:graphicData>`, { w: 6, h: 3, hRel: 'page', x: 10, ...a })

  test('a press on the text of a box is for the text, one beside it selects the box', async () => {
    const v = await open(p(box(p(run('Box words here')))) + p(run('end')))
    const r = (await v.page.locator(FLOATS).boundingBox())!
    const word = await v.page.evaluate(() => {
      const t = document.createTreeWalker(document.querySelector('.de-float .de-tbox')!, NodeFilter.SHOW_TEXT).nextNode()!
      const range = document.createRange()
      range.setStart(t, 0)
      range.setEnd(t, 3)
      const b = range.getBoundingClientRect()
      return { x: b.x + b.width / 2, y: b.y + b.height / 2 }
    })
    await v.page.mouse.dblclick(word.x, word.y)
    await v.page.waitForTimeout(200)
    expect((await v.page.evaluate(() => getSelection()!.toString())).trim()).toBe('Box')
    expect(await selected(v)).toBe(0)
    for (const key of ['Backspace', 'Delete']) await press(v, key)
    await v.page.keyboard.type('q')
    await v.page.waitForTimeout(200)
    expect(await floats(v)).toBe(1)
    expect(await v.page.locator('.de-float .de-tbox').innerText()).toBe('Box words here')
    // the empty part of the box
    await v.page.mouse.click(r.x + r.width / 2, r.y + r.height - 8)
    await v.page.waitForTimeout(200)
    expect(await selected(v)).toBe(1)
    await press(v, 'Delete')
    expect(await floats(v)).toBe(0)
    expect(v.errors).toEqual([])
  })

  test('a link in a float of a header is clicked', async () => {
    const code = (c: string) => `<w:r><w:fldChar w:fldCharType="${c}"/></w:r>`
    const link = p(code('begin'), '<w:r><w:instrText> HYPERLINK "https://example.com/" </w:instrText></w:r>', code('separate'), run('link in the head'), code('end'))
    const head = p(box(link, { vRel: 'page', y: 0.5, h: 1.5 }))
    const blob = await bareDocx(p(run('body')), {
      files: { 'word/h1.xml': wordPart('hdr', head) },
      rels: '<Relationship Id="h1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="h1.xml"/>',
      sectPr: '<w:headerReference w:type="default" r:id="h1"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567"/>',
    })
    const v = await viewer({}, { wait: false })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'f.docx' }), b64)
    await v.ready('docx')
    const a = v.page.locator('.de-hf .de-float a')
    await a.waitFor()
    await v.page.waitForTimeout(300)
    const r = (await a.boundingBox())!
    expect(await v.page.evaluate(([x, y]) => !!document.elementFromPoint(x!, y!)?.closest('a'), [r.x + 5, r.y + r.height / 2])).toBe(true)
  })
})

describe('a picture behind the whole page', () => {
  const page = () => floatPicture({ w: 21, h: 29.7, hRel: 'page', x: 0, vRel: 'page', y: 0, behind: true })

  test('a click where no text stands selects it, a drag from there selects text', async () => {
    const v = await open(p(page(), run('This certifies that the text is here')) + p(run('and a second line of it')))
    const line = (await v.page.locator('.de-pages [data-pa="0"]').boundingBox())!
    // in the left margin, beside the first line, to the middle of the second
    const second = (await v.page.locator('.de-pages [data-pa="1"]').boundingBox())!
    await v.page.mouse.move(line.x - 40, line.y + 8)
    await v.page.mouse.down()
    await v.page.mouse.move(second.x + 80, second.y + second.height / 2, { steps: 5 })
    await v.page.mouse.up()
    await v.page.waitForTimeout(200)
    expect(await selected(v)).toBe(0)
    expect(await v.page.evaluate(() => getSelection()!.toString())).toContain('certifies')
    await v.page.mouse.click(line.x - 40, second.y + 200)
    await v.page.waitForTimeout(200)
    expect(await selected(v)).toBe(1)
    expect(v.errors).toEqual([])
  })
})

describe('a float drawn pages from its character', () => {
  test('a click on it scrolls nothing and its frame is drawn', async () => {
    for (const lines of [60, 400]) {
      // one paragraph over several pages, the anchor at its end: the float is on the first of them
      const v = await open(p(run('word '.repeat(lines * 14)), pic({ vRel: 'page', y: 3 })) + p(run('end')))
      const top = () => v.page.evaluate(() => document.querySelector('.de-scroll')!.scrollTop)
      expect(await top()).toBe(0)
      await choose(v, 0)
      await v.page.waitForTimeout(500)
      expect(await top()).toBe(0)
      expect(await selected(v)).toBe(1)
      const [a, b] = [(await v.page.locator('.de-img-sel').boundingBox())!, (await v.page.locator(FLOATS).boundingBox())!]
      expect(Math.abs(a.x - b.x) + Math.abs(a.y - b.y)).toBeLessThan(4)
      await press(v, 'Delete')
      expect(await floats(v)).toBe(0)
      await v.ctx.close()
    }
  }, 120_000)
})
