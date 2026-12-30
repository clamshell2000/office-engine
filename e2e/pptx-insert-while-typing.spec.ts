/** A shape put in while a text is being edited is what the next keys are for; the text is written before it (#1339) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const e = (px: number) => px * 9525
const sp = (id: number, x: number, text: string) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="${e(x)}" y="${e(60)}"/><a:ext cx="${e(300)}" cy="${e(80)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${text}</a:t></a:r></a:p></p:txBody></p:sp>`
const FILE = (() => {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + sp(10, 60, 'Questions') + sp(11, 500, 'Other') + xml.slice(xml.indexOf('</p:spTree>')))
  return Buffer.from(zipSync(z))
})()
/** `slow`: what changes a slide reaches the worker so many ms later; `lose`: a shape put in is refused */
async function open(slow = 0, lose = false, page?: string) {
  const v = await viewer(
    page ? {} : { src: 'gen/ins.pptx', editable: true, onSave: true },
    {
      page,
      setup: async (v) => {
        await v.page.route('**/gen/ins.pptx', (r) => r.fulfill({ body: FILE }))
        await v.page.addInitScript(hold, { slow, lose })
      },
    },
  )
  if (page)
    await v.page.evaluate(() => {
      const wc = document.getElementById('wc')!
      wc.style.height = '700px'
      wc.setAttribute('editable', '')
      wc.setAttribute('src', 'gen/ins.pptx')
    })
  await v.page.locator('.de-slide-frame [data-top="10"]').first().waitFor()
  return v
}
function hold({ slow, lose }: { slow: number; lose: boolean }) {
  if (!slow && !lose) return
  const post = Worker.prototype.postMessage
  let line = Promise.resolve()
  Worker.prototype.postMessage = function (this: Worker, m: unknown, ...more: never[]) {
    const s = (JSON.stringify(m) ?? '').slice(0, 300)
    const to = lose && s.includes('pptx.shapes') ? JSON.parse(JSON.stringify(m).replace('"insert"', '"none of these"').replace(/"pptx\.shapes"/, '"pptx.none"')) : m
    if (/pptx\.(shapes|none|setText)/.test(s)) line = line.then(() => new Promise((done) => setTimeout(done, slow)))
    line = line.then(() => post.call(this, to, ...more))
  }
}
/** the caret at the end of the text of the first box, and more typed there */
async function edit(v: Viewer, more = ' and answers') {
  await v.page.locator('.de-slide-frame [data-top="10"]').getByText('Questions').first().click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('End')
  await v.page.keyboard.type(more)
}
/** the texts of the shapes of slide 1, in the order they lie in */
const texts = (v: Viewer) => v.page.locator('.de-slide-frame[data-slide="1"] [data-top]').evaluateAll((els) => els.map((el) => (el.querySelector('.de-txt')?.textContent ?? '').replace(/\u200B/g, '')))
const until = (v: Viewer, want: string[]) =>
  v.page
    .waitForFunction((want) => JSON.stringify([...document.querySelectorAll('.de-slide-frame[data-slide="1"] [data-top]')].map((el) => (el.querySelector('.de-txt')?.textContent ?? '').replace(/\u200B/g, ''))) === want, JSON.stringify(want), { timeout: 5000 })
    .catch(async () => expect(await texts(v)).toEqual(want))

test('a rectangle or a diamond put in while typing takes the text that follows, and Delete', async () => {
  const v = await open()
  for (const name of ['Rectangle', 'Diamond']) {
    await edit(v, name === 'Diamond' ? '!' : ' and answers')
    const old = name === 'Diamond' ? 'Questions and answers!' : 'Questions and answers'
    await v.pick('Insert', name)
    await until(v, [old, 'Other', ''])
    await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
    await v.page.keyboard.type('Our plan')
    await until(v, [old, 'Other', 'Our plan'])
    // (the space did not scroll)
    expect(await v.page.locator('.de-slide-frame[data-slide="1"]').first().evaluate((el) => el.getBoundingClientRect().top)).toBeGreaterThan(0)
    await v.page.keyboard.press('Escape')
    await v.page.keyboard.press('Delete')
    await until(v, [old, 'Other'])
  }
  expect(v.errors).toEqual([])
})

test('Delete right after it removes the new shape; Undo takes back the shape, then what was typed before', async () => {
  const v = await open()
  await edit(v)
  await v.pick('Insert', 'Rectangle')
  await until(v, ['Questions and answers', 'Other', ''])
  await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  await v.page.keyboard.press('Delete')
  await until(v, ['Questions and answers', 'Other'])
  for (const want of [['Questions and answers', 'Other', ''], ['Questions and answers', 'Other'], ['Questions', 'Other']]) {
    await v.page.keyboard.press('ControlOrMeta+z')
    await until(v, want)
  }
  expect(v.errors).toEqual([])
})

/** what the file says after a save */
const saved = async (v: Viewer) => {
  await v.page.keyboard.press('Escape')
  const { engine } = await openFile((await v.save()).bytes)
  const model = (await engine.call('pptx.slide', [0])) as { els: { text?: { paras: { runs: { text: string }[] }[] } }[] }
  return model.els.map((x) => x.text?.paras.map((p) => p.runs.map((r) => r.text).join('')).join('\n') ?? '')
}
/** each a word that is typed, or a key */
const press = async (v: Viewer, keys: string[]) => {
  for (const k of keys) await (/^[A-Z][A-Za-z]+(\+|$)/.test(k) && !['Our', 'Or', 'We'].includes(k) ? v.page.keyboard.press(k) : v.page.keyboard.type(k))
}
const OLD = ['Questions and answers', 'Other']

test('what is typed while the new shape is on its way is in that one', async () => {
  const v = await open(700)
  const cases: [string, string[], string[]][] = [
    ['Rectangle', ['Our', 'Enter', 'plann', 'Backspace'], ['Our\nplan']],
    ['Text box', ['Our', ' plan'], ['Our plan']],
    ['Rectangle', ['Enter', 'Our'], ['Our']],
    ['Rectangle', ['Our', 'Escape', ' plan'], ['Our plan']],
    ['Rectangle', ['Or', 'ArrowLeft', 'u'], ['Our']],
    ['Text box', ['Or', 'ControlOrMeta+a', 'We', 'Enter'], ['We\n']],
  ]
  let old = OLD
  await edit(v)
  for (const [name, keys, want] of cases) {
    await edit(v, '')
    await v.pick('Insert', name)
    await press(v, keys)
    await until(v, [...old, ...want].map((t) => t.replace('\n', '')))
    expect(await saved(v)).toEqual([...old, ...want])
    old = [...old, ...want]
  }
  expect(v.errors).toEqual([])
}, 90_000)

test('a key for a shape, pressed on the way, does nothing to another one: the new shape is selected and takes the text', async () => {
  const v = await open(700)
  await edit(v)
  const others = () => v.page.locator('.de-slide-frame[data-slide="1"] [data-top]').evaluateAll((els) => JSON.stringify(els.slice(0, 2).map((el) => [el.outerHTML.replace(/\u200B/g, ''), el.getBoundingClientRect().toJSON()])))
  // (a key of the text or of a shape is not left to the browser, whose Ctrl+L or Ctrl+D is another thing)
  await v.page.evaluate(() => document.addEventListener('keydown', (e) => { if ((e.ctrlKey || e.metaKey || e.key === 'F3') && /^([bdgeljk=]|F3)$/i.test(e.key) && !e.defaultPrevented) (window as unknown as { __left: string[] }).__left.push(e.key) }))
  await v.page.evaluate(() => void ((window as unknown as { __left: string[] }).__left = []))
  let old = OLD
  let was = ''
  for (const keys of [['Tab'], ['Shift+Tab'], ['ControlOrMeta+a', 'ControlOrMeta+c', 'ControlOrMeta+x', 'Delete', 'Backspace'], ['ControlOrMeta+d', 'ControlOrMeta+g', 'ControlOrMeta+b', 'ControlOrMeta+y', 'F2', 'F4'], ['ControlOrMeta+e', 'ControlOrMeta+l', 'ControlOrMeta+j', 'ControlOrMeta+k', 'ControlOrMeta+=', 'Shift+F3'], ['Home', 'End', 'ArrowLeft', 'ArrowUp', 'ArrowRight', 'ArrowDown', 'Shift+ArrowRight', 'ControlOrMeta+ArrowDown', 'Escape']]) {
    for (const typed of ['', 'one']) {
      await v.pick('Insert', 'Rectangle')
      if (typed) await v.page.keyboard.type(typed)
      for (const k of keys) await v.page.keyboard.press(k)
      const kept = keys.includes('Delete') ? '' : typed
      await v.page.locator('.de-slide-frame[data-slide="1"] [data-top]').nth(old.length).waitFor()
      await v.page.locator('.de-shape-sel').waitFor()
      expect(await v.page.locator('.de-shape-type').count()).toBeLessThan(2)
      // (with a text open; on a shape that is only selected End goes to the last slide)
      if (kept) await v.page.keyboard.press('End')
      await v.page.keyboard.type('Q')
      old = [...old, `${kept}Q`]
      await until(v, old)
      await v.page.keyboard.press('Escape')
      await v.page.waitForTimeout(800)
      was ||= await others()
      expect(await others()).toBe(was)
    }
  }
  expect(await v.page.evaluate(() => (window as unknown as { __left: string[] }).__left)).toEqual([])
  expect(await saved(v)).toEqual(old)
  expect(v.errors).toEqual([])
}, 120_000)

test('Undo clicked on the way takes back what is typed, then the shape: the file has what the slide shows', async () => {
  const v = await open(700)
  await edit(v)
  await v.page.keyboard.press('Escape')
  const undo = v.page.locator('button[aria-label^="Undo"]').first()
  await v.page.waitForFunction(() => !document.querySelector<HTMLButtonElement>('button[aria-label^="Undo"]')?.disabled)
  await v.pick('Insert', 'Rectangle')
  await v.page.keyboard.type('one')
  await undo.click()
  await until(v, [...OLD, ''])
  await v.page.locator('.de-shape-sel').waitFor()
  await v.page.waitForTimeout(1500)
  expect(await texts(v)).toEqual([...OLD, ''])
  expect(await saved(v)).toEqual([...OLD, ''])
  await undo.click()
  await until(v, OLD)
  expect(await saved(v)).toEqual(OLD)
  expect(v.errors).toEqual([])
})

test('the slide list clicked on the way has the keyboard: the new shape is not selected beside it', async () => {
  const v = await open(700)
  await edit(v)
  await v.pick('Insert', 'Rectangle')
  await v.page.keyboard.type('Our')
  await v.page.locator('.de-thumb').first().click()
  await until(v, [...OLD, 'Our'])
  await v.page.waitForTimeout(500)
  expect(await v.page.evaluate(() => [document.querySelectorAll('.de-shape-sel, .de-shape-type, .de-txt-edit').length, !!document.activeElement?.closest('.de-thumbs')])).toEqual([0, true])
  expect(v.errors).toEqual([])
})

test('Save clicked while a word is composed in the new shape: the word is in the file, and typing goes on behind it', async () => {
  const v = await open(700)
  await edit(v)
  await v.pick('Insert', 'Rectangle')
  const ime = await v.page.context().newCDPSession(v.page)
  await ime.send('Input.imeSetComposition', { text: 'Việt', selectionStart: 4, selectionEnd: 4 })
  // (no new slide in the middle of a word)
  const slides = await v.page.locator('.de-thumb').count()
  await v.page.keyboard.press('ControlOrMeta+m')
  await until(v, [...OLD, ''])
  const { engine } = await openFile((await v.save()).bytes)
  const model = (await engine.call('pptx.slide', [0])) as { els: { text?: { paras: { runs: { text: string }[] }[] } }[] }
  expect(model.els.at(-1)?.text?.paras[0].runs[0]?.text).toBe('Việt')
  expect(await v.page.locator('.de-thumb').count()).toBe(slides)
  await v.page.keyboard.type(' Nam')
  await until(v, [...OLD, 'Việt Nam'])
  expect(await saved(v)).toEqual([...OLD, 'Việt Nam'])
  expect(v.errors).toEqual([])
})

test.each([['the page', undefined], ['<office-viewer>', 'embed.html']])('a field of the page around the viewer (%s) clicked meanwhile keeps the keyboard', async (_, page) => {
  const v = await open(700, false, page)
  await v.page.evaluate(() => {
    const field = document.createElement('input')
    field.id = 'host'
    field.style.cssText = 'position: fixed; top: 0; right: 0; z-index: 99'
    document.body.append(field)
  })
  // (a letter at a time, as a hand types: in a shadow root the caret comes a moment after the letter)
  const type = async (text: string) => {
    for (const c of text) {
      await v.page.keyboard.type(c)
      await v.page.waitForTimeout(150)
    }
  }
  await edit(v, '')
  await type('!')
  let old = ['Questions!', 'Other']
  for (const away of [true, false]) {
    await v.pick('Insert', 'Rectangle')
    await v.page.keyboard.type('Our')
    if (away) await v.page.locator('#host').click()
    await v.page.locator('.de-slide-frame[data-slide="1"] [data-top]').nth(old.length).waitFor()
    await v.page.locator('.de-shape-sel').waitFor()
    await v.page.waitForTimeout(300)
    await type(' plan')
    await v.page.waitForTimeout(1500)
    old = [...old, away ? 'Our' : 'Our plan']
    expect(await texts(v)).toEqual(old)
    expect(await v.page.locator('#host').inputValue()).toBe(' plan')
  }
  expect(v.errors).toEqual([])
})

test('two shapes put in one after the other each have what was typed after them', async () => {
  const v = await open(700)
  await edit(v)
  await v.pick('Insert', 'Rectangle')
  await v.page.keyboard.type('one')
  await v.pick('Insert', 'Diamond')
  await v.page.keyboard.type('two')
  await until(v, [...OLD, 'one', 'two'])
  await v.page.keyboard.type(' more')
  await until(v, [...OLD, 'one', 'two more'])
  expect(await saved(v)).toEqual([...OLD, 'one', 'two more'])
  expect(v.errors).toEqual([])
})

test('what an input method is composing when a shape is put in stays in its text; begun on the way, it is for the shape', async () => {
  const v = await open(700)
  await edit(v)
  const ime = await v.page.context().newCDPSession(v.page)
  await ime.send('Input.imeSetComposition', { text: 'かな', selectionStart: 2, selectionEnd: 2 })
  await v.pick('Insert', 'Rectangle')
  await ime.send('Input.imeSetComposition', { text: 'か', selectionStart: 1, selectionEnd: 1 })
  await until(v, ['Questions and answersかな', 'Other', ''])
  await ime.send('Input.insertText', { text: '仮名' })
  await until(v, ['Questions and answersかな', 'Other', '仮名'])
  expect(await saved(v)).toEqual(['Questions and answersかな', 'Other', '仮名'])
  expect(v.errors).toEqual([])
})

test('a word left mid-composition on a shape that is scrolled away does not hold up the next shape', async () => {
  const v = await open()
  await v.pick('Insert', 'Rectangle')
  await v.page.locator('.de-shape-sel').waitFor()
  const ime = await v.page.context().newCDPSession(v.page)
  await ime.send('Input.imeSetComposition', { text: 'ab', selectionStart: 2, selectionEnd: 2 })
  await v.page.locator('.de-slide-frame').first().hover()
  for (let i = 0; i < 8; i++) await v.page.mouse.wheel(0, 700)
  await v.page.locator('.de-shape-type').waitFor({ state: 'detached' })
  await v.pick('Insert', 'Diamond')
  await v.page.locator('.de-shape-sel').waitFor({ timeout: 5000 })
  expect(v.errors).toEqual([])
})

test('another text clicked meanwhile keeps the keys that follow; what was typed before is in the new shape', async () => {
  for (const name of ['Rectangle', 'Text box']) {
    const v = await open(700)
    await edit(v)
    await v.pick('Insert', name)
    await press(v, ['Our', 'Enter', 'plann', 'Backspace'])
    await v.page.locator('.de-slide-frame[data-slide="1"]').getByText('Other').first().click()
    await v.page.keyboard.press('End')
    await v.page.keyboard.type('s')
    await until(v, ['Questions and answers', 'Others', 'Ourplan'])
    await v.page.keyboard.type('!')
    await until(v, ['Questions and answers', 'Others!', 'Ourplan'])
    expect(await saved(v)).toEqual(['Questions and answers', 'Others!', 'Our\nplan'])
    expect(v.errors).toEqual([])
  }
})

test('another slide chosen meanwhile stays in view with the keyboard; what was typed before is in the new shape', async () => {
  const v = await open(700)
  await edit(v)
  await v.pick('Insert', 'Rectangle')
  await v.page.keyboard.type('Our')
  await v.page.locator('.de-thumb').nth(1).click()
  await v.page.waitForTimeout(2500)
  expect(await v.page.evaluate(() => [document.querySelectorAll('.de-shape-sel, .de-shape-type, .de-txt-edit').length, !!document.activeElement?.closest('.de-thumbs')])).toEqual([0, true])
  expect(await saved(v)).toEqual([...OLD, 'Our'])
  expect(v.errors).toEqual([])
})

test('a save while the shape is on its way has the text, the shape and what was typed for it', async () => {
  const v = await open(700)
  await edit(v)
  await v.pick('Insert', 'Rectangle')
  await v.page.keyboard.type('Our')
  await v.page.keyboard.press('ControlOrMeta+s')
  await v.waitEvent('save', 1)
  await v.page.keyboard.type(' plan')
  await until(v, [...OLD, 'Our plan'])
  await edit(v, '')
  await v.pick('Insert', 'Diamond')
  await v.page.keyboard.type('two')
  const { engine } = await openFile((await v.save()).bytes)
  const model = (await engine.call('pptx.slide', [0])) as { els: { text?: { paras: { runs: { text: string }[] }[] } }[] }
  expect(model.els.map((x) => x.text?.paras[0].runs.map((r) => r.text).join('') ?? '')).toEqual([...OLD, 'Our plan', 'two'])
  expect(v.errors).toEqual([])
})

test('a shape that cannot be put in: what was typed for it is gone with it, and the text before is whole', async () => {
  const v = await open(300, true)
  await edit(v)
  await v.pick('Insert', 'Rectangle')
  await press(v, ['Our', 'Enter', 'Delete'])
  // (the box that was selected before is so again)
  await v.page.locator('.de-shape-sel').waitFor()
  expect(await texts(v)).toEqual(OLD)
  await v.page.keyboard.type('!')
  await until(v, ['Questions and answers!', 'Other'])
  expect(await saved(v)).toEqual(['Questions and answers!', 'Other'])
})
