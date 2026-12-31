/** The rows of a slide's table on the screen are as high as in PowerPoint: merged cells (#1760), empty ones (#1652), and while the table is edited; it is as wide as its columns (#1781) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { openFile, SAMPLES, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const e = (px: number) => px * 9525
const NONE = ' marL="0" marR="0" marT="0" marB="0"'
const line = (w: number) => ['lnL', 'lnR', 'lnT', 'lnB'].map((s) => `<a:${s} w="${e(w)}"><a:solidFill><a:srgbClr val="0070C0"/></a:solidFill></a:${s}>`).join('')
const tc = (paras: string, at = '', pr = NONE, kids = '') => `<a:tc${at}><a:txBody><a:bodyPr/><a:lstStyle/>${paras}</a:txBody><a:tcPr${pr}>${kids}</a:tcPr></a:tc>`
/** `n` lines of 16 px */
const lines = (n: number) => '<a:p><a:r><a:rPr lang="en-US" sz="1000"/><a:t>x</a:t></a:r></a:p>'.repeat(n)
const empty = (sz: number) => `<a:p><a:endParaRPr lang="en-US" sz="${sz * 100}"/></a:p>`
const small = tc(empty(1))
const down = tc('<a:p/>', ' vMerge="1"')
const over = (rows: number, n: number) => tc(lines(n), ` rowSpan="${rows}"`)
/** `frame`: how wide its frame says it is, when that is not what its columns are together */
const table = (id: number, x: number, rows: [h: number, ...cells: string[]][], more = '', frame = 80 * (rows[0].length - 1)) => {
  const cols = rows[0].length - 1
  return (
    `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="T${id}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="${e(x)}" y="${e(40)}"/><a:ext cx="${e(frame)}" cy="${e(rows.reduce((n, r) => n + r[0], 0))}"/></p:xfrm>` +
    `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr${more}/><a:tblGrid>${`<a:gridCol w="${e(80)}"/>`.repeat(cols)}</a:tblGrid>` +
    `${rows.map(([h, ...cells]) => `<a:tr h="${e(h)}">${cells.join('')}</a:tr>`).join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`
  )
}

async function open(tree: string, setup?: (v: Viewer) => Promise<unknown>, editable = true): Promise<Viewer> {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + xml.slice(xml.indexOf('</p:spTree>')))
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/rows.pptx', editable, onSave: true }, {
    setup: async (v) => {
      await v.page.route('**/gen/rows.pptx', (r) => r.fulfill({ body: file }))
      await setup?.(v)
    },
  })
  await v.page.locator('.de-slide-frame[data-slide="1"] table').first().waitFor()
  return v
}

const shape = (v: Viewer, id: number) => v.page.locator(`.de-slide-frame[data-slide="1"] [data-top="${id}"]`)
/** the heights of the rows of table `id`, px of the slide */
const rowsOf = (v: Viewer, id: number) => shape(v, id).locator('table').evaluate((t) => [...(t as HTMLTableElement).rows].map((r) => +parseFloat(getComputedStyle(r).height).toFixed(1)))
const near = (a: number[], b: number[], by = 0.6) => {
  expect(a).toHaveLength(b.length)
  a.forEach((n, i) => expect(Math.abs(n - b[i]), `${a} for ${b}`).toBeLessThan(by))
}
/** the frame around the selected table, and the table, are as high */
const framed = async (v: Viewer, id: number) => {
  await v.page.waitForTimeout(50)
  const [frame, scale] = await v.page.locator('.de-shape-sel').evaluate((el) => [(el as HTMLElement).offsetHeight, el.getBoundingClientRect().height / (el as HTMLElement).offsetHeight])
  expect(scale).toBeGreaterThan(0)
  expect(Math.abs(frame - (await rowsOf(v, id)).reduce((a, b) => a + b, 0))).toBeLessThan(1)
}

test('what a merged cell needs goes to its last row, on the slide, in the list and on paper (#1760)', async () => {
  const v = await open(
    table(30, 20, [[32, over(2, 8), small], [32, down, small], [32, small, small]]) +
      table(31, 200, [[32, over(4, 10), small], [32, down, small], [32, down, small], [32, down, small], [32, small, small]]) +
      // (two that overlap: the one that ends first is first)
      table(32, 380, [[20, over(3, 8), small, small], [20, down, over(3, 12), small], [20, down, down, small], [20, small, down, small], [20, small, small, small]]) +
      // right-to-left, with thick lines, which take no room
      table(33, 640, [[32, tc(lines(8), ' rowSpan="2"', NONE, line(12)), tc(empty(1), '', NONE, line(12))], [32, down, tc(empty(1), '', NONE, line(12))], [32, tc(lines(3), '', NONE, line(12)), small]], ' rtl="1"'),
    (v) =>
      v.page.addInitScript(() => {
        new MutationObserver((ms) => {
          for (const n of ms.flatMap((m) => [...m.addedNodes])) {
            if (!(n instanceof HTMLIFrameElement)) continue
            const w = n.contentWindow!
            w.document.execCommand = () => false
            w.print = () => void ((window as any).__rows = [...w.document.querySelectorAll('.de-print-page')[0].querySelectorAll('table')].map((t) => [...t.rows].map((r) => parseFloat(w.getComputedStyle(r).height))))
          }
        }).observe(document, { childList: true, subtree: true })
      }),
  )
  const want = [[32, 96, 32], [32, 32, 32, 64, 32], [20, 20, 88, 84, 20], [32, 96, 48]]
  for (const [i, rows] of want.entries()) near(await rowsOf(v, 30 + i), rows)
  const list = await v.page.locator('.de-thumb').first().locator('table').evaluateAll((all) => all.map((t) => [...(t as HTMLTableElement).rows].map((r) => parseFloat(getComputedStyle(r).height))))
  expect(list).toHaveLength(4)
  list.forEach((rows, i) => near(rows, want[i]))
  await v.menu('Print')
  await v.page.waitForFunction(() => (window as any).__rows, null, { timeout: 30_000 })
  const paper = (await v.page.evaluate(() => (window as any).__rows)) as number[][]
  paper.forEach((rows, i) => near(rows, want[i]))
  expect(v.errors).toEqual([])
})

test('an empty cell is as high as the line that is typed in it (#1652)', async () => {
  const big = (sz: number, pr = NONE) => tc(empty(sz), '', pr)
  const v = await open(table(30, 20, [[20, big(40, ''), small], [20, big(30), big(30)], [32, big(14, ''), small]]))
  near(await rowsOf(v, 30), [73.6, 48, 32])
  await shape(v, 30).locator('td').first().click()
  await v.page.locator('.de-txt-edit').waitFor()
  near(await rowsOf(v, 30), [73.6, 48, 32])
  await v.page.keyboard.type('x')
  await v.page.waitForFunction(() => document.querySelector('.de-txt-edit')?.textContent === 'x')
  near(await rowsOf(v, 30), [73.6, 48, 32])
  expect(v.errors).toEqual([])
})

test('the rows go with the text of a merged cell as it is typed, and back with an undo; so does the frame', async () => {
  const v = await open(table(30, 20, [[32, over(2, 5), small, small], [32, down, over(2, 1), small], [32, small, down, small], [32, small, small, small]]))
  near(await rowsOf(v, 30), [32, 48, 32, 32])
  await shape(v, 30).locator('td').first().click()
  await v.page.locator('.de-txt-edit').waitFor()
  await v.page.keyboard.press('ControlOrMeta+End')
  for (let i = 0; i < 4; i++) await v.page.keyboard.press('Enter')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-txt-edit > div').length === 9)
  near(await rowsOf(v, 30), [32, 112, 32, 32])
  // (the text an input method has not given yet, which is on the page alone)
  const cdp = await v.ctx.newCDPSession(v.page)
  await cdp.send('Input.imeSetComposition', { text: 'one two three four five six', selectionStart: 27, selectionEnd: 27 })
  await v.page.waitForFunction(() => parseFloat(getComputedStyle(document.querySelectorAll<HTMLTableElement>('.de-slide-frame[data-slide="1"] table')[0].rows[1]).height) > 125)
  await cdp.send('Input.imeSetComposition', { text: '', selectionStart: 0, selectionEnd: 0 })
  await v.page.keyboard.press('Escape')
  await v.page.locator('.de-txt-edit').waitFor({ state: 'detached' })
  await v.page.waitForFunction(() => document.querySelectorAll('.de-slide-frame[data-slide="1"] td')[0].querySelectorAll('.de-txt > div').length === 9)
  near(await rowsOf(v, 30), [32, 112, 32, 32])
  await framed(v, 30)
  await v.page.keyboard.press('ControlOrMeta+z')
  await v.page.waitForFunction(() => document.querySelectorAll('.de-slide-frame[data-slide="1"] td')[0].querySelectorAll('.de-txt > div').length === 5)
  near(await rowsOf(v, 30), [32, 48, 32, 32])
  await framed(v, 30)
  expect(v.errors).toEqual([])
})

test('a table whose rows are higher than the file says is moved and resized from what is seen', async () => {
  const v = await open(table(30, 200, [[20, over(2, 6), small], [20, down, small], [20, small, small]]))
  const saved = async () => {
    const { engine } = await openFile((await v.save()).bytes)
    const { els } = (await engine.call('pptx.slide', [0])) as { els: { top?: number; rows?: { h: number }[]; box: { x: number; h: number } }[] }
    const t = els.find((x) => x.top === 30)!
    return { rows: t.rows!.map((r) => r.h), box: t.box }
  }
  await shape(v, 30).locator('td').nth(1).click()
  await v.page.keyboard.press('Escape')
  await framed(v, 30)
  // moved: the file goes on saying of its rows what it said
  await v.page.keyboard.press('ArrowRight')
  await v.page.waitForFunction(() => document.querySelector<HTMLElement>('.de-slide-frame[data-slide="1"] [data-top="30"]')!.style.left === '201px')
  const moved = await saved()
  near([...moved.rows, moved.box.x, moved.box.h], [20, 20, 20, 201, 60], 0.01)
  const drag = async (by: number) => {
    const scale = await shape(v, 30).evaluate((el) => el.getBoundingClientRect().width / (el as HTMLElement).offsetWidth)
    const at = (await v.page.locator('.de-h-s').boundingBox())!
    const [x, y] = [at.x + at.width / 2, at.y + at.height / 2]
    const was = (await rowsOf(v, 30)).reduce((a, b) => a + b, 0)
    await v.page.mouse.move(x, y)
    await v.page.mouse.down()
    await v.page.mouse.move(x, y + by * scale, { steps: 4 })
    await v.page.mouse.up()
    await v.page.waitForFunction((was) => Math.abs([...document.querySelector<HTMLTableElement>('.de-slide-frame[data-slide="1"] [data-top="30"] table')!.rows].reduce((n, r) => n + parseFloat(getComputedStyle(r).height), 0) - was) > 5, was)
    await framed(v, 30)
  }
  // (PowerPoint: 20, 76, 20 made 232 high are 40, 152, 40; here the text needs 96, and so are 20, 76, 20)
  near(await rowsOf(v, 30), [20, 76, 20])
  await drag(116)
  near(await rowsOf(v, 30), [40, 152, 40], 1)
  near((await saved()).rows, [40, 152, 40], 1)
  // much lower: scaled, and the last row of the merged cell keeps its text
  await drag(-202)
  const low = [5.2, 90.8, 5.2]
  near(await rowsOf(v, 30), low, 1)
  const t = await saved()
  near(t.rows, low, 1)
  expect(Math.abs(t.box.h - t.rows.reduce((a, b) => a + b, 0))).toBeLessThan(0.01)
  expect(v.errors).toEqual([])
})

test('a table is as wide as its columns, whatever its frame says: selected, aligned, moved and resized so (#1781)', async () => {
  const row = [40, tc(lines(1)), small, small] as [number, ...string[]]
  const v = await open(table(30, 100, [row, row], '', 90) + table(31, 500, [row], '', 400))
  const wide = (id: number) => shape(v, id).locator('table').evaluate((t) => (t as HTMLElement).offsetWidth)
  near([await wide(30), await wide(31)], [240, 240], 1.5)
  const saved = async () => {
    const xml = strFromU8(unzipSync(new Uint8Array((await v.save()).bytes))['ppt/slides/slide1.xml'])
    const t = xml.slice(xml.indexOf('name="T30"'), xml.indexOf('name="T31"'))
    const px = (re: RegExp) => [...t.matchAll(re)].map((m) => Math.round((Number(m[1]) / 9525) * 100) / 100)
    return { x: px(/<a:off x="(-?\d+)"/g)[0], cx: px(/<a:ext cx="(\d+)"/g)[0], cols: px(/<a:gridCol w="(\d+)"/g), rows: px(/<a:tr h="(\d+)"/g) }
  }
  const at = (left: string) => v.page.waitForFunction((l) => document.querySelector<HTMLElement>('.de-slide-frame[data-slide="1"] [data-top="30"]')!.style.left === l, left)
  await shape(v, 30).locator('td').first().click()
  await v.page.keyboard.press('Escape')
  const sel = () => v.page.locator('.de-shape-sel').evaluate((el) => (el as HTMLElement).offsetWidth)
  expect(await sel()).toBe(240)
  // moved: nothing but its place is written
  await v.page.keyboard.press('ArrowRight')
  await at('101px')
  expect(await saved()).toEqual({ x: 101, cx: 90, cols: [80, 80, 80], rows: [40, 40] })
  await v.page.locator('button[title="Align on slide"]').first().click()
  await v.page.getByRole('option', { name: 'Right' }).click()
  await v.page.waitForFunction(() => parseFloat(document.querySelector<HTMLElement>('.de-slide-frame[data-slide="1"] [data-top="30"]')!.style.left) > 200)
  const slide = await v.page.locator('.de-slide-frame[data-slide="1"] .de-slide-inner').evaluate((el) => parseFloat((el as HTMLElement).style.width))
  expect(Math.abs((await saved()).x + 240 - slide)).toBeLessThan(0.02)
  // dragged: from the width it is seen at
  await v.page.keyboard.press('ControlOrMeta+z')
  await at('101px')
  const scale = await shape(v, 30).evaluate((el) => el.getBoundingClientRect().width / (el as HTMLElement).offsetWidth)
  const h = (await v.page.locator('.de-h-e').boundingBox())!
  const [x, y] = [h.x + h.width / 2, h.y + h.height / 2]
  await v.page.mouse.move(x, y)
  await v.page.mouse.down()
  await v.page.mouse.move(x + 60 * scale, y, { steps: 4 })
  await v.page.mouse.up()
  await v.page.waitForFunction(() => document.querySelector<HTMLElement>('.de-slide-frame[data-slide="1"] [data-top="30"] table')!.offsetWidth > 250)
  const t = await saved()
  near([t.cx, ...t.cols], [300, 100, 100, 100], 1.5)
  near(t.rows, [40, 40], 0.01)
  expect(Math.abs((await sel()) - t.cx)).toBeLessThan(1)
  expect(v.errors).toEqual([])
})

test('a copy of slides that are shown, not edited, has no line for each empty cell', async () => {
  const says = (t: string) => tc(`<a:p><a:r><a:rPr lang="en-US" sz="1000"/><a:t>${t}</a:t></a:r></a:p>`)
  const v = await open(table(30, 100, [[20, says('one'), small, small], [20, small, small, says('two')]]) + table(31, 500, [[20, says('three'), small]]), undefined, false)
  await v.ctx.grantPermissions(['clipboard-read', 'clipboard-write'])
  await v.page.locator('.de-slide-frame[data-slide="1"]').click()
  await v.page.keyboard.press('ControlOrMeta+a')
  await v.page.keyboard.press('ControlOrMeta+c')
  const text = await v.page.evaluate(() => navigator.clipboard.readText())
  expect(text.split('\n').slice(0, 3)).toEqual(['one', 'two', 'three'])
  expect(v.errors).toEqual([])
})
