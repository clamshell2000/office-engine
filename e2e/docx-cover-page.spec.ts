/**
 * Floats of a page over one another in the order the file says, and boxes as high as their text: on screen as in the
 * PDF of the same file, and in the web page.
 */
import { describe, expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { FIT_LEAST } from '../src/core/ooxml'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, para, wordPart, type DocxParts } from '../test/docx-builder'
import { floatBox, floatShape, type Anchor } from '../test/floats-fixtures'
import { buildFont } from '../test/font-tables'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser({ args: ['--font-render-hinting=none'] })

const CODES = Array.from({ length: 95 }, (_, i) => 0x20 + i)
const FONT = buildFont({ family: 'Line Test', advances: [500, ...CODES.map((c) => (c === 32 ? 250 : 380 + ((c * 67) % 290)))], chars: CODES.map((c, i) => [c, i + 1]), hhea: [930, -240, 90], win: [930, 240], typo: [930, -240, 90] })
const PX = 96 / 2.54
const A4 = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/>'
const p = (run: string) => `<w:p>${run}</w:p>`
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`

async function open(body: string, parts: DocxParts = {}, params: Record<string, string | number | boolean> = {}, tall = 1500) {
  const blob = await bareDocx(body, { rPrDefault: '<w:rFonts w:ascii="Line Test" w:hAnsi="Line Test" w:cs="Line Test"/><w:sz w:val="22"/>', sectPr: A4, ...parts })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const pages = await docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: new FontBook([{ family: 'Line Test', src: FONT }]), part: async (n) => (pkg.has(n) ? new Uint8Array(await (await pkg.blob(n)).arrayBuffer()) : null) })
  const bytes = Buffer.from(await blob.arrayBuffer())
  const v = await viewer(
    { src: 'gen/cover.docx', editable: true, fonts: JSON.stringify([{ family: 'Line Test', src: 'gen/line.ttf' }]), ...params },
    { viewport: { width: 1500, height: tall }, setup: (v) => v.ctx.route('**/gen/**', (route) => route.fulfill({ body: route.request().url().endsWith('.ttf') ? Buffer.from(FONT) : bytes, contentType: 'application/octet-stream' })) },
  )
  // (the pages past the view are not drawn)
  await v.page.waitForFunction((n) => document.querySelectorAll('.de-pages .de-page-inner').length >= n, Math.min(pages.length, Math.ceil(tall / 1420)))
  await v.page.waitForTimeout(400)
  return { v, pages }
}

/** the color at points (px of the page) of what is on screen: a picture of it, not what the styles say */
async function colors(v: Viewer, points: [number, number][]): Promise<string[]> {
  const png = await v.page.locator('.de-pages .de-page').first().screenshot()
  return v.page.evaluate(
    async ([src, points, paper]) => {
      const img = await createImageBitmap(await (await fetch(`data:image/png;base64,${src}`)).blob())
      const c = document.createElement('canvas')
      c.width = img.width
      c.height = img.height
      const g = c.getContext('2d')!
      g.drawImage(img, 0, 0)
      const k = img.width / paper
      return points.map(([x, y]) => [...g.getImageData(Math.round(x * k), Math.round(y * k), 1, 1).data.slice(0, 3)].join())
    },
    [png.toString('base64'), points, 21 * PX] as const,
  )
}

/** where a point (cm) of the first page is on screen, as wide as that shows it */
async function onScreen(v: Viewer, x: number, y: number): Promise<[number, number]> {
  const page = (await v.page.locator('.de-pages .de-page').first().boundingBox())!
  return [page.x + (x / 21) * page.width, page.y + (y / 21) * page.width]
}

/** what covers a point of a page of the PDF, of the rectangles it is filled with: the last one drawn */
function covering(items: DrawItem[], [x, y]: [number, number]): string {
  let on = ''
  const walk = (list: DrawItem[], dx: number, dy: number) => {
    for (const i of list) {
      if (i.t === 'group') walk(i.items, dx + (i.transform?.[4] ?? 0), dy + (i.transform?.[5] ?? 0))
      else if (i.t === 'path' && i.fill?.t === 'color') {
        const [xs, ys] = [i.d.flatMap((s) => ('x' in s ? [s.x + dx] : [])), i.d.flatMap((s) => ('y' in s ? [s.y + dy] : []))]
        const { r, g, b } = i.fill.color
        if (x > Math.min(...xs) && x < Math.max(...xs) && y > Math.min(...ys) && y < Math.max(...ys)) on = [r, g, b].join()
      }
    }
  }
  walk(items, 0, 0)
  return on
}

const RED = '224,102,102'
const BLUE = '109,158,235'
const hex = (c: string) => c.split(',').map((n) => Number(n).toString(16).padStart(2, '0')).join('')

describe('floats over one another', () => {
  /** the two of case `i`, of which `a` is first in the file; where they overlap */
  const place = (i: number) => [1.5 + (i % 4) * 4.6, 3 + Math.floor(i / 4) * 4] as const
  const shape = (i: number, color: string, off: number, a: Partial<Anchor>) => floatShape({ w: 2.4, h: 1.8, hRel: 'page', x: place(i)[0] + off, vRel: 'page', y: place(i)[1] + off, ...a }, 'rect', hex(color))
  const point = (i: number): [number, number] => [(place(i)[0] + 1.7) * PX, (place(i)[1] + 1.4) * PX]
  const square = '<wp:wrapSquare wrapText="bothSides"/>'

  test('as the file says, on screen, in the PDF, zoomed and in the web page', async () => {
    const cases: [Partial<Anchor>, Partial<Anchor>, string][] = [
      [{ z: 300 }, { z: 100 }, RED],
      [{ z: 100 }, { z: 300 }, BLUE],
      [{ z: 100 }, { z: 100 }, BLUE],
      [{ z: 300, behind: true }, { z: 100, behind: true }, RED],
      [{ z: 900, behind: true }, { z: 1 }, BLUE],
      [{ z: 300, wrap: square }, { z: 100 }, RED],
      [{ z: 251660288 }, { z: 251659264 }, RED],
      [{ z: 4e9 }, { z: 3e9 }, BLUE],
    ]
    const first = cases.map(([a], i) => shape(i, RED, 0, a)).join('')
    const second = cases.map(([, b], i) => shape(i, BLUE, 1, b)).join('')
    const points = cases.map((_, i) => point(i))
    const want = cases.map((c) => c[2])
    const errors: string[] = []
    for (const zoom of [1, 1.5]) {
      // (the second of each in a paragraph of its own)
      const { v, pages } = await open(p(first + run('one')) + p(run('two') + second), {}, { zoom })
      expect(points.map((at) => covering(pages[0].items, at))).toEqual(want)
      expect(await colors(v, points)).toEqual(want)
      errors.push(...v.errors)
    }
    // two that stand by their paragraph in a web page, too
    const { v: w } = await open(p(floatShape({ w: 3, h: 2, z: 300 }, 'rect', hex(RED)) + floatShape({ w: 3, h: 2, x: 1, y: 0.5, z: 100 }, 'rect', hex(BLUE)) + run('text')) + para('end'))
    const { text } = await w.downloadAs('Web page')
    const web = await w.ctx.newPage()
    await web.setContent(text)
    const over = await web.evaluate(() => {
      const [a, b] = [...document.querySelectorAll<HTMLElement>('.de-flow-float')]
      return Number(getComputedStyle(a).zIndex) > Number(getComputedStyle(b).zIndex)
    })
    expect(over).toBe(true)
    expect([...errors, ...w.errors]).toEqual([])
  })

  test('those of a header and a footer are under the body', async () => {
    const parts: DocxParts = {
      files: {
        'word/header1.xml': wordPart('hdr', p(shape(0, RED, 0, { z: 300 }) + shape(1, RED, 0, { z: 100 }) + shape(2, RED, 0, { z: 900 }) + shape(3, RED, 0, { z: 900, wrap: square }))),
        'word/footer1.xml': wordPart('ftr', p(shape(0, BLUE, 1, { z: 100 }) + shape(1, BLUE, 1, { z: 300 }))),
      },
      rels: ['header', 'footer'].map((k) => `<Relationship Id="r${k}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${k}" Target="${k}1.xml"/>`).join(''),
      types: ['header', 'footer'].map((k) => `<Override PartName="/word/${k}1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${k}+xml"/>`).join(''),
      sectPr: `<w:headerReference w:type="default" r:id="rheader"/><w:footerReference w:type="default" r:id="rfooter"/>${A4}`,
    }
    const { v, pages } = await open(p(shape(2, BLUE, 1, { z: 1, behind: true }) + shape(3, BLUE, 1, { z: 1, behind: true }) + run('text')), parts)
    const points = [0, 1, 2, 3].map(point)
    const want = [RED, BLUE, BLUE, BLUE]
    expect(points.map((at) => covering(pages[0].items, at))).toEqual(want)
    // (on screen the footer is over the header where one of each meet, as in the first)
    expect(await colors(v, points.slice(1))).toEqual(want.slice(1))
    expect(v.errors).toEqual([])
  })

  const SHADE = '204,255,204'
  const shaded = (inner: string, extra = '') => `<w:p><w:pPr>${extra}<w:shd w:val="clear" w:color="auto" w:fill="${hex(SHADE)}"/></w:pPr>${inner}</w:p>`

  test('the shading of a header: over what is behind its text, under its other floats and all of the body', async () => {
    // (each stands 0.1 cm down a line of its own, far enough right of the words)
    const by = (x: number, color: string, a: Partial<Anchor>) => floatShape({ w: 2, h: 1, hRel: 'page', x, y: 0.1, ...a }, 'rect', hex(color))
    const parts: DocxParts = {
      files: { 'word/header1.xml': wordPart('hdr', shaded(by(6, RED, { z: 5, wrap: square }) + by(9, RED, { z: 5 }) + by(12, RED, { z: 900, behind: true }) + '<w:r><w:rPr><w:sz w:val="72"/></w:rPr><w:t>i</w:t></w:r>')) },
      rels: '<Relationship Id="rheader" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
      types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
      sectPr: `<w:headerReference w:type="default" r:id="rheader"/>${A4}`,
    }
    const { v, pages } = await open(p(floatShape({ w: 2, h: 1, hRel: 'page', x: 15, vRel: 'page', y: 1.1, z: 1, behind: true }, 'rect', hex(BLUE)) + run('text')), parts)
    const points = [7, 10, 13, 16].map((x): [number, number] => [x * PX, 1.5 * PX])
    const want = [RED, RED, SHADE, BLUE]
    expect(points.map((at) => covering(pages[0].items, at))).toEqual(want)
    expect(await colors(v, points)).toEqual(want)
    // the header is still what a double click there is for
    await v.page.mouse.dblclick(...(await onScreen(v, 7, 1.5)))
    await v.page.locator('.de-hfd').waitFor()
    expect(v.errors).toEqual([])
  })

  test('a picture behind the whole page, in a header or in a footer, is under the text of both and under the body', async () => {
    const page = floatShape({ w: 21, h: 29.7, hRel: 'page', x: 0, vRel: 'page', y: 0, z: 9, behind: true }, 'rect', hex(BLUE))
    const logo = floatShape({ w: 2, h: 1, hRel: 'page', x: 1, vRel: 'page', y: 12, z: 5, behind: true }, 'rect', hex(RED))
    // Of the body, all with lower numbers: a picture behind its text, and a shape over the text that covers half of one
    // of the header or footer. Another one of that reaches from the first line of the body to below it.
    const [PIC, OVER] = ['147,196,125', '255,217,102']
    const at = (x: number, y: number, w: number, h: number) => ({ w, h, hRel: 'page', x, vRel: 'page', y }) as const
    const body = floatShape({ ...at(14, 17, 2, 1), z: 3, behind: true }, 'rect', hex(PIC)) + floatShape({ ...at(4, 20, 3, 1), z: 4 }, 'rect', hex(OVER))
    const over = floatShape({ ...at(2, 20, 3, 1), z: 900 }, 'rect', hex(RED)) + floatShape({ ...at(16, 2, 2, 1.5), z: 901 }, 'rect', hex(RED))
    // (the other of the two with nothing behind its text, and with something)
    for (const [one, other] of [['header', ''], ['footer', ''], ['header', p(logo)], ['footer', p(logo)]]) {
      const parts: DocxParts = {
        files: Object.fromEntries(['header', 'footer'].map((k) => [`word/${k}1.xml`, wordPart(k === 'header' ? 'hdr' : 'ftr', (one === k ? p(page + over) : other) + shaded(run(k)))])),
        rels: ['header', 'footer'].map((k) => `<Relationship Id="r${k}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${k}" Target="${k}1.xml"/>`).join(''),
        types: ['header', 'footer'].map((k) => `<Override PartName="/word/${k}1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${k}+xml"/>`).join(''),
        sectPr: `<w:headerReference w:type="default" r:id="rheader"/><w:footerReference w:type="default" r:id="rfooter"/>${A4}`,
      }
      const { v, pages } = await open(p(body) + shaded(run('text')), parts)
      // (the last line of the header, of the body and of the footer; and between them)
      const lines = await v.page.evaluate(() => {
        const page = document.querySelector('.de-page')!.getBoundingClientRect()
        return ['.de-hf:not(:last-child)', '.de-page-body', '.de-hf:last-child'].map((part) => {
          const r = [...document.querySelectorAll(`${part} .de-p`)].at(-1)!.getBoundingClientRect()
          return ((r.top + r.height / 2 - page.top) / page.width) * 21
        })
      })
      const spots = [...lines.map((y) => [15, y]), [17, lines[1]], [17, 2.2], [15, 15], [15, 17.5], [3, 20.5], [4.5, 20.5]]
      const points = spots.map(([x, y]): [number, number] => [x * PX, y * PX])
      const want = [SHADE, SHADE, SHADE, SHADE, RED, BLUE, PIC, RED, OVER]
      expect(points.map((at) => covering(pages[0].items, at))).toEqual(want)
      expect(await colors(v, points)).toEqual(want)
      expect(v.errors).toEqual([])
    }
  })

  test('one in a floating table is in the same order as those of the page', async () => {
    const cell = '<w:shd w:val="clear" w:color="auto" w:fill="FFE599"/>'
    const CELL = '255,229,153'
    const table = (x: number, y: number, inner: string) =>
      `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="0" w:rightFromText="0" w:vertAnchor="page" w:horzAnchor="page" w:tblpX="${Math.round(x * 567)}" w:tblpY="${Math.round(y * 567)}"/><w:tblW w:w="2268" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="2268"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="1701" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="2268" w:type="dxa"/>${cell}</w:tcPr>${p(inner + run('c'))}</w:tc></w:tr></w:tbl>`
    // (in a cell 4 x 3 cm large, 1 cm in; the one of the page covers the right half of it)
    const inCell = (z: number, behind = false) => floatShape({ w: 2, h: 1, x: 1, y: 1, z, behind }, 'rect', hex(BLUE))
    const onPage = (x: number, y: number, z: number) => floatShape({ w: 2, h: 1, hRel: 'page', x: x + 2, vRel: 'page', y: y + 1.2, z }, 'rect', hex(RED))
    const spots: [number, number][] = [[3, 4], [10, 4], [3, 9], [3, 14]]
    const body =
      p(run('first ') + onPage(...spots[0], 5) + onPage(...spots[1], 1000)) +
      table(...spots[0], inCell(1000)) + p(run('a')) + table(...spots[1], inCell(5)) + p(run('b')) + table(...spots[2], inCell(5, true)) + p(run('c')) +
      table(...spots[3], inCell(5))
    const rest = Array.from({ length: 30 }, () => run('beside the table'))
    const inside = ([x, y]: [number, number], dx: number, dy: number): [number, number] => [(x + dx) * PX, (y + dy) * PX]
    const points = [inside(spots[0], 2.5, 1.6), inside(spots[1], 2.5, 1.6), inside(spots[2], 1.5, 1.5), inside(spots[3], 0.5, 2.6), inside(spots[3], 3.5, 0.6), inside(spots[3], 1.5, 1.5)]
    const want = [BLUE, RED, CELL, CELL, CELL, BLUE]
    const { v, pages } = await open(body + rest.map(p).join(''))
    expect(points.map((at) => covering(pages[0].items, at))).toEqual(want)
    expect(await colors(v, points)).toEqual(want)
    // nor does the shading of what stands beside them cover them
    const { v: w } = await open(body + rest.map((r) => shaded(r)).join(''))
    expect(await colors(w, points)).toEqual(want)
    expect([...v.errors, ...w.errors]).toEqual([])
  })

  test('the footnotes: over what is behind the text, under what is in front of it; a press beside them is for the text', async () => {
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const parts: DocxParts = {
      files: {
        'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="1">${shaded(run('a note ').repeat(3))}</w:footnote>`),
        'word/footer1.xml': wordPart('ftr', para('footer words')),
      },
      rels: `<Relationship Id="rFn" Type="${R}/footnotes" Target="footnotes.xml"/><Relationship Id="rfooter" Type="${R}/footer" Target="footer1.xml"/>`,
      types: ['footnotes', 'footer'].map((k, i) => `<Override PartName="/word/${k}${i || ''}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${k}+xml"/>`).join(''),
      sectPr: `<w:footerReference w:type="default" r:id="rfooter"/>${A4}`,
    }
    // (the note is the last line above the margin of 2 cm; each stands across it)
    const across = (color: string, x: number, behind: boolean) => floatShape({ w: 3, h: 2, hRel: 'page', x, vRel: 'page', y: 26.5, z: 5, behind }, 'rect', hex(color))
    const text = `${run('text with a note')}<w:r><w:footnoteReference w:id="1"/></w:r>`
    const points: [number, number][] = [10, 15].map((x) => [x * PX, 27.45 * PX])
    for (const [floats, want] of [[across(BLUE, 9, true), [SHADE, SHADE]], [across(RED, 14, false), [SHADE, RED]], [across(BLUE, 9, true) + across(RED, 14, false), [SHADE, RED]]] as const) {
      const { v, pages } = await open(p(floats + text) + para('last line'), parts)
      expect(points.map((at) => covering(pages[0].items, at))).toEqual([...want])
      expect(await colors(v, points)).toEqual([...want])
      await v.edit()
      const box = (await v.page.locator('.de-page-notes').first().boundingBox())!
      const [left] = await onScreen(v, 0.6, 0)
      const [right] = await onScreen(v, 20.5, 0)
      for (const [x, word] of [[left, 'ab'], [right, 'cd']] as const) {
        await v.page.locator('.de-page-body [data-pa="0"]').click({ position: { x: 5, y: 5 } })
        await v.page.waitForTimeout(500)
        await v.page.mouse.click(x, box.y + box.height / 2)
        await v.page.keyboard.type(word)
        await v.page.waitForFunction((w) => document.querySelector('.de-page-body [data-pa="1"]')!.textContent!.includes(w), word, { timeout: 5000 })
      }
      expect(v.errors).toEqual([])
    }
  })

  test('the pointer takes the one on top: of two behind the text, and the width of a column over a float', async () => {
    const behind = (color: string, z: number, off: number) => floatShape({ w: 4, h: 3, hRel: 'page', x: 10 + off, vRel: 'page', y: 20 + off, z, behind: true }, 'rect', hex(color))
    const grid = `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${`<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${para('cell')}${para('')}</w:tc>`.repeat(2)}</w:tr></w:tbl>`
    const { v } = await open(p(behind(RED, 900, 0) + behind(BLUE, 100, 1) + floatShape({ w: 4, h: 3, hRel: 'page', x: 5.3, vRel: 'page', y: 2.6, z: 900 }, 'rect', 'FFE599') + run('text')) + grid + para('end'))
    await v.edit()
    const handle = (await v.page.locator('.de-col-resize').first().boundingBox())!
    expect(await v.page.evaluate(([x, y]) => document.elementFromPoint(x, y)!.className, [handle.x + handle.width / 2, handle.y + handle.height / 2])).toBe('de-col-resize')
    // where both are: the red one goes, though it is before the other in the file
    await v.page.mouse.click(...(await onScreen(v, 12.5, 22)))
    await v.page.locator('.de-img-sel').waitFor()
    await v.page.keyboard.press('Delete')
    await v.page.waitForFunction(() => document.querySelectorAll('.de-float[data-behind]').length === 1)
    expect(await colors(v, [[10.5 * PX, 20.5 * PX], [12.5 * PX, 22 * PX]])).toEqual(['255,255,255', BLUE])
    expect(v.errors).toEqual([])
  })
})

describe('boxes as high as their text', () => {
  interface Frame { top: number; height: number; text: number }
  /** the shapes on screen (px of the page): their outlines, not their elements, and where their text starts */
  const shown = (v: Viewer) =>
    v.page.evaluate(() => {
      const page = document.querySelector('.de-pages .de-page-inner')!
      const from = page.getBoundingClientRect()
      const z = from.width / (page as HTMLElement).offsetWidth
      return [...page.querySelectorAll('.de-tbox')].map((el) => {
        const shape = [...el.querySelectorAll('.de-ddgm svg path, .de-ddgm svg rect, .de-ddgm svg ellipse')].map((e) => e.getBoundingClientRect()).sort((a, b) => b.height - a.height)[0]
        const range = document.createRange()
        range.selectNodeContents(el.querySelector('.de-tframe')!)
        const text = [...el.querySelectorAll('.de-tframe .de-p')][0].getBoundingClientRect()
        return { top: (shape.top - from.top) / z, height: shape.height / z, text: (text.top - shape.top) / z, box: el.getBoundingClientRect().height / z }
      })
    }) as Promise<(Frame & { box: number })[]>

  /** the same of the PDF; the text from its first line's top */
  function printed(items: DrawItem[]): { top: number; height: number }[] {
    const out: { top: number; height: number }[] = []
    const walk = (list: DrawItem[], dy: number) => {
      for (const i of list) {
        if (i.t === 'group') walk(i.items, dy + (i.transform?.[5] ?? 0))
        else if (i.t === 'path' && i.fill?.t === 'color' && [i.fill.color.r, i.fill.color.g, i.fill.color.b].join() === '255,255,204') {
          const ys = i.d.flatMap((s) => ('y' in s ? [s.y] : []))
          out.push({ top: dy + Math.min(...ys), height: Math.max(...ys) - Math.min(...ys) })
        }
      }
    }
    walk(items, 0)
    return out.sort((a, b) => a.top - b.top || a.height - b.height)
  }

  const words = (n: number) => Array.from({ length: n }, (_, i) => `line ${i + 1}`)
  const at = (x: number, y: number, a: Partial<Anchor> = {}): Anchor => ({ w: 4, h: 4, hRel: 'page', x, vRel: 'page', y, ...a })
  const body =
    p(floatBox(at(2, 2), words(1), true) + floatBox(at(7, 2.5, { h: 0.4 }), words(3), true) + floatBox(at(12, 3, { share: 0.36 }), words(2), '<a:spAutoFit/>') + run('text')) +
    p(floatBox(at(2, 8), words(1), true, 'ellipse') + floatBox(at(7, 8.5, { h: 1 }), words(4), true, 'ellipse') + floatBox(at(12, 9), words(1), true, 'roundRect')) +
    p(floatBox(at(2, 0, { vAlign: 'bottom' }), words(2), true) + floatBox(at(7, 0, { vAlign: 'center' }), words(1), true) + floatBox(at(12, 14), words(1), FIT_LEAST) + floatBox(at(12, 20, { h: 0.5 }), words(3), FIT_LEAST, 'ellipse'))

  for (const zoom of [1, 1.5])
    test(`are drawn as in the PDF, at ${zoom * 100} %`, async () => {
      const { v, pages } = await open(body, {}, { zoom })
      const screen = (await shown(v)).sort((a, b) => a.top - b.top || a.height - b.height)
      const pdf = printed(pages[0].items)
      expect(screen.length).toBe(pdf.length)
      screen.forEach((s, i) => {
        expect({ i, top: Math.abs(s.top - pdf[i].top) < 2 ? 0 : s.top - pdf[i].top, height: Math.abs(s.height - pdf[i].height) < 2 ? 0 : s.height - pdf[i].height }).toEqual({ i, top: 0, height: 0 })
        // (the element is as high as what is drawn in it: what stands by it goes by that)
        expect(Math.abs(s.box - s.height)).toBeLessThan(3)
      })
      expect(v.errors).toEqual([])
    })

  test('the text round one, and what follows it, goes by that height', async () => {
    const square = '<wp:wrapSquare wrapText="bothSides"/>'
    const long = run('the lines beside the box are short and those below it are as long as the page is wide '.repeat(8))
    for (const prst of ['rect', 'ellipse']) {
      const { v, pages } = await open(p(floatBox({ w: 6, h: 8, wrap: square }, words(2), true, prst) + long) + p(floatBox({ w: 6, h: 8, share: 0.3, wrap: '<wp:wrapTopAndBottom/>' }, words(1), true, prst) + run('under')) + para('end'))
      const lines = (n: number) => pages[0].items.flatMap((i) => (i.t === 'text' ? [i.y] : [])).at(n)!
      const end = await v.page.evaluate(() => {
        const page = document.querySelector('.de-pages .de-page-inner')!
        const range = document.createRange()
        range.selectNodeContents([...page.querySelectorAll('.de-page-body .de-p')].at(-1)!)
        const [r, f] = [range.getBoundingClientRect(), page.getBoundingClientRect()]
        const k = f.width / (page as HTMLElement).offsetWidth
        return [(r.top - f.top) / k, (r.bottom - f.top) / k]
      })
      // (the first box alone would be 8 cm high as the file says, the other 30% of the page)
      expect(lines(-1)).toBeLessThan(15 * PX)
      // (the base line of the last paragraph is in its line on screen)
      expect(lines(-1)).toBeGreaterThan(end[0])
      expect(lines(-1)).toBeLessThan(end[1])
      expect(v.errors).toEqual([])
    }
  })

  test('one that keeps with the paragraph before it stays on the page that has room for it as it is drawn', async () => {
    const rows = Array.from({ length: 20 }, (_, i) => para(`row ${i}`)).join('')
    const page = '<w:pgSz w:w="11906" w:h="8070"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720" w:header="0" w:footer="0" w:gutter="0"/>'
    for (const [box, on] of [[floatBox({ w: 6, h: 8, wrap: '<wp:wrapTopAndBottom/>' }, words(1), true), 0], [floatBox({ w: 6, h: 8, wrap: '<wp:wrapTopAndBottom/>' }, words(1)), 1]] as const) {
      const { v, pages } = await open(`${rows}<w:p><w:pPr><w:keepNext/></w:pPr>${run('kept')}</w:p>${p(box + run('its'))}`, { sectPr: page })
      expect(pages.length).toBe(on + 1)
      expect(await v.page.evaluate(() => [...document.querySelectorAll('.de-page-body [data-pa]')].filter((e) => e.textContent!.includes('kept')).map((e) => Number(e.closest<HTMLElement>('.de-page')!.dataset.page)))).toEqual([on + 1])
      expect(v.errors).toEqual([])
    }
  })

  test('in the web page no higher than its text either', async () => {
    const { v } = await open(p(floatBox({ w: 6, h: 8 }, words(1), true) + run('text')) + para('end'))
    const { text } = await v.downloadAs('Web page')
    const web = await v.ctx.newPage()
    await web.setContent(text)
    expect(await web.evaluate(() => document.querySelector('.de-flow-float')!.getBoundingClientRect().height)).toBeLessThan(40)
  })
})

/** a part of the page's edge, with the one it is of: `header1.xml` or `footer1.xml` */
const edgePart = (k: 'header' | 'footer', body: string): DocxParts => ({
  files: { [`word/${k}1.xml`]: wordPart(k === 'header' ? 'hdr' : 'ftr', body) },
  rels: `<Relationship Id="r${k}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${k}" Target="${k}1.xml"/>`,
  types: `<Override PartName="/word/${k}1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${k}+xml"/>`,
  sectPr: `<w:${k}Reference w:type="default" r:id="r${k}"/>${A4}`,
})
const SQUARE = '<wp:wrapSquare wrapText="bothSides"/>'
const ABOVE_BELOW = '<wp:wrapTopAndBottom/>'
const shd = (color: string) => `<w:shd w:val="clear" w:color="auto" w:fill="${hex(color)}"/>`
const shadedPara = (inner: string, color: string, extra = '') => `<w:p><w:pPr>${extra}${shd(color)}</w:pPr>${inner}</w:p>`
const cellOf = (inner: string, w: number, more = '') => `<w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/>${more}</w:tcPr>${inner}</w:tc>`
const tableOf = (rows: string[], widths: number[]) => `<w:tbl><w:tblPr><w:tblW w:w="${widths.reduce((a, b) => a + b, 0)}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${widths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows.map((r) => `<w:tr>${r}</w:tr>`).join('')}</w:tbl>`

/** the words `word12` and the like of the pages of the PDF: the page each is on, and its base line */
function wordsOf(pages: { items: DrawItem[] }[]): Record<string, [number, number]> {
  const out: Record<string, [number, number]> = {}
  const walk = (list: DrawItem[], n: number, dy: number) => {
    for (const i of list) {
      if (i.t === 'group') walk(i.items, n, dy + (i.transform?.[5] ?? 0))
      else if (i.t === 'text') for (const w of i.text.match(/[A-Za-z]+\d+/g) ?? []) out[w] ??= [n + 1, dy + i.y]
    }
  }
  pages.forEach((g, n) => walk(g.items, n, 0))
  return out
}
/** the same on screen, with the top and the foot of the line each is in */
const wordsShown = (v: Viewer) =>
  v.page.evaluate(() => {
    const out: Record<string, [number, number, number]> = {}
    for (const page of document.querySelectorAll<HTMLElement>('.de-pages .de-page')) {
      const inner = page.querySelector<HTMLElement>('.de-page-inner')!
      const from = inner.getBoundingClientRect()
      const k = from.width / inner.offsetWidth
      const walk = document.createTreeWalker(inner, NodeFilter.SHOW_TEXT)
      for (let n = walk.nextNode(); n; n = walk.nextNode())
        for (const m of n.textContent!.matchAll(/[A-Za-z]+\d+/g)) {
          const r = document.createRange()
          r.setStart(n, m.index!)
          r.setEnd(n, m.index! + m[0].length)
          const b = r.getClientRects()[0]
          if (b) out[m[0]] ??= [Number(page.dataset.page), (b.top - from.top) / k, (b.bottom - from.top) / k]
        }
    }
    return out
  }) as Promise<Record<string, [number, number, number]>>
/** the words that are on another page or line on screen than in the PDF */
function astray(pdf: Record<string, [number, number]>, screen: Record<string, [number, number, number]>): string[] {
  return Object.entries(pdf).flatMap(([w, [n, y]]) => {
    const s = screen[w]
    return s && s[0] === n && y > s[1] && y < s[2] + 1 ? [] : [`${w}: page ${n} at ${y.toFixed(0)}, on screen ${s ? `page ${s[0]}, ${s[1].toFixed(0)} to ${s[2].toFixed(0)}` : 'not'}`]
  })
}
const numbered = (word: string, n: number) => run(Array.from({ length: n }, (_, i) => `${word}${i}`).join(' '))

describe('the text of a header or footer that does not go round its floats', () => {
  const PALE = '147,196,250'
  const [GREEN, SAND] = ['204,255,204', '255,229,153']
  /** how many dark points the letters of each word have on screen */
  async function ink(v: Viewer, words: string[]): Promise<number[]> {
    const png = await v.page.locator('.de-pages .de-page').first().screenshot()
    return v.page.evaluate(
      async ([src, words]) => {
        const page = document.querySelector('.de-page')!
        const from = page.getBoundingClientRect()
        const img = await createImageBitmap(await (await fetch(`data:image/png;base64,${src}`)).blob())
        const c = new OffscreenCanvas(img.width, img.height).getContext('2d')!
        c.drawImage(img, 0, 0)
        const k = img.width / from.width
        return words.map((word) => {
          const walk = document.createTreeWalker(page, NodeFilter.SHOW_TEXT)
          let n = walk.nextNode()
          while (n && !n.textContent!.includes(word)) n = walk.nextNode()
          const range = document.createRange()
          range.selectNodeContents(n!)
          const b = range.getClientRects()[0]
          const { data } = c.getImageData((b.left - from.left) * k, (b.top - from.top) * k, b.width * k, b.height * k)
          let dark = 0
          for (let i = 0; i < data.length; i += 4) if (data[i] + data[i + 1] + data[i + 2] < 150) dark++
          return dark
        })
      },
      [png.toString('base64'), words] as const,
    )
  }
  const words = ['Example', 'Street', 'inner', 'beside', 'low']
  /** (the outlines of the floats are beside the words) a shaded paragraph with a float and one after it; and a shaded cell with one in a row of a fixed height, which goes over the cell beside it */
  const letterhead = (wrap?: string) =>
    shadedPara(floatShape({ w: 4, h: 1.5, x: -0.3, y: -0.1, z: 300, wrap }, 'rect', hex(PALE)) + run('Example'), GREEN) +
    shadedPara(run('Street'), GREEN, '<w:pBdr><w:left w:val="single" w:sz="4" w:space="0" w:color="FF0000"/></w:pBdr>') +
    p(run('gap')) +
    tableOf([`<w:trPr><w:trHeight w:val="600" w:hRule="exact"/></w:trPr>${cellOf(p(floatShape({ w: 5.3, h: 1.5, x: -0.3, y: -0.1, z: 300, wrap }, 'rect', hex(PALE)) + run('inner')), 2000, shd(SAND))}${cellOf(shadedPara(run('beside'), GREEN), 4000, shd(SAND))}`, `${cellOf(shadedPara(run('low'), GREEN), 2000, shd(SAND))}${cellOf(p(''), 4000)}`], [2000, 4000]) +
    p('')

  for (const [k, wrap] of [['header', SQUARE], ['footer', SQUARE], ['header', ABOVE_BELOW], ['header', undefined]] as const)
    test(`${k}: ${wrap ? 'a float text goes round is under it all, over its shading' : 'one in front of the text covers it, as in Word'}${wrap === ABOVE_BELOW ? ', above and below too' : ''}`, async () => {
      const { v, pages } = await open(p(run('text')), edgePart(k, letterhead(wrap)))
      const seen = await ink(v, words)
      if (wrap) for (const [i, n] of seen.entries()) expect({ word: words[i], shown: n > 40 }).toEqual({ word: words[i], shown: true })
      // (in the cell of the PDF the words go round the float: its text is not covered there)
      else expect(seen[0] + seen[1]).toBe(0)
      // where there are no letters: the float, over the shading of its own paragraph, of the next one and of the cells
      const at = await v.page.evaluate(() => {
        const page = document.querySelector('.de-page')!.getBoundingClientRect()
        const [a, b] = [...document.querySelectorAll('.de-hf .de-float')].map((e) => e.getBoundingClientRect())
        const rows = [...document.querySelectorAll('.de-hf tr')].map((e) => e.getBoundingClientRect())
        const px = (x: number, y: number) => [((x - page.left) / page.width) * 21, ((y - page.top) / page.width) * 21]
        return [px(a.right - 8, a.top + 5), px(a.right - 8, a.bottom - 5), px(a.right + 30, a.top + 5), px(b.right - 8, rows[0].top + 6), px(b.right + 90, rows[0].top + 6)]
      })
      const spots = at.map(([x, y]): [number, number] => [x * PX, y * PX])
      expect(await colors(v, spots)).toEqual([PALE, PALE, GREEN, PALE, GREEN])
      expect(spots.slice(0, 3).map((s) => covering(pages[0].items, s))).toEqual([PALE, PALE, GREEN])
      // in the PDF as well: what is drawn after the float is over it
      const seq = pages[0].items.flatMap(function flat(i): string[] {
        return i.t === 'group' ? i.items.flatMap(flat) : i.t === 'text' ? [i.text] : i.t === 'path' && i.fill?.t === 'color' && [i.fill.color.r, i.fill.color.g, i.fill.color.b].join() === PALE ? ['float'] : []
      })
      expect(seq.indexOf('Example') > seq.lastIndexOf('float')).toBe(!!wrap)
      expect(seq.indexOf('Street') > seq.lastIndexOf('float')).toBe(!!wrap)
      expect(v.errors).toEqual([])
    })

  test('what is over what of its floats stays as the file says', async () => {
    const at = (x: number, z: number, color: string, wrap?: string) => floatShape({ w: 2, h: 1, hRel: 'page', x, vRel: 'page', y: x % 1 ? 1.6 : 1.1, z, wrap }, 'rect', hex(color))
    // Text goes round the red ones. The first is over a blue one, which goes under the text with it; the second is under
    // a blue one, which covers the text; and a blue one alone covers it
    const floats = at(2, 5, BLUE) + at(3.5, 9, RED, SQUARE) + at(7, 5, RED, SQUARE) + at(8.5, 9, BLUE) + at(12, 1, BLUE)
    const { v, pages } = await open(p(run('text')), edgePart('header', p(floats + '<w:r><w:tab/><w:tab/></w:r>' + run('word'))))
    const points: [number, number][] = [[3.75, 1.85], [8.75, 1.85], [2.3, 1.3], [13, 1.3]].map(([x, y]) => [x * PX, y * PX])
    const want = [RED, BLUE, BLUE, BLUE]
    expect(points.map((s) => covering(pages[0].items, s))).toEqual(want)
    expect(await colors(v, points)).toEqual(want)
    const levels = await v.page.evaluate(() => [...document.querySelectorAll<HTMLElement>('.de-hf .de-float')].map((e) => Number(e.style.zIndex) < Number(getComputedStyle(document.querySelector('.de-hf .de-p > [data-o]:not(.de-float)')!).zIndex)))
    expect(levels).toEqual([true, true, true, false, false])
    expect(v.errors).toEqual([])
  })
})

describe('boxes that fit their text in a table cell', () => {
  const words = (n: number) => Array.from({ length: n }, () => 'line')
  /** a cell 8 cm wide whose text goes round (or above and below) such a box, of `h` cm in the file and `n` lines */
  const besideBox = (word: string, h: number, n: number, wrap: string, prst = 'rect', fit: boolean | string = true) => cellOf(p(floatBox({ w: 3, h, wrap }, words(n), fit, prst) + numbered(word, 60)) + p(numbered(`${word}after`, 4)), 4600)
  const row = (cell: string) => cell + cellOf(p(run('beside')), 4000)
  const one = (...cells: string[]) => tableOf(cells.map(row), [4600, 4000])

  test('its text, the rows and the pages after it are where the PDF has them', async () => {
    const nested = cellOf(one(besideBox('nest', 5, 2, SQUARE)).replaceAll('4600', '3600').replaceAll('4000', '900') + p(''), 4600)
    const body =
      one(besideBox('less', 6, 1, SQUARE)) + p(numbered('a', 3)) +
      one(besideBox('more', 0.5, 7, SQUARE)) + p(numbered('b', 3)) +
      one(besideBox('under', 6, 1, ABOVE_BELOW)) + p(numbered('c', 3)) +
      one(besideBox('oval', 3, 2, SQUARE, 'ellipse')) + p(numbered('d', 3)) +
      one(besideBox('least', 2, 1, SQUARE, 'rect', FIT_LEAST)) + p(numbered('e', 3)) +
      one(nested) + p(numbered('f', 3)) +
      // (rows that go over a page end, below a header row with such a box)
      tableOf([`<w:trPr><w:tblHeader/></w:trPr>${row(cellOf(p(floatBox({ w: 3, h: 4, wrap: SQUARE }, words(1), true) + run('head')), 4600))}`, ...Array.from({ length: 6 }, (_, i) => row(besideBox(`cut${'abcdef'[i]}`, 5, 3, SQUARE)))], [4600, 4000]) +
      p(numbered('g', 200))
    const { v, pages } = await open(body, {}, {}, 4800)
    expect(pages.length).toBeGreaterThan(2)
    expect(astray(wordsOf(pages), await wordsShown(v))).toEqual([])
    expect(v.errors).toEqual([])
  })

  test('a letter typed in the cell or above it lays out no more boxes in a document of many', async () => {
    const laidOut: number[][] = []
    for (const n of [4, 24]) {
      const { v } = await open(p(run('above')) + Array.from({ length: n }, (_, i) => one(besideBox(`t${'abcdefghijklmnopqrstuvwxyz'[i]}`, 5, 1, SQUARE)) + p(run('between'))).join(''))
      await v.edit()
      await v.page.waitForFunction(() => !document.querySelector('.de-measure'))
      // (the boxes laid out to be measured, and the lines beside the first one)
      await v.page.evaluate(() => {
        const w = window as unknown as { boxes: number }
        w.boxes = 0
        new MutationObserver((list) => {
          for (const m of list) for (const e of m.addedNodes) if (e instanceof Element && (e.matches('.de-measure') || e.closest('.de-measure'))) w.boxes += e.querySelectorAll('.de-tbox').length
        }).observe(document.querySelector('.de-scroll')!, { childList: true, subtree: true })
      })
      const counts: number[] = []
      for (const at of ['0', '1.0.0.1']) {
        const into = v.page.locator(`.de-page-body [data-pa="${at}"]`).first()
        await into.click({ position: { x: 5, y: 5 } })
        await v.page.waitForTimeout(400)
        await v.page.evaluate(() => void ((window as unknown as { boxes: number }).boxes = 0))
        await v.page.keyboard.type('xyz')
        await into.filter({ hasText: 'xyz' }).waitFor()
        await v.page.waitForTimeout(400)
        counts.push(await v.page.evaluate(() => (window as unknown as { boxes: number }).boxes))
      }
      laidOut.push(counts)
      expect(v.errors).toEqual([])
    }
    expect(laidOut[1]).toEqual(laidOut[0])
    expect(laidOut[0][0]).toBe(0)
  })

  test('typing beside one leaves its room as it is', async () => {
    const { v, pages } = await open(one(besideBox('w', 6, 2, SQUARE)) + p(numbered('z', 3)))
    await v.edit()
    const before = await wordsShown(v)
    expect(astray(wordsOf(pages), before)).toEqual([])
    await v.page.locator('.de-page-body [data-pa="0.0.0.1"]').click({ position: { x: 5, y: 5 } })
    await v.page.keyboard.type('q')
    await v.page.waitForFunction(() => document.querySelector('.de-page-body [data-pa="0.0.0.1"]')!.textContent!.includes('q'))
    await v.page.waitForTimeout(300)
    const after = await wordsShown(v)
    for (const w of ['w0', 'w20', 'w59', 'z0']) expect(after[w]).toEqual(before[w])
    expect(v.errors).toEqual([])
  })
})

test('a paragraph kept with one that has a float above its text goes to the next page only where the PDF takes it', async () => {
  const KEEP = '<w:keepNext/>'
  const kept = (run: string) => `<w:p><w:pPr>${KEEP}</w:pPr>${run}</w:p>`
  const lines = (n: number) => Array.from({ length: n }, () => 'line')
  const float = { w: 3, wrap: ABOVE_BELOW }
  for (const [box, rows, on] of [
    // (a shape, a box of a fixed height, one that grows; in the last there is no room for it)
    [floatShape({ ...float, h: 4.2 }, 'rect'), 34, 1],
    [floatBox({ ...float, h: 4.2 }, lines(1)), 34, 1],
    [floatBox({ ...float, h: 0.4 }, lines(8), true), 34, 1],
    [floatBox({ ...float, h: 0.4 }, lines(8), true), 42, 2],
  ] as const) {
    const above = Array.from({ length: rows }, (_, i) => p(run(`row${i}`))).join('')
    // (with a page after these: as more of the document is measured they are cut again, by the heights beside the floats)
    for (const chain of [kept(box + run('its0')) + p(run('last0')), p(box + run('its0'))]) {
      const { v, pages } = await open(above + kept(run('first0')) + chain + Array.from({ length: 60 }, (_, i) => p(run(`end${i}`))).join(''), {}, {}, 2700)
      const pdf = wordsOf(pages)
      expect(pdf.first0[0]).toBe(on)
      expect(pages.length).toBe(3)
      // (the third page is past the view)
      expect(astray(Object.fromEntries(Object.entries(pdf).filter(([, [n]]) => n < 3)), await wordsShown(v))).toEqual([])
      expect(v.errors).toEqual([])
    }
  }
})

test('a paragraph with lines around it beside a floating table that holds a float does not cover the table', async () => {
  const CELL = '255,229,153'
  const GREEN = '204,255,204'
  const pBdr = `<w:pBdr>${['top', 'left', 'bottom', 'right'].map((s) => `<w:${s} w:val="single" w:sz="8" w:space="1" w:color="FF0000"/>`).join('')}</w:pBdr>`
  const table = `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="0" w:rightFromText="0" w:vertAnchor="page" w:horzAnchor="page" w:tblpX="1701" w:tblpY="2268"/><w:tblW w:w="2268" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2268"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="1701" w:hRule="exact"/></w:trPr>${cellOf(p(floatShape({ w: 1, h: 1, x: 2.5, y: 1.5, z: 5 }, 'rect', hex(BLUE)) + run('c')), 2268, shd(CELL))}</w:tr></w:tbl>`
  const { v } = await open(table + Array.from({ length: 12 }, () => shadedPara(run('beside the table'), GREEN, pBdr)).join(''))
  const points = [[3.6, 4.6], [3.6, 5.6], [3.6, 6.6], [6.1, 6.1]].map(([x, y]): [number, number] => [x * PX, y * PX])
  expect(await colors(v, points)).toEqual([CELL, CELL, CELL, BLUE])
  expect(v.errors).toEqual([])
})
