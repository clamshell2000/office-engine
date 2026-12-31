/** Gradients, outlines and picture fills of a slide, pixel by pixel against what PowerPoint makes of the same. */
import { describe, expect, test } from 'bun:test'
import { readFileSync, writeFileSync } from 'node:fs'
import type { Locator } from 'playwright-core'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { decodePng } from '../src/core/draw/image'
import { Engine } from '../src/core/worker/engine'
import { testFont } from '../test/font-builder'
import { png } from '../test/iwork-builder'
import { SAMPLES, useBrowser, viewer } from './harness'

useBrowser()

const emu = (px: number) => Math.round(px * 9525)
const rgb = (hex: string, alpha = 100) => `<a:srgbClr val="${hex}">${alpha < 100 ? `<a:alpha val="${alpha * 1000}"/>` : ''}</a:srgbClr>`
const solid = (hex: string) => `<a:solidFill>${rgb(hex)}</a:solidFill>`
const grad = (a: string, b: string, way: string, attrs = '') => `<a:gradFill${attrs}><a:gsLst><a:gs pos="0">${a}</a:gs><a:gs pos="100000">${b}</a:gs></a:gsLst>${way}</a:gradFill>`
const lin = (deg: number) => `<a:lin ang="${deg * 60000}" scaled="0"/>`
const round = (to: string, tile = '') => `<a:path path="circle"><a:fillToRect ${to}/></a:path>${tile && `<a:tileRect ${tile}/>`}`
const sp = (id: number, [x, y, w, h]: number[], spPr: string, { geom = 'rect', xf = '', text = '', av = '' } = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm${xf}><a:off x="${emu(x)}" y="${emu(y)}"/><a:ext cx="${emu(w)}" cy="${emu(h)}"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst>${av}</a:avLst></a:prstGeom>${spPr}</p:spPr>${text}</p:sp>`

async function open(shapes: string, change?: (z: Record<string, Uint8Array<ArrayBuffer>>) => void) {
  const z = unzipSync(new Uint8Array(readFileSync(`${SAMPLES}/sample.pptx`)))
  const s = 'ppt/slides/slide1.xml'
  z[s] = strToU8(strFromU8(z[s]).replace(/(<p:grpSpPr\/>).*<\/p:spTree>/s, `$1${shapes}</p:spTree>`))
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('</Relationships>', '<Relationship Id="rIdP" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/p.png"/></Relationships>'))
  z['ppt/media/p.png'] = png(64, 44, [220, 40, 40], [30, 90, 220]) as Uint8Array<ArrayBuffer>
  change?.(z)
  const file = Buffer.from(zipSync(z))
  const v = await viewer({ src: 'gen/office.pptx' }, { setup: (v) => v.page.route('**/gen/office.pptx', (r) => r.fulfill({ body: file })) })
  const frame = v.page.locator('.de-slide-frame').first()
  await frame.locator('[data-top="10"]').first().waitFor()
  await v.page.waitForFunction(() => !document.querySelector('.de-slide-frame [data-de-painting]'))
  await v.page.waitForTimeout(400)
  /** what each way of showing the slide shows: the screen, its thumbnail, the PDF (drawn by pdf.js) and the SVG picture */
  const all = async (shot?: string): Promise<[string, (x: number, y: number) => number[]][]> => {
    const e = new Engine(() => {})
    await e.open(new Blob([file as BlobPart]), { name: 'office.pptx' })
    await e.call('fonts.set', [[{ family: 'Arial', src: testFont({ family: 'Arial', advance: 720, space: 250 }) }]])
    const pdf = [...new Uint8Array(await ((await e.call('pdf', [{}])) as Blob).arrayBuffer())]
    const svg = (await e.call('pptx.svg', [0])) as string
    const drawn = await v.page.evaluate(
      async ([bytes, svg]) => {
        const canvas = () => Object.assign(document.createElement('canvas'), { width: 1280, height: 720 })
        const lib = await window.__pdfjs()
        const page = await (await lib.getDocument({ data: new Uint8Array(bytes as number[]), isEvalSupported: false }).promise).getPage(1)
        const a = canvas()
        await page.render({ canvas: a, viewport: page.getViewport({ scale: 1280 / page.getViewport({ scale: 1 }).width }) } as never).promise
        const img = new Image()
        img.src = `data:image/svg+xml,${encodeURIComponent(svg as string)}`
        await img.decode()
        const b = canvas()
        b.getContext('2d')!.drawImage(img, 0, 0, 1280, 720)
        return [a, b].map((c) => c.toDataURL().split(',')[1])
      },
      [pdf, svg] as const,
    )
    const out: [string, (x: number, y: number) => number[]][] = [['screen', await colors(frame, shot)], ['thumbnail', await colors(v.page.locator('.de-thumb').first())]]
    for (const [i, name] of ['pdf', 'svg'].entries()) {
      const bytes = Buffer.from(drawn[i], 'base64')
      if (shot) writeFileSync(shot.replace('.png', `-${name}.png`), bytes)
      const px = await decodePng(new Uint8Array(bytes))
      out.push([name, (x, y) => [0, 1, 2].map((k) => px.color[(Math.floor(y) * px.w + Math.floor(x)) * px.channels + k])])
    }
    return out
  }
  return { v, frame, all }
}

/** the color of a place of a slide drawn in `frame` (px of the slide), from a screenshot of it */
async function colors(frame: Locator, file?: string) {
  const shot = await frame.screenshot()
  if (file) writeFileSync(file, shot)
  const px = await decodePng(new Uint8Array(shot))
  const inner = frame.locator('.de-slide-inner')
  const slide = (await inner.boundingBox())!
  const f = (await frame.boundingBox())!
  const k = slide.width / (await inner.evaluate((e) => (e as HTMLElement).offsetWidth))
  return (x: number, y: number) => {
    const i = (Math.floor(y * k + slide.y - f.y) * px.w + Math.floor(x * k + slide.x - f.x)) * px.channels
    return [px.color[i], px.color[i + 1], px.color[i + 2]]
  }
}

const off = (a: number[], b: number[]) => Math.max(...a.map((v, i) => Math.abs(v - b[i])))
const between = (a: number[], b: number[], t: number) => a.map((v, i) => v + (b[i] - v) * t)

/** ids of the page that are there more than once */
const twice = (v: Awaited<ReturnType<typeof viewer>>) =>
  v.page.evaluate(() => {
    const ids = [...document.querySelectorAll('.de-slide-frame [id], .de-thumb [id]')].map((e) => e.id)
    return ids.filter((id, i) => ids.indexOf(id) !== i)
  })

describe('gradients', () => {
  const [Y, R] = [[255, 255, 0], [192, 0, 0]]
  const [yellow, red] = [rgb('FFFF00'), rgb('C00000')]

  test('from a corner or a point outside the shape, the last color is at the circle through the corners (#1654)', async () => {
    const box = [40, 40, 200, 200]
    const at = (i: number) => [40 + 240 * i, 40, 200, 200]
    const { v, all } = await open(
      sp(10, at(0), grad(yellow, red, round('r="100000" b="100000"'))) +
        sp(11, at(1), grad(yellow, red, round('l="100000" t="100000"'))) +
        // (the preset of PowerPoint, its outer circle that of a rectangle twice as large)
        sp(12, at(2), grad(yellow, red, round('r="100000" b="100000"', 'l="-100000" t="-100000"'))) +
        // (the background of the Office theme of 2007)
        sp(13, at(3), grad(yellow, red, round('l="50000" t="-80000" r="50000" b="180000"'))) +
        sp(14, [40, 280, 400, 100], grad(yellow, red, round('l="50000" t="50000" r="50000" b="50000"'))) +
        // the same in an ellipse, and with colors that let the slide through
        sp(15, [480, 280, 200, 200], grad(rgb('FFFF00', 50), rgb('C00000', 50), round('l="50000" t="-80000" r="50000" b="180000"')), { geom: 'ellipse' }),
    )
    for (const [k, see] of await all(process.env.GRAD_SHOT)) {
      const near = (x: number, y: number, want: number[], most = k === 'thumbnail' ? 14 : 5) => expect([k, x, y, off(see(x, y), want) <= most, see(x, y), want]).toEqual([k, x, y, true, see(x, y), want])
      /** how far along the colors a point of a square of 200 px is: the first circle from `f` (radius 0) to the box's that reaches it */
      const t = (px: number, py: number, fx: number, fy: number) => {
        const [dx, dy, qx, qy, r2] = [100 - fx, 100 - fy, px - fx, py - fy, 20000]
        const [a, b, c] = [dx * dx + dy * dy - r2, qx * dx + qy * dy, qx * qx + qy * qy]
        if (Math.abs(a) < 1e-6) return c / (2 * b)
        const roots = [(b - Math.sqrt(b * b - a * c)) / a, (b + Math.sqrt(b * b - a * c)) / a].filter((v) => v >= 0)
        return Math.min(...roots)
      }
      for (const [px, py] of [[100, 100], [180, 20], [20, 180], [180, 180], [100, 30], [30, 60]]) {
        near(box[0] + px, box[1] + py, between(Y, R, t(px, py, 0, 0)))
        near(280 + px, 40 + py, between(Y, R, t(200 - px, 200 - py, 0, 0)))
        near(760 + px, 40 + py, between(Y, R, t(px, py, 100, -160)))
        // (concentric: from the bottom right corner to the top left one)
        near(520 + px, 40 + py, between(Y, R, Math.hypot(px, py) / Math.hypot(200, 200)))
      }
      near(240, 330, Y)
      near(430, 330, between(Y, R, 190 / Math.hypot(200, 50)))
      near(580, 380, between(between(Y, R, t(100, 100, 100, -160)), [255, 255, 255], 0.5))
    }
    expect(await twice(v)).toEqual([])
    expect(v.errors).toEqual([])
  })

  test('to another color that is clear, the color changes along the way (#1660)', async () => {
    const { v, all } = await open(sp(10, [40, 40, 400, 100], grad(rgb('FF0000'), rgb('0000FF', 0), lin(0))) + sp(11, [40, 200, 400, 100], `<a:noFill/><a:ln w="254000">${grad(rgb('FF0000'), rgb('0000FF', 0), lin(0))}</a:ln>`))
    // half way half of the purple between them, on white
    const want = (t: number) => between([255, 255, 255], between([255, 0, 0], [0, 0, 255], t), 1 - t)
    for (const [k, see] of await all(process.env.CLEAR_SHOT)) {
      const most = k === 'thumbnail' ? 14 : 4
      for (const t of [0.1, 0.25, 0.5, 0.75, 0.9]) {
        expect([k, t, off(see(40 + 400 * t, 90), want(t)) <= most, see(40 + 400 * t, 90)]).toEqual([k, t, true, see(40 + 400 * t, 90)])
        // the line's spans the shape with the line on it
        expect([k, t, off(see(40 + 400 * t, 200), want((400 * t + 13.33) / 426.67)) <= most, see(40 + 400 * t, 200)]).toEqual([k, t, true, see(40 + 400 * t, 200)])
      }
    }
    expect(v.errors).toEqual([])
  })

  test('a line, an outline and the outline of text have all of their colors (#1653)', async () => {
    const ln = (w: number, fill: string, more = '') => `<a:ln w="${emu(w)}">${fill}${more}</a:ln>`
    const across = grad(rgb('FF0000'), rgb('0000FF'), lin(0))
    const text = `<p:txBody><a:bodyPr wrap="none" lIns="0" tIns="0"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="9600" b="1"><a:ln w="50800">${across}</a:ln><a:noFill/><a:latin typeface="Arial"/></a:rPr><a:t>HHHH</a:t></a:r></a:p></p:txBody>`
    const { v, all } = await open(
      sp(10, [40, 40, 300, 100], `<a:noFill/>${ln(20, across)}`) +
        sp(11, [400, 90, 300, 0], ln(20, across), { geom: 'line' }) +
        sp(12, [760, 40, 300, 100], `<a:noFill/>${ln(20, across)}`, { xf: ' flipH="1"' }) +
        sp(13, [400, 160, 300, 0], ln(6, across, '<a:tailEnd type="triangle"/>'), { geom: 'line' }) +
        sp(14, [40, 200, 400, 160], '<a:noFill/>', { text }) +
        sp(15, [500, 220, 200, 100], `${solid('FFFFFF')}${ln(20, grad(yellow, red, round('l="50000" t="-80000" r="50000" b="180000"')))}`),
    )
    const drawn = await all(process.env.LINE_SHOT)
    for (const [k, see] of drawn) {
      const near = (x: number, y: number, t: number) => expect([k, x, y, off(see(x, y), between([255, 0, 0], [0, 0, 255], t)) <= (k === 'thumbnail' ? 16 : 6), see(x, y)]).toEqual([k, x, y, true, see(x, y)])
      for (const x of [20, 150, 280]) {
        near(40 + x, 40, (x + 10) / 320)
        near(760 + x, 140, (310 - x) / 320)
        near(400 + x, 90, (x + 10) / 320)
      }
      near(40, 90, 10 / 320)
      near(340, 90, 310 / 320)
      // the head has the line's
      if (k !== 'thumbnail') near(690, 160, 293 / 306)
      // around a point above it: lightest in the middle of its top, darkest at the lower corners
      const green = [see(600, 220), see(600, 320), see(500, 320)].map((c) => c[1])
      expect([k, green[0] > green[1] + 60 && green[1] > green[2] + 40, green]).toEqual([k, true, green])
    }
    // the letters are hollow, their edges from red to blue
    for (const [k, see] of drawn) {
      if (k === 'thumbnail') continue
      const ink: number[][] = []
      for (let x = 40; x < 440; x++) for (let y = 215; y < 340; y += 3) if (see(x, y)[1] < 12) ink.push([x, ...see(x, y)])
      const [x0, x1] = [Math.min(...ink.map((p) => p[0])), Math.max(...ink.map((p) => p[0]))]
      expect([k, ink.length > 1000 && ink.length < 9000, ink.length]).toEqual([k, true, ink.length])
      const far = ink.filter(([x, r, , b]) => Math.abs(b / (r + b) - (x - x0) / (x1 - x0)) > 0.06)
      expect([k, far.length / ink.length < 0.02, far.slice(0, 3)]).toEqual([k, true, far.slice(0, 3)])
    }
    expect(await twice(v)).toEqual([])
    expect(v.errors).toEqual([])
  })
})
