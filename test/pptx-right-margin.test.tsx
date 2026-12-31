/** A paragraph's right margin (`marR`) is read and used on screen and in the PDF (#1753) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { renderToStaticMarkup } from 'react-dom/server'
import { multiply } from '../src/core/draw/path'
import type { DrawItem, Matrix } from '../src/core/draw/types'
import { FontBook } from '../src/core/font/book'
import { slidePage } from '../src/core/pptx/draw'
import type { SlideModel } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { SlideView } from '../src/react/pptx/Slide'
import { buildFont } from './font-tables'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const e = (px: number) => Math.round(px * 9525)

/** ASCII and Hebrew glyphs, each 0.5 em wide (10 px at 15 pt = 20 px) */
const codes = [...Array.from({ length: 95 }, (_, i) => 0x20 + i), ...Array.from({ length: 27 }, (_, i) => 0x5d0 + i)]
const FONT = buildFont({ advances: [500, ...codes.map(() => 500)], chars: codes.map((c, i) => [c, i + 1] as [number, number]).sort((a, b) => a[0] - b[0]) })

const WIDE = 800
const shape = (paras: string, lstStyle = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="2" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${e(WIDE)}" cy="${e(400)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>` +
  `<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/>${lstStyle ? `<a:lstStyle>${lstStyle}</a:lstStyle>` : '<a:lstStyle/>'}${paras}</p:txBody></p:sp>`

const para = (text: string, pPr = '') =>
  `<a:p>${pPr}<a:r><a:rPr lang="en-US" sz="1500"><a:latin typeface="Body"/></a:rPr><a:t>${text}</a:t></a:r><a:endParaRPr lang="en-US" sz="1500"/></a:p>`

async function renderSlide(xml: string) {
  const z = { ...SAMPLE }
  const s = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(s.slice(0, s.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + xml + s.slice(s.indexOf('</p:spTree>')))
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  const html = renderToStaticMarkup(<SlideView model={model} client={{} as DocumentClient} scale={1} live={false} />)
  const screenMargins = [...html.matchAll(/<div style="([^"]*line-height[^"]*)"/g)].map((m) =>
    parseFloat(/padding-inline-end:([\d.]+)px/.exec(m[1])?.[1] ?? '0'),
  )
  const page = await slidePage(model, { fonts: new FontBook([{ family: 'Body', src: FONT }]), part: async (n) => z[n] ?? null, onWarning: () => undefined })
  const glyphs: { ch: string; x: number; y: number }[] = []
  const walk = (items: DrawItem[], m: Matrix) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items, it.transform ? multiply(it.transform, m) : m)
      else if (it.t === 'text') {
        let x = it.x
        it.glyphs.forEach((_, i) => {
          if (it.text[it.clusters[i]] !== ' ') glyphs.push({ ch: it.text[it.clusters[i]], x: m[0] * x + m[4], y: Math.round(m[3] * it.y + m[5]) })
          x += it.advances[i]
        })
      }
    }
  }
  walk(page.items, [1, 0, 0, 1, 0, 0])
  const rows = [...new Set(glyphs.map((g) => g.y))].sort((a, b) => a - b)
  const lines = rows.map((y) => {
    const list = glyphs.filter((g) => g.y === y).sort((a, b) => a.x - b.x)
    return { text: list.map((g) => g.ch).join(''), left: list[0].x, right: list.at(-1)!.x + 10 }
  })
  return { model, screenMargins, lines }
}

describe('PPTX paragraph right margin (marR)', () => {
  test('wraps lines 200 px before the box edge in PDF and applies padding-inline-end on screen', async () => {
    // 70 chars × 10 px = 700 px: fits on 1 line in 800 px, wraps into 2 lines with marR=200 (600 px available)
    const sample = 'aaaaabbbbbcccccdddddeeeeefffffggggghhhhhiiiiijjjjj kkkkklllllmmmmmnnnn'
    const { screenMargins, lines } = await renderSlide(
      shape(para(sample) + para(sample, `<a:pPr marR="${e(200)}"/>`)),
    )
    expect(screenMargins).toEqual([0, 200])
    expect(lines.length).toBe(3)
    expect(lines[0].right).toBeCloseTo(700, 0)
    expect(lines[1].right).toBeLessThanOrEqual(WIDE - 200 + 0.1)
    expect(lines[2].left).toBeCloseTo(0, 0)
    expect(lines[2].right).toBeLessThanOrEqual(WIDE - 200 + 0.1)
  })

  test('aligns right-aligned and RTL paragraphs inside the right margin', async () => {
    const { screenMargins, lines } = await renderSlide(
      shape(
        para('hello', `<a:pPr algn="r" marR="${e(200)}"/>`) +
          para('אבג', `<a:pPr rtl="1" algn="l" marR="${e(200)}"/>`),
      ),
    )
    expect(screenMargins).toEqual([200, 200])
    expect(lines[0].right).toBeCloseTo(WIDE - 200, 0)
    expect(lines[1].left).toBeCloseTo(200, 0)
  })

  test('inherits marR from lstStyle and allows per-paragraph override to 0', async () => {
    const { screenMargins } = await renderSlide(
      shape(
        para('inherited') + para('overridden', '<a:pPr marR="0"/>'),
        `<a:lvl1pPr marR="${e(150)}"/>`,
      ),
    )
    expect(screenMargins).toEqual([150, 0])
  })
})
