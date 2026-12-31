/** Where PowerPoint puts a text whose first line hangs further than its margin (#1754) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { renderToStaticMarkup } from 'react-dom/server'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { slidePage } from '../src/core/pptx/draw'
import type { SlideModel } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { SlideView } from '../src/react/pptx/Slide'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const e = (px: number) => Math.round(px * 9525)
interface Para {
  text: string
  /** percent of single spacing, or points */
  pct?: number
  pts?: number
  sz?: number
  ppr?: string
  bullet?: string
  rpr?: string
}
const para = ({ text, pct, pts, sz = 44, ppr = '', bullet = '', rpr = '' }: Para) =>
  `<a:p><a:pPr ${ppr}>${pct ? `<a:lnSpc><a:spcPct val="${pct * 1000}"/></a:lnSpc>` : pts ? `<a:lnSpc><a:spcPts val="${pts * 100}"/></a:lnSpc>` : ''}<a:spcBef><a:spcPts val="0"/></a:spcBef>${bullet ? `<a:buChar char="${bullet}"/>` : '<a:buNone/>'}</a:pPr>${text.split('|').map((t) => `<a:r><a:rPr lang="en-US" sz="${sz * 100}" ${rpr}><a:latin typeface="Arial"/></a:rPr><a:t>${t}</a:t></a:r>`).join('<a:br><a:rPr lang="en-US" sz="' + sz * 100 + '"/></a:br>')}</a:p>`
const box = (paras: Para[], o: { h?: number; w?: number; body?: string; fit?: string } = {}) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="10" name="B"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${e(o.w ?? 600)}" cy="${e(o.h ?? 170)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" ${o.body ?? ''}>${o.fit ?? ''}</a:bodyPr><a:lstStyle/>${paras.map(para).join('')}</p:txBody></p:sp>`
const table = (paras: Para[]) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="30" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm><a:off x="0" y="0"/><a:ext cx="${e(400)}" cy="${e(20)}"/></p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="${e(400)}"/></a:tblGrid><a:tr h="${e(20)}"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${paras.map(para).join('')}</a:txBody><a:tcPr marT="0" marB="0" marL="0"><a:lnB w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:lnB></a:tcPr></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

async function slide(xml: string): Promise<SlideModel> {
  const z = { ...SAMPLE }
  const s = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(s.slice(0, s.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + xml + s.slice(s.indexOf('</p:spTree>')))
  const engine = new Engine(() => undefined)
  await engine.open(new Blob([zipSync(z) as Uint8Array<ArrayBuffer>]), { name: 'a.pptx' })
  return (await engine.call('pptx.slide', [0])) as SlideModel
}
interface At {
  x: number
  /** the baseline */
  y: number
}
/** where each text of the page begins, and the lowest line drawn */
async function pdf(xml: string): Promise<{ at: Record<string, At>; paths: number[][] }> {
  const page = await slidePage(await slide(xml), { fonts: new FontBook([]), part: async () => null, onWarning: () => undefined })
  const at: Record<string, At> = {}
  const paths: number[][] = []
  const walk = (items: DrawItem[], dx = 0, dy = 0) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items, dx + (it.transform?.[4] ?? 0), dy + (it.transform?.[5] ?? 0))
      else if (it.t === 'text') at[it.text] = { x: dx + it.x, y: dy + it.y }
      else if (it.t === 'path') paths.push(it.d.flatMap((p) => ('y' in p ? [p.y + dy] : [])))
    }
  }
  walk(page.items)
  return { at, paths }
}
/** what the screen sets on each paragraph */
async function screen(xml: string): Promise<Record<string, string>[]> {
  const html = renderToStaticMarkup(<SlideView model={await slide(xml)} client={{} as DocumentClient} scale={1} live={false} />)
  return [...html.matchAll(/<div style="([^"]*line-height[^"]*)"/g)].map((m) => Object.fromEntries(m[1].split(';').map((d) => d.split(':') as [string, string])))
}
const px = (v: string | undefined) => parseFloat(v ?? '0')

describe('a first line that hangs further than its margin (#1754)', () => {
  const hang = (marL: number, indent: number, more: Partial<Para> = {}) => box([{ text: 'one|two', sz: 15, ppr: `marL="${e(marL)}" indent="${e(indent)}"`, ...more }])
  test('starts at the side of the text area, on the screen and in a PDF', async () => {
    for (const [marL, indent, first] of [[0, -80, 0], [80, -80, 0], [30, -80, 0], [80, -30, 50], [0, 40, 40]]) {
      const { at } = await pdf(hang(marL, indent))
      expect([at.one.x, at.two.x]).toEqual([first, marL])
      const [s] = await screen(hang(marL, indent))
      expect(px(s['padding-inline-start']) + px(s['text-indent'])).toBe(first)
    }
  })
  test('with a bullet too: the mark at the side, the text at the margin', async () => {
    const { at } = await pdf(hang(30, -80, { bullet: '*' }))
    expect([at['*'].x, at.one.x, at.two.x]).toEqual([0, 30, 30])
    const html = renderToStaticMarkup(<SlideView model={await slide(hang(30, -80, { bullet: '*' }))} client={{} as DocumentClient} scale={1} live={false} />)
    expect(html).toMatch(/class="de-bul" style="min-inline-size:30px/)
  })
})
