/**
 * Chinese, Japanese and Korean text on screen has the lines and the pages of the PDF (`src/core/docx/east-asian.ts`): how
 * high its lines are. Both set the text from the fonts made here.
 */
import { describe, expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, wordPart, type DocxParts } from '../test/docx-builder'
import { buildFont } from '../test/font-tables'
import { useBrowser, viewer, type Viewer } from './harness'

// (headless Chromium on Linux hints fonts, which sets each glyph on a whole pixel: the PDF does not)
useBrowser({ args: ['--font-render-hinting=none'] })

const JA = '私たちの会社は、来年度の予算について次のように報告します。水とエネルギーの使用量は昨年より少なくなりました。各部門は月末までに「詳しい説明」を提出してください。'
const KO = '우리 회사는 내년도 예산을 다음과 같이 보고합니다. 물과 에너지의 사용량은 지난해보다 감소하였습니다. 각 부서는 자세한 설명을 제출해 주십시오.'
const MIXED = ['2027年の計画はversion 3で始まり、', '12月にABC社が', 'Tokyoで会議を開く。']
const LATIN = Array.from({ length: 95 }, (_, i) => 0x20 + i)
const EAST = [...new Set([...`${JA}${KO}${MIXED.join('')}番目報告会社`].map((c) => c.codePointAt(0)!).filter((c) => c > 0x7f))].sort((a, b) => a - b)
const CHARS = [...LATIN, ...EAST]
const font = (family: string, hhea: [number, number, number], chars: number[]) =>
  buildFont({ family, advances: [500, ...chars.map((c) => (c === 32 ? 250 : c < 0x80 ? 380 + ((c * 67) % 290) : 1000))], chars: chars.map((c, i): [number, number] => [c, i + 1]), hhea, win: [hhea[0], -hhea[1]], typo: hhea })
const FONTS: Record<string, Uint8Array<ArrayBuffer>> = {
  'Latin Test': font('Latin Test', [890, -216, 42], LATIN),
  'Tall Test': font('Tall Test', [1100, -250, 0], LATIN),
  'MS Mincho': font('MS Mincho', [859, -141, 0], CHARS),
  'Malgun Gothic': font('Malgun Gothic', [1088, -242, 0], CHARS),
}

const fonts = (ea: string) => `<w:rFonts w:ascii="Latin Test" w:hAnsi="Latin Test" w:eastAsia="${ea}"/>`
const RPR = `${fonts('MS Mincho')}<w:sz w:val="21"/>`
const KOREAN = `${fonts('Malgun Gothic')}<w:lang w:eastAsia="ko-KR"/>`
const r = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (runs: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`
const PAGE = '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1701" w:bottom="1440" w:left="1701" w:header="851" w:footer="992" w:gutter="0"/>'
const sz = (pt: number) => `<w:sz w:val="${pt * 2}"/>`

const BLOCKS = Array.from({ length: 24 }, (_, i) => {
  const text = `${i + 1}番目の${MIXED[i % 3]}${JA}${i % 2 ? JA.slice(0, 40) : ''}`
  switch (i % 8) {
    case 0: return p(r(text, sz(16)) + r(JA, '<w:spacing w:val="8"/>'))
    case 1: return p(r(text) + r('Latin words between them ') + r(JA.slice(0, 30), sz(9)), '<w:spacing w:line="360" w:lineRule="auto"/>')
    case 2: return p(r(`${i} ${KO}${KO}`, KOREAN))
    case 3: return p(r(text), '<w:spacing w:before="120" w:after="120" w:line="400" w:lineRule="atLeast"/>')
    case 4: return p(r(text))
    case 5: return p(r(text), '<w:spacing w:line="320" w:lineRule="exact"/>')
    case 6: return p(r('A paragraph of Latin words alone, whose lines are as high as those of its own font are, and go on.'))
    default: return p(r(text) + r(KO, KOREAN), '<w:wordWrap w:val="0"/>')
  }
}).join('')

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const HEADER: DocxParts = {
  files: { 'word/header1.xml': wordPart('hdr', p(r('報告')) + p(r('会社'))) },
  rels: `<Relationship Id="rIdH" Type="${R}/header" Target="header1.xml"/>`,
  types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
}

const files = async (body: string, sectPr: string, parts: DocxParts = {}) => bareDocx(body, { rPrDefault: RPR, sectPr, ...parts })

/** the text of the lines of each page of the PDF, without its spaces */
async function printed(blob: Blob): Promise<string[][]> {
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const doc = await DocxDocument.open(pkg, (await pkg.mainPart()).path)
  const pages: Page[] = await docxPages(await readDocx(doc), { fonts: new FontBook(Object.entries(FONTS).map(([family, src]) => ({ family, src }))), part: async () => null })
  type Text = Extract<DrawItem, { t: 'text' }>
  const texts = (items: DrawItem[]): Text[] => items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? texts(i.items) : []))
  return pages.map((page) => {
    const lines = new Map<number, Text[]>()
    for (const t of texts(page.items)) lines.set(Math.round(t.y * 10), [...(lines.get(Math.round(t.y * 10)) ?? []), t])
    return [...lines].sort((a, b) => a[0] - b[0]).map(([, ts]) => ts.sort((a, b) => a.x - b.x).map((t) => t.text).join('').replace(/\s/g, ''))
  })
}

/** the same of the pages on screen */
const shown = (v: Viewer) =>
  v.page.evaluate(() =>
    [...document.querySelectorAll('.de-pages .de-page-inner')].map((page) => {
      const lines: string[] = []
      const range = document.createRange()
      for (const p of page.querySelectorAll('.de-p')) {
        let bottom = -Infinity
        const walk = document.createTreeWalker(p, NodeFilter.SHOW_TEXT)
        for (let n = walk.nextNode() as Text | null; n; n = walk.nextNode() as Text | null) {
          for (let i = 0; i < n.length; i++) {
            range.setStart(n, i)
            range.setEnd(n, i + 1)
            const r = range.getClientRects()[0]
            if (!r) continue
            if (r.top + r.height / 2 > bottom) lines.push('')
            bottom = Math.max(r.top + r.height / 2 > bottom ? -Infinity : bottom, r.bottom)
            lines[lines.length - 1] += n.data[i]
          }
        }
      }
      return lines.map((l) => l.replace(/[\s\u200b]/g, '')).filter(Boolean)
    }),
  )

async function open(blob: Blob, params: Record<string, string | boolean> = {}) {
  const bytes = Buffer.from(await blob.arrayBuffer())
  const v = await viewer(
    { src: 'gen/lines.docx', editable: true, fonts: JSON.stringify(Object.keys(FONTS).map((family, i) => ({ family, src: `gen/${i}.ttf` }))), ...params },
    {
      viewport: { width: 1200, height: 9000 },
      setup: (v) =>
        v.ctx.route('**/gen/**', (route) => {
          const i = /(\d)\.ttf$/.exec(route.request().url())?.[1]
          return route.fulfill({ body: i ? Buffer.from(Object.values(FONTS)[Number(i)]) : bytes, contentType: 'application/octet-stream' })
        }),
    },
  )
  await v.page.waitForTimeout(500)
  return v
}

// (no character of the text stands so near the margin, and no line so near the foot of a page, that a rounding decides)
const ROOM = PAGE.replace('w:right="1701" w:bottom="1440"', 'w:right="1507" w:bottom="1360"')

describe('the pages on screen have the lines of the PDF', () => {
  for (const [name, sectPr] of [
    ['without a line grid', `${ROOM}<w:docGrid w:linePitch="360"/>`],
  ])
    test(name, async () => {
      const blob = await files(BLOCKS, `<w:headerReference w:type="default" r:id="rIdH"/>${sectPr}`, HEADER)
      const pdf = await printed(blob)
      expect(pdf.length).toBeGreaterThan(2)
      const v = await open(blob)
      expect(await shown(v)).toEqual(pdf)
      expect(v.errors).toEqual([])
    })
})

const RUBY = (text: number, guide: number) => `<w:r><w:ruby><w:rubyPr/><w:rt>${r('会社', sz(guide))}</w:rt><w:rubyBase>${r('報告', sz(text))}</w:rubyBase></w:ruby></w:r>`

const height = (v: Viewer, pa: string) =>
  v.page.evaluate((pa) => {
    const zoom = (document.querySelector('.de-page-inner') as unknown as { currentCSSZoom?: number }).currentCSSZoom ?? 1
    return Math.round((document.querySelector(`.de-pages [data-pa="${pa}"]`)!.getBoundingClientRect().height / zoom) * 10) / 10
  }, pa)

test('without a grid a line is as high as its text makes it: small text, a ruby', async () => {
  const v = await open(await files([p(r('会社', fonts('MS Mincho').replaceAll('Latin', 'Tall') + sz(8))), p(RUBY(12, 6))].join(''), PAGE))
  // (1.3 of 8 pt; the letters of 12 pt with what is below them, and the guide text: a browser has its baseline on the letters)
  expect(await height(v, '0')).toBeCloseTo(13.9, 0)
  expect(await height(v, '1')).toBeCloseTo(24.6, 0)
  expect(v.errors).toEqual([])
})

const BOX = '<w:bdr w:val="single" w:sz="8" w:space="2"/>'

test('a box around text of two fonts has its room above and below the higher one', async () => {
  const v = await open(await files([p(r('Plan会社', BOX)), p(r('会社', BOX)), p(r('Plan', BOX))].join(''), PAGE))
  // (1.3 and, in the Latin font, 1.17 of 10.5 pt, and 3 pt on each side)
  for (const [pa, pt] of [['0', 13.65], ['1', 13.65], ['2', 12.3]] as const) expect([pa, Math.abs((await height(v, pa)) - (pt + 6) * (96 / 72)) < 1]).toEqual([pa, true])
  expect(v.errors).toEqual([])
})

const DOTS = '<w:em w:val="dot"/>'
const marksAt = (v: Viewer, pa: string) => v.page.evaluate((pa) => document.querySelectorAll(`.de-pages [data-pa="${pa}"] .de-em`).length, pa)

test('emphasis marks make a line higher by a quarter of its text, and not one of an exact height', async () => {
  const marked = r('会社の報告', DOTS)
  const v = await open(await files([p(r('会社の報告')), p(marked), p(r('会社の報告', DOTS.replace('dot', 'underDot'))), p(marked, '<w:spacing w:line="400" w:lineRule="exact"/>'), p(marked, '<w:spacing w:line="360" w:lineRule="auto"/>')].join(''), PAGE))
  const [plain, over, under, exact, wide] = await Promise.all(['0', '1', '2', '3', '4'].map((pa) => height(v, pa)))
  // (1.3 of 10.5 pt: 18.2 px)
  expect(plain).toBeCloseTo(18.2, 0)
  for (const h of [over, under]) expect(Math.abs(h - plain * 1.25)).toBeLessThan(0.7)
  expect(exact).toBe(26.7)
  // (one and a half lines have the room for them)
  expect(Math.abs(wide - plain * 1.5)).toBeLessThan(0.7)
  expect(await Promise.all(['0', '1', '2', '3'].map((pa) => marksAt(v, pa)))).toEqual([0, 5, 5, 5])
  expect(v.errors).toEqual([])
})
