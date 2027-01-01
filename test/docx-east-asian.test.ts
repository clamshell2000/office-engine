// Lines of Chinese, Japanese and Korean text in the PDF of a document, as Word has them: how high they are
// (`src/core/docx/east-asian.ts`). Measured in PDFs of Word: #1614
import { describe, expect, test } from 'bun:test'
import { eaFont, lineParts } from '../src/core/docx/east-asian'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem, Page } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, listParts, type DocxParts } from './docx-builder'
import { buildFont } from './font-tables'

const LATIN = Array.from({ length: 95 }, (_, i) => 0x20 + i)
const EAST = [...new Set([...'国年月火水木金土日本語東京都市社会学々〇ーっ。、「」…年가나다라마바사아자차카타파하'])].map((c) => c.codePointAt(0)!).sort((a, b) => a - b)
/** letters of half an em, spaces of a quarter, East Asian characters of a whole one; lines of 1.6, which no line of East Asian text has */
const font = (family: string, chars: number[], own: { hhea: [number, number, number] }) =>
  buildFont({ family, advances: [500, ...chars.map((c) => (c === 32 ? 250 : c < 0x80 ? 500 : 1000))], chars: chars.map((c, i): [number, number] => [c, i + 1]), win: [own.hhea[0], -own.hhea[1]], typo: own.hhea, ...own })
const FONTS = new FontBook([
  { family: 'Latin Test', src: font('Latin Test', LATIN, { hhea: [800, -200, 0] }) },
  { family: 'High Test', src: font('High Test', LATIN, { hhea: [800, -200, 400] }) },
  { family: 'MS Mincho', src: font('MS Mincho', [...LATIN, ...EAST], { hhea: [1200, -400, 0] }) },
  { family: 'Malgun Gothic', src: font('Malgun Gothic', [...LATIN, ...EAST], { hhea: [1200, -400, 0] }) },
])
/** 15 pt: 20 px */
const RPR = '<w:rFonts w:ascii="Latin Test" w:hAnsi="Latin Test" w:eastAsia="MS Mincho"/><w:sz w:val="30"/>'
const KO = '<w:rFonts w:ascii="Latin Test" w:hAnsi="Latin Test" w:eastAsia="Malgun Gothic"/><w:lang w:eastAsia="ko-KR"/>'
const EM = 20
/** a page with `w` × `h` px of text and margins of 96 px */
const sect = (w: number, h: number, extra = '') =>
  `<w:sectPr><w:pgSz w:w="${w * 15 + 2880}" w:h="${h * 15 + 2880}"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>${extra}</w:sectPr>`
const r = (text: string, rPr = '') => `<w:r><w:rPr>${rPr}</w:rPr>${text.split('\n').map((t) => `<w:t xml:space="preserve">${t}</w:t>`).join('<w:br/>')}</w:r>`
const p = (runs: string, pPr = '') => `<w:p><w:pPr>${pPr}</w:pPr>${runs}</w:p>`

async function layout(body: string, parts: DocxParts = {}): Promise<Page[]> {
  // (the body as in a file: its section at its end)
  const [, blocks, sectPr] = /^(.*)<w:sectPr>(.*)<\/w:sectPr>$/s.exec(body)!
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(await bareDocx(blocks, { rPrDefault: RPR, sectPr, ...parts }))))
  return docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: FONTS, part: async () => null })
}

type Text = Extract<DrawItem, { t: 'text' }>
const texts = (items: DrawItem[]): Text[] => items.flatMap((i) => (i.t === 'text' ? [i] : i.t === 'group' ? texts(i.items) : []))
const near = (v: number) => Math.round(v * 100) / 100
/** the lines of a page: their text (its spaces are not drawn), the baseline from the top of its text, px */
function linesOf(page: Page): { s: string; y: number }[] {
  const by = new Map<number, Text[]>()
  for (const t of texts(page.items)) by.set(near(t.y - 96), [...(by.get(near(t.y - 96)) ?? []), t])
  return [...by].sort((a, b) => a[0] - b[0]).map(([y, ts]) => ({ y, s: ts.sort((a, b) => a.x - b.x).map((t) => t.text).join('').trim() }))
}
/** how far each line of the first page is below the one before */
const steps = async (body: string, parts?: DocxParts) => {
  const ys = linesOf((await layout(body, parts))[0]).map((l) => l.y)
  return ys.slice(1).map((y, i) => near(y - ys[i]))
}
const WIDE = sect(600, 900)

describe('the height of a line of East Asian text (#1614)', () => {
  test('1.3 of the ascent and descent of its font, by the name of the font', async () => {
    expect(await steps(p(r('国\n国\n国')) + WIDE)).toEqual([26, 26])
    expect(await steps(p(r('가\n가', KO)) + WIDE)).toEqual([near(1.3 * (1.0884 + 0.2417) * EM)])
    // (the first line's baseline: half of what is added is above it)
    expect(linesOf((await layout(p(r('国')) + WIDE))[0])[0].y).toBe(near((0.8594 + 0.15) * EM))
  })

  test('a font for East Asian text gives it to Latin letters, the Latin font of the same run does not', async () => {
    expect(await steps(p(r('a\na\na')) + WIDE)).toEqual([20, 20])
    expect(await steps(p(r('a\na', '<w:rFonts w:ascii="MS Mincho" w:hAnsi="MS Mincho"/>')) + WIDE)).toEqual([26])
    // (only the line with such a character is so high)
    expect(await steps(p(r('a\na国\na\na')) + WIDE)).toEqual([near(4 + (0.8594 + 0.15) * EM), near((0.1406 + 0.15) * EM + 16), 20])
  })

  test('the line gap of the Latin font beside it is not added on top', async () => {
    const high = '<w:rFonts w:ascii="High Test" w:hAnsi="High Test"/>'
    expect(await steps(p(r('a\na', high)) + WIDE)).toEqual([28])
    // (0.8 and a gap of 0.4 above, the East Asian font below)
    expect(await steps(p(r('a国\na国', high)) + WIDE)).toEqual([near((0.8 + 0.4 + 0.1406 + 0.15) * EM)])
  })

  test('a character the font has not is set in another one: Hangul has the lines of that', async () => {
    const latin = '<w:rFonts w:ascii="Latin Test" w:hAnsi="Latin Test" w:eastAsia="Latin Test"/>'
    expect(await steps(p(r('国\n国', latin)) + WIDE)).toEqual([26])
    expect(await steps(p(r('가\n가', latin)) + WIDE)).toEqual([near(1.3 * (1.0884 + 0.2417) * EM)])
  })

  test('an empty paragraph, by the font of its mark; in a line of an exact height the baseline is at 4/5 of it', async () => {
    const mark = '<w:rPr><w:rFonts w:ascii="MS Mincho" w:hAnsi="MS Mincho"/></w:rPr>'
    expect(await steps(p(r('a')) + p('', mark) + p(r('a')) + WIDE)).toEqual([46])
    expect(linesOf((await layout(p(r('国'), '<w:spacing w:line="600" w:lineRule="exact"/>') + WIDE))[0])[0].y).toBe(32)
  })

  test('in a line of an exact height Latin and East Asian text have one baseline', async () => {
    const exact = '<w:spacing w:line="600" w:lineRule="exact"/>'
    expect(await steps(p(r('国\na\n国'), exact) + WIDE)).toEqual([40, 40])
    for (const text of ['a', 'a国']) expect(linesOf((await layout(p(r(text), exact) + WIDE))[0])[0].y).toBe(32)
    // (emphasis marks leave it there)
    expect(linesOf((await layout(p(r('a国', '<w:em w:val="dot"/>'), exact) + WIDE))[0])[0].y).toBe(32)
  })

  test('emphasis marks take a quarter of the height of the text, over it or under it', async () => {
    const marked = (em: string, text = '国') => p(r(text, `<w:em w:val="${em}"/>`))
    const first = async (body: string) => linesOf((await layout(body + WIDE))[0])[0].y
    for (const em of ['dot', 'comma', 'circle', 'underDot']) expect([em, await steps(marked(em, '国\n国') + WIDE)]).toEqual([em, [32.5]])
    expect(await steps(marked('dot', 'a\na') + WIDE)).toEqual([25])
    expect(near((await first(marked('dot'))) - (await first(p(r('国')))))).toBe(6.5)
    expect(near((await first(marked('underDot'))) - (await first(p(r('国')))))).toBe(0)
    // (a multiple has room for them below its text: 39 px, and they are in it)
    const wide = '<w:spacing w:line="360" w:lineRule="auto"/>'
    expect(await steps(p(r('国\n国', '<w:em w:val="dot"/>'), wide) + WIDE)).toEqual([39])
  })

  test('a box around it has room above and below, the marker of a list above', async () => {
    const box = '<w:bdr w:val="single" w:sz="12" w:space="3"/>'
    expect(await steps(p(r('国\n国', box)) + WIDE)).toEqual([26 + 12])
    expect(await steps(p(r('a国\na国', box)) + WIDE)).toEqual([26 + 12])
    const first = async (font: string) => linesOf((await layout(p(r('国'), '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>') + p(r('国')) + WIDE, listParts(`<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/><w:sz w:val="60"/></w:rPr>`)))[0]).map((l) => l.y)
    // (twice as large as the text, which has the line from its baseline down)
    for (const [font, up] of [['Latin Test', 0.8], ['MS Mincho', 0.8594 + 0.15]] as const) expect(await first(font)).toEqual([near(up * 2 * EM), near(up * 2 * EM + 26)])
  })

  test('an equation has lines of its own', async () => {
    const math = (text: string) => `<w:p><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><w:rPr><w:rFonts w:ascii="MS Mincho" w:hAnsi="MS Mincho" w:eastAsia="MS Mincho"/></w:rPr><m:t>${text}</m:t></m:r></m:oMath></w:p>`
    expect(await steps(math('国') + math('年') + WIDE)).toEqual([25])
  })

  test('the guide text of a ruby stands on the letters', async () => {
    const ruby = `<w:r><w:ruby><w:rubyPr/><w:rt>${r('水水', '<w:sz w:val="15"/>')}</w:rt><w:rubyBase>${r('国')}</w:rubyBase></w:ruby></w:r>`
    // (0.8594 of the letters below it, and what of its own is below its baseline)
    expect((await steps(p(ruby) + WIDE))[0]).toBeCloseTo(0.8594 * EM + (0.1406 * EM) / 2, 1)
  })

  test('which fonts are for East Asian text: by any of their names', () => {
    for (const name of ['MS Mincho', 'ＭＳ 明朝', '宋体', 'SimSun', 'Batang', '"Yu Gothic Light", serif', 'Noto Serif CJK JP', '方正书宋']) expect([name, !!eaFont(name)]).toEqual([name, true])
    for (const name of ['Arial', 'Times New Roman', 'Calibri', '', undefined]) expect([name, eaFont(name)]).toEqual([name, undefined])
    // (text of Latin letters in a Latin font is not taken apart: it costs nothing)
    expect(lineParts('The quick fox', { font: 'Arial' })).toBeUndefined()
  })
})
