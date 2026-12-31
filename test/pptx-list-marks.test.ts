/**
 * The marks of lists on a slide, as PowerPoint draws them: the letters of every numbering scheme (#1791), what a mark takes
 * from its text (#1783), where it stands (#1787) and that it does not move the lines (#1659)
 */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font/book'
import { slidePage } from '../src/core/pptx/draw'
import type { DrawItem } from '../src/core/draw/types'
import { autoNum, plainNumber } from '../src/core/pptx/numbering'
import type { SlideModel } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { PptxEditor } from '../src/react/pptx/PptxEditor'
import { buildDeck } from './pptx-delete-deck'

const emu = (px: number) => Math.round(px * 9525)
const run = (text: string, attrs = '', kids = '') => `<a:r><a:rPr lang="en-US" sz="1500"${attrs}>${kids}<a:latin typeface="Arial"/></a:rPr><a:t>${text}</a:t></a:r>`
const NUM = '<a:buAutoNum type="arabicPeriod"/>'
const DOT = '<a:buFont typeface="Arial"/><a:buChar char="•"/>'
const item = (runs: string, mark = NUM, { marL = 40, indent = -40, a = '' } = {}) => `<a:p><a:pPr marL="${emu(marL)}" indent="${emu(indent)}" ${a}>${mark}</a:pPr>${runs}</a:p>`

async function slide(paras: string, lst = '') {
  const shape = `<p:sp><p:nvSpPr><p:cNvPr id="2" name="s"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${emu(400)}" cy="${emu(300)}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr lIns="0" rIns="0" tIns="0" bIns="0"/><a:lstStyle>${lst}</a:lstStyle>${paras}</p:txBody></p:sp>`
  const engine = new Engine(() => {})
  await engine.open(await buildDeck({ els: [[2, shape]], rels: [], parts: {}, types: {} }), {})
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  const el = model.els.find((e) => e.t === 'shape' && e.sid === 2)
  if (el?.t !== 'shape' || !el.text) throw new Error('no text')
  return { engine, model, text: el.text }
}
/** b, i, s (struck through), the letter spacing and the font of each paragraph's mark */
const looks = async (paras: string, lst = '') =>
  (await slide(paras, lst)).text.paras.map(({ bullet: b }) => b && [b.b && 'b', b.i && 'i', b.strike && 's', b.spc, b.sz].filter(Boolean).join(' '))

/** what the PDF draws: each piece of text and each line, where it is on the page */
async function drawn(paras: string) {
  const page = await slidePage((await slide(paras)).model, { fonts: new FontBook([]), part: async () => null })
  const text: { s: string; x: number; y: number; font: string }[] = []
  const lines: { x: number; w: number }[] = []
  const walk = (items: DrawItem[]) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items)
      else if (it.t === 'text') text.push({ s: it.text, x: it.x, y: it.y, font: String(it.font) })
      else if (it.t === 'path') {
        const xs = it.d.flatMap((s) => ('x' in s ? [s.x] : []))
        if (xs.length) lines.push({ x: Math.min(...xs), w: Math.max(...xs) - Math.min(...xs) })
      }
    }
  }
  walk(page.items)
  return { text, lines }
}

describe('the numbers of every scheme (#1791)', () => {
  const at = (type: string, ...n: number[]) => n.map((k) => autoNum(type, k)).join(' ')

  test('letters: each once, then doubled, then three times; Hebrew adds its last one', () => {
    expect(at('alphaLcPeriod', 1, 26, 27, 52, 53, 780, 781)).toBe(`a. z. aa. zz. aaa. ${'z'.repeat(30)}. a.`)
    expect(at('alphaUcParenBoth', 1, 28)).toBe('(A) (BB)')
    expect(at('thaiAlphaPeriod', 1, 2, 3, 40, 41, 42, 60)).toBe('ก. ข. ค. อ. ฮ. กก. ถถ.')
    expect(at('thaiAlphaParenR', 4)).toBe('ง)')
    expect(at('thaiAlphaParenBoth', 5)).toBe('(จ)')
    expect(at('hindiAlphaPeriod', 1, 2, 16, 17, 33)).toBe('अ. आ. औ. अअ. अअअ.')
    expect(at('hindiAlpha1Period', 1, 2, 34, 35, 60)).toBe('क. ख. ह. कक. यय.')
    expect(at('arabic1Minus', 1, 2, 3, 28, 29, 57, 393)).toBe('أ- ب- ت- ي- أأ- أأأ- أ-')
    expect(at('arabic2Minus', 1, 2, 3, 28, 29)).toBe('أ- ب- ج- ظ- أأ-')
    expect(at('hebrew2Minus', 1, 2, 22, 23, 24, 44, 45, 393)).toBe('א- ב- ת- את- בת- תת- אתת- א-')
  })

  test('East Asian numbers are written digit by digit from where PowerPoint does so, and ❶ begins again after ❿', () => {
    expect(at('ea1ChsPeriod', 1, 10, 11, 20, 99, 100, 120)).toBe('一. 十. 十一. 二十. 九十九. 一○○. 一二○.')
    expect(at('ea1ChtPlain', 10, 19, 20, 21, 101)).toBe('十 十九 二○ 二一 一○一')
    expect(at('ea1JpnKorPeriod', 9, 10, 11, 60)).toBe('九. 一○. 一一. 六○.')
    expect(at('ea1JpnChsDbPeriod', 10)).toBe('一○．')
    expect(at('circleNumWdBlackPlain', 1, 10, 11, 60)).toBe('❶ ❿ ❶ ❿')
    expect(at('circleNumWdWhitePlain', 10, 12)).toBe('⑩ ②')
    expect(at('circleNumDbPlain', 1, 20, 21)).toBe('① ⑳ 21')
  })

  test('those that were right are as they were; a start number a file should not have is written in digits', () => {
    expect(at('arabicPeriod', 1, 60)).toBe('1. 60.')
    expect(at('romanUcParenR', 4, 60)).toBe('IV) LX)')
    expect(at('arabicDbPlain', 60)).toBe('６０')
    expect(at('thaiNumPeriod', 60)).toBe('๖๐.')
    expect(at('hindiNumParenR', 60)).toBe('६०)')
    for (const type of ['alphaLcPeriod', 'ea1ChsPeriod', 'hebrew2Minus', 'circleNumWdBlackPlain']) for (const n of [0, -3, 2 ** 31]) expect(autoNum(type, n).length).toBeLessThan(40)
    expect(at('ea1ChsPeriod', 0)).toBe('0.')
  })

  test('where no font has the letters, a PDF says the number they stand for', async () => {
    for (const type of ['thaiAlphaPeriod', 'hindiAlphaPeriod', 'hindiAlpha1Period', 'arabic1Minus', 'arabic2Minus', 'hebrew2Minus']) for (const n of [1, 2, 17, 45, 120]) expect([type, parseInt(plainNumber(autoNum(type, n), type))]).toEqual([type, n])
    const { text } = await drawn(item(run('x'), '<a:buAutoNum type="thaiAlphaParenBoth" startAt="43"/>') + item(run('x'), '<a:buAutoNum type="hebrew2Minus" startAt="3"/>'))
    expect(text.map((t) => t.s).filter((s) => s !== 'x')).toEqual(['(43)', '3-'])
  })
})

describe('what a mark takes from its text (#1783)', () => {
  test('a number is bold, slanted, struck through and spaced as the first text is; a character is struck through only', async () => {
    const all = ' b="1" i="1" strike="sngStrike" spc="300" u="sng" cap="all" baseline="30000"'
    expect(await looks(item(run('a', all)) + item(run('a', all), DOT) + item(run('a')))).toEqual(['b i s 3 15', 's 15', '15'])
    expect(await looks(item(run('a') + run('b', all)) + item(run('a', ' b="1"') + run('b')))).toEqual(['15', 'b 15'])
  })

  test('a run without characters decides nothing, a line break and a field do, and so does a style', async () => {
    const br = '<a:br><a:rPr lang="en-US" sz="1500" b="1"/></a:br>'
    const field = '<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US" sz="1500" b="1"/><a:t>1</a:t></a:fld>'
    expect(await looks(item('<a:r><a:rPr lang="en-US" sz="4000" b="1"/><a:t></a:t></a:r>' + run('a')) + item(run('') + run('a', ' i="1"')) + item(br + run('a')) + item(field + run('a')))).toEqual(['15', 'i 15', 'b 15', 'b 15'])
    const lst = '<a:lvl1pPr><a:defRPr b="1" strike="sngStrike"/></a:lvl1pPr>'
    expect(await looks(item(run('a')) + item(run('a', ' b="0"')) + item(run('a'), DOT), lst)).toEqual(['b s 15', 's 15', 's 15'])
  })

  test('a number is in the font of its text, not in `buFont`, and what is said of the mark goes over the text', async () => {
    const red = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
    const { text } = await slide(item(run('a', ' b="1"', red), '<a:buClr><a:srgbClr val="00FF00"/></a:buClr><a:buSzPct val="200000"/><a:buFont typeface="Courier New"/>' + NUM) + item(run('', '', red) + run('a')) + item(run('a', '', red)))
    const [said, none, plain] = text.paras.map((p) => p.bullet!)
    expect(said).toMatchObject({ b: true, sz: 30, color: '#00ff00' })
    expect(said.font).toContain('Arial')
    expect(none.color).not.toBe('#ff0000')
    expect(plain.color).toBe('#ff0000')
  })

  test('while it is edited the number follows the text at once', async () => {
    const { engine, text } = await slide(item(run('a')) + item(run('b'), DOT))
    const editor = new PptxEditor({ call: (m: string, ...a: unknown[]) => engine.call(m as 'save', a) } as unknown as DocumentClient)
    ;(editor as unknown as { adopt: () => void }).adopt = () => {}
    editor.begin(0, 2, text)
    editor.input.lastSel = { a: { pa: '0', o: 0 }, f: { pa: '1', o: 1 } }
    const marks = () => editor.text()!.paras.map((p) => [!!p.bullet!.b, !!p.bullet!.i, !!p.bullet!.strike])
    editor.toggle('b')
    editor.toggle('strike')
    expect(marks()).toEqual([[true, false, true], [false, false, true]])
    editor.toggle('b')
    expect(marks()).toEqual([[false, false, true], [false, false, true]])
  })

  test('the PDF draws it so, the line through the text over the gap too', async () => {
    const { text, lines } = await drawn(item(run('a', ' b="1" i="1" strike="sngStrike"')))
    expect(text[0].s).toBe('1.')
    expect(text[0].font).toBe('Helvetica-BoldOblique')
    expect(lines.some((l) => Math.abs(l.x) < 0.01 && Math.abs(l.w - 40) < 0.01)).toBe(true)
  })
})

describe('where a mark stands (#1787) in the PDF', () => {
  const places = async (opts: Parameters<typeof item>[2], mark = DOT) => {
    const { text } = await drawn(item(run('text'), mark, opts))
    const m = text.find((t) => t.s !== 'text')!
    return { mark: m.x, text: text.find((t) => t.s === 'text')!.x }
  }
  test('at the start of the indent, however the text is aligned', async () => {
    for (const algn of ['l', 'ctr', 'r', 'just', 'dist']) {
      const p = await places({ a: `algn="${algn}"` })
      expect([algn, p.text - p.mark]).toEqual([algn, expect.closeTo(40, 3)])
    }
    const width = 0.35 * 20
    for (const algn of ['l', 'ctr', 'r']) {
      const p = await places({ a: `algn="${algn}" rtl="1"` })
      const end = p.text + (0.278 * 2 + 0.556 + 0.5) * 20
      expect([algn, p.mark + width - end]).toEqual([algn, expect.closeTo(40, 0)])
    }
  })
  test('no indent leaves no gap, a first line further in has the mark at its margin, and none stands outside the box', async () => {
    const none = await places({ marL: 0, indent: 0 })
    expect([none.mark, none.text]).toEqual([0, expect.closeTo(7, 3)])
    expect(await places({ marL: 50, indent: 30 })).toEqual({ mark: 50, text: 80 })
    expect(await places({ marL: 20, indent: -60 })).toEqual({ mark: 0, text: 60 })
  })
})

test('the lines of a list are as high as those of its text, whatever the size of its marks (#1659)', async () => {
  const lines = async (mark: string, spacing = '') => (await drawn([1, 2, 3].map((n) => item(run(`t${n}`), spacing + mark)).join(''))).text.filter((t) => t.s[0] === 't').map((t) => +t.y.toFixed(3))
  for (const spacing of ['', '<a:lnSpc><a:spcPct val="80000"/></a:lnSpc>', '<a:lnSpc><a:spcPts val="2000"/></a:lnSpc>']) {
    const plain = await lines('<a:buNone/>', spacing)
    for (const size of ['<a:buSzPct val="25000"/>', '<a:buSzPct val="100000"/>', '<a:buSzPct val="400000"/>', '<a:buSzPts val="7200"/>']) for (const mark of [DOT, NUM]) expect(await lines(size + mark, spacing)).toEqual(plain)
  }
  // (one before a line with nothing but a break: that line is as high as the text of the break, and the mark stands in it)
  const { text } = await drawn(item('<a:br><a:rPr lang="en-US" sz="1500"/></a:br>' + run('after'), DOT))
  expect(text.map((t) => [t.s, Math.round(t.y)])).toEqual([['•', 19], ['after', 43]])
})
