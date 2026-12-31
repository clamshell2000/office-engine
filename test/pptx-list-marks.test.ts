/** The marks of lists on a slide, as PowerPoint draws them: the letters of every numbering scheme (#1791) */
import { describe, expect, test } from 'bun:test'
import { FontBook } from '../src/core/font/book'
import { slidePage } from '../src/core/pptx/draw'
import type { DrawItem } from '../src/core/draw/types'
import { autoNum, plainNumber } from '../src/core/pptx/numbering'
import type { SlideModel } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'
import { buildDeck } from './pptx-delete-deck'

const emu = (px: number) => Math.round(px * 9525)
const run = (text: string, attrs = '', kids = '') => `<a:r><a:rPr lang="en-US" sz="1500"${attrs}>${kids}<a:latin typeface="Arial"/></a:rPr><a:t>${text}</a:t></a:r>`
const NUM = '<a:buAutoNum type="arabicPeriod"/>'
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
