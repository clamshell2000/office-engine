/** Text at a tab stop past the edge of a slide's box, in its PDF (#1340) */
import { describe, expect, test } from 'bun:test'
import { layoutParagraphs, type ParaSpec } from '../src/core/draw/text'
import { FontBook } from '../src/core/font/book'

const style = { font: 'Arial', size: 16, color: { r: 0, g: 0, b: 0, a: 1 } }
const WIDTH = 300
const para = (text: string, pos: number, a: 'left' | 'center' | 'right' | 'decimal', over: Partial<ParaSpec> = {}): ParaSpec => ({
  runs: [{ text, style }], align: 'left', marL: 0, indent: 0, before: 0, after: 0, emptySize: 16, tabDef: 96, tabs: [{ pos, a }], ...over,
})
/** the lines, and where what follows the tab ends */
async function laid(p: ParaSpec, wrap = true) {
  const out = await layoutParagraphs(new FontBook([]), [p], WIDTH, { wrap })
  const end = out.items.reduce((m, x) => (x.t === 'text' ? Math.max(m, x.x + x.advances.reduce((n, w) => n + w, 0)) : m), 0)
  return { lines: out.lines!.length, end: Math.round(end * 10) / 10 }
}

describe('a tab stop past the edge of a box', () => {
  for (const a of ['right', 'center', 'decimal'] as const)
    test(`a ${a} stop: the text stays on its line and ends at the edge`, async () => {
      expect(await laid(para('Rent\t1,200', WIDTH + 40, a))).toEqual({ lines: 1, end: WIDTH })
    })

  test('a stop inside the box, or at its edge, is where it says', async () => {
    expect(await laid(para('Rent\t1,200', WIDTH - 50, 'right'))).toEqual({ lines: 1, end: WIDTH - 50 })
    expect(await laid(para('Rent\t1,200', WIDTH, 'right'))).toEqual({ lines: 1, end: WIDTH })
  })

  test('after the hanging bullet of a list item', async () => {
    const bullet = { text: '•', style }
    expect(await laid(para('Rent\t1,200', WIDTH + 40, 'right', { bullet, marL: 24, indent: -24 }))).toEqual({ lines: 1, end: WIDTH })
    expect(await laid(para('Rent\t1,200', WIDTH - 50, 'right', { bullet, marL: 24, indent: -24 }))).toEqual({ lines: 1, end: WIDTH - 50 })
  })

  test('where lines do not wrap, the box goes as far as the stop', async () => {
    expect(await laid(para('Rent\t1,200', WIDTH + 40, 'right'), false)).toEqual({ lines: 1, end: WIDTH + 40 })
  })

  test('text too long for the line with it wraps', async () => {
    expect((await laid(para(`${'Rent '.repeat(7)}\t1,200`, WIDTH + 40, 'right'))).lines).toBe(2)
  })
})
