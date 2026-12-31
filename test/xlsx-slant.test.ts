/** Borders and fills of a cell with tilted text lean with it, as in Excel (#1729): the rule, and the printed pages */
import { describe, expect, test } from 'bun:test'
import type { DrawItem } from '../src/core/draw/types'
import { workbookPages } from '../src/core/xlsx/draw'
import { FontBook } from '../src/core/font/book'
import { fitNumber, numberRoom, tiltsOut } from '../src/core/xlsx/fit'
import { leanBy, leanOf, leanText } from '../src/core/xlsx/slant'
import { Engine } from '../src/core/worker/engine'
import { testFont } from './font-builder'
import { HIGH, slantBook, WIDE } from './xlsx-slant-book'

const LINE = '1px solid #203864'

/** the closed outlines (fills) and the lines of a page, as `x,y` px of their points, and its texts with where they are */
async function drawn(cells: Parameters<typeof slantBook>[0], more?: Parameters<typeof slantBook>[1], page = 0) {
  const engine = new Engine(() => {})
  await engine.open(await slantBook(cells, more), { name: 'book.xlsx' })
  const wb = (engine as unknown as { xlsx: Parameters<typeof workbookPages>[0] }).xlsx
  const { pages } = await workbookPages(wb, [0], { fonts: new FontBook([{ family: 'Calibri', src: testFont({ family: 'Calibri', advance: 500 }) }]), part: async () => null, date: new Date(0), file: 'book.xlsx', onWarning: () => {} })
  const boxes: string[] = []
  const lines: string[] = []
  const texts: { text: string; turned: boolean }[] = []
  const walk = (items: DrawItem[], turned = false) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items, turned || (!!it.transform && Math.abs(it.transform[1]) > 1e-6))
      else if (it.t === 'text') texts.push({ text: it.text, turned })
      else if (it.t === 'path') {
        const at = it.d.flatMap((s) => ('x' in s ? [`${Math.round(s.x)},${Math.round(s.y)}`] : [])).join(' ')
        if (it.fill) boxes.push(at)
        // (not the gridlines)
        else if (it.stroke!.width === 1) lines.push(at)
      }
    }
  }
  walk(pages[page].items)
  // (how wide the printed columns are: the first clip of the page is that of its cells)
  const clips = (items: DrawItem[]): number[] => items.flatMap((it) => (it.t === 'group' ? [...(it.clip ? [Math.max(...it.clip.flatMap((s) => ('x' in s ? [s.x] : [])))] : []), ...clips(it.items)] : []))
  const wide = clips(pages[page].items)[0]
  return { boxes, lines, texts, wide, pages: pages.length }
}

describe('which cells lean', () => {
  test('one with tilted text and a border', () => {
    expect(leanOf({ textRotate: 45, borderLeft: LINE })).toBe(45)
    expect(leanOf({ textRotate: -30, borderBottom: LINE })).toBe(-30)
    // no border, turned by a right angle, stacked, upright, a checkbox
    const upright: (Record<string, string | number> | undefined)[] = [{ textRotate: 45, background: '#fff' }, { textRotate: 90, borderLeft: LINE }, { textRotate: -90, borderLeft: LINE }, { textRotate: 255, borderLeft: LINE }, { borderLeft: LINE }, { textRotate: 45, borderLeft: LINE, checkbox: 1 }, undefined]
    for (const css of upright) expect(leanOf(css)).toBe(0)
  })

  test('the top edge is as far from the bottom one as the text goes', () => {
    expect(leanBy(45, 80)).toBeCloseTo(80)
    expect(leanBy(30, 80)).toBeCloseTo(138.56, 1)
    expect(leanBy(-45, 80)).toBeCloseTo(-80)
  })

  test('a text stands on the bottom edge and goes along the slant', () => {
    // in the middle both ways: the middle of the box, half the lean from the middle of the column
    expect(leanText(45, 40, 80, 30, 18, 'center', 'center', 3, 3)).toEqual({ x: expect.closeTo(60), up: 40 })
    expect(leanText(-45, 40, 80, 30, 18, 'center', 'center', 3, 3)).toEqual({ x: expect.closeTo(-20), up: 40 })
    // at the bottom its lowest corner is on the edge, at the top its highest one
    const half = (30 + 18) * Math.SQRT1_2 / 2
    expect(leanText(45, 40, 80, 30, 18, 'center', 'bottom', 3, 3).up).toBeCloseTo(half + 1)
    expect(leanText(45, 40, 80, 30, 18, 'center', 'top', 3, 3).up).toBeCloseTo(80 - half)
  })

  test('a number is not held by the width of its column', () => {
    const css = { textRotate: 45, borderLeft: LINE }
    expect(fitNumber('2024', numberRoom(20, 80, 45, 18, tiltsOut(css)), 20, (s) => s.length * 7, true).text).toBe('2024')
    expect(tiltsOut({ textRotate: 45 })).toBe(false)
  })
})

describe('the printed page', () => {
  test('two headings beside each other: the fills lean, the line between them is one', async () => {
    const { boxes, lines, texts } = await drawn([null, ['up45', 'North'], ['up45', 'South']])
    const [x, y] = boxes[1].split(' ')[0].split(',').map(Number)
    const p = (dx: number, dy: number) => `${x + dx},${y + dy}`
    expect(boxes.slice(1)).toEqual([0, WIDE].map((c) => [p(c, 0), p(c + HIGH, -HIGH), p(c + HIGH + WIDE, -HIGH), p(c + WIDE, 0)].join(' ')))
    const sloped = lines.filter((l) => new Set(l.split(' ').map((q) => q.split(',')[0])).size === 2 && new Set(l.split(' ').map((q) => q.split(',')[1])).size === 2)
    expect(sloped).toEqual([0, WIDE, 2 * WIDE].map((c) => `${p(c, 0)} ${p(c + HIGH, -HIGH)}`))
    // no line stands upright
    expect(lines.filter((l) => new Set(l.split(' ').map((q) => q.split(',')[0])).size === 1)).toEqual([])
    expect(texts.map((t) => t.text)).toEqual(['North', 'South'])
    expect(texts.every((t) => t.turned)).toBe(true)
  })

  test('an empty one, a merged one and one without a border stay upright', async () => {
    const upright = (box: string) => new Set(box.split(' ').map((q) => q.split(',')[0])).size === 2
    for (const [cells, more] of [
      [[['up45', '']], {}],
      [[['noBorder', 'none']], {}],
      [[['up45', 'over two'], ['up45', '']], { tail: '<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>' }],
    ] as const) {
      const { boxes } = await drawn(cells.map((c) => [...c] as ['up45', string]), more)
      expect(boxes.length).toBeGreaterThan(1)
      expect(boxes.slice(1).every(upright)).toBe(true)
    }
  })

  test('a heading that leans past the last column brings the columns it needs onto the page, and over a page break', async () => {
    // (the page is cut after column A: the box of the heading in A goes on over the next one)
    const { boxes, pages } = await drawn([['up45', 'North'], null, null], { tail: '<colBreaks count="1" manualBreakCount="1"><brk id="1" max="1048575" man="1"/></colBreaks>' }, 1)
    expect(pages).toBe(2)
    expect(boxes.length).toBe(2)
    expect(boxes[1].split(' ').length).toBe(4)
  })

  test('a heading whose border is a conditional format’s brings those columns too', async () => {
    const rule = { tail: '<conditionalFormatting sqref="A1"><cfRule type="expression" dxfId="0" priority="1"><formula>TRUE</formula></cfRule></conditionalFormatting>' }
    const [ruled, own, none] = [await drawn([['tilted', 'North']], rule), await drawn([['up45', 'North']]), await drawn([['tilted', 'North']])]
    expect(ruled.wide).toBeCloseTo(own.wide)
    expect(none.wide).toBeLessThan(own.wide)
  })
})
