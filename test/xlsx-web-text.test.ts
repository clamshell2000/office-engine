/** The columns a cell's text is seen over on a printed page are those of the grid and of the web page (#1295) */
import { expect, test } from 'bun:test'
import type { DrawItem } from '../src/core/draw/types'
import { workbookPages } from '../src/core/xlsx/draw'
import { Engine } from '../src/core/worker/engine'
import { FontBook } from '../src/core/font/book'
import { testFont } from './font-builder'
import { book } from './xlsx-builder'
import { LONG, MERGED, sheetRows, STYLES, TABLE } from './xlsx-text-table'

/** every character 1 em wide: each text is wider than the room any cell of the table gives it */
const EM = testFont({ family: 'Arial', advance: 1000, space: 500 })

/** the clips of the long texts of a page, by the top of each */
function clips(items: DrawItem[], clip?: { x0: number; x1: number; y: number }, out = new Map<number, [number, number]>()): Map<number, [number, number]> {
  for (const it of items) {
    if (it.t === 'group') {
      const c = it.clip as { x: number; y: number }[] | undefined
      clips(it.items, c ? { x0: c[0].x, x1: c[1].x, y: c[0].y } : clip, out)
    } else if (it.t === 'text' && clip && LONG.startsWith(it.text.slice(0, 7))) out.set(Math.round(clip.y), [clip.x0, clip.x1])
  }
  return out
}

test('the printed page stops a text where the grid stops it', async () => {
  const engine = new Engine(() => {})
  await engine.open(
    await book({
      styles: STYLES,
      sheets: [
        {
          name: 'S',
          rows: sheetRows,
          head: '<cols><col min="1" max="8" width="10" customWidth="1"/><col min="7" max="7" width="10" customWidth="1" hidden="1"/></cols>',
          tail: `<mergeCells count="1"><mergeCell ref="D${MERGED + 1}:E${MERGED + 1}"/></mergeCells>`,
        },
      ],
    }),
    { name: 'book.xlsx' },
  )
  const wb = (engine as unknown as { xlsx: Parameters<typeof workbookPages>[0] }).xlsx
  const { pages } = await workbookPages(wb, [0], { fonts: new FontBook([{ family: 'Arial', src: EM }]), part: async () => null, date: new Date(0), file: 'book.xlsx', onWarning: () => {} })
  const got = [...clips(pages[0].items)].sort((a, b) => a[0] - b[0]).map((x) => x[1])
  expect(got.length).toBe(TABLE.length)
  // (columns A … F are 10 digits of Arial 11, 8 px each, G is hidden; the page's cells are placed from its margin)
  const COL = 80
  const margin = 0
  const colAt = (x: number) => 'ABCDEFH'[Math.round((x - margin) / COL)]
  const off = TABLE.flatMap(({ over }, i) => {
    const [from, to] = over.split(':')
    const [x0, x1] = got[i]
    // (`to` none: at least to the last column printed)
    const ok = (from === 'A' ? Math.round(x0 - margin) <= 0 : colAt(x0) === from) && (to ? colAt(x1 - COL) === to : x1 - margin >= 7 * COL)
    return ok ? [] : [{ row: i + 1, over, clip: [x0 - margin, x1 - margin] }]
  })
  expect(off).toEqual([])
})
