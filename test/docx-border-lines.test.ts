/**
 * The kinds of border line of Word (`ST_Border`): how thick each is as a whole for a `w:sz`, what is drawn for it on a
 * page of a PDF, and that the kind and the size come back into a file.
 */
import { describe, expect, test } from 'bun:test'
import { lineCount, lineLayer, parseLine, plainLine, screenLine, sizeOf, strips, styleOf, thickness } from '../src/core/docx/border-lines'
import { borderLine } from '../src/core/docx/layout/para'
import { border } from '../src/core/docx/styles'
import { shownCell } from '../src/core/docx/table-look'
import { borderXml } from '../src/core/docx/writer'
import { borderAttr } from '../src/core/legacy/odf/odt-write-styles'
import type { DrawItem } from '../src/core/draw/types'
import type { Table, TableCell } from '../src/core/docx/types'
import { parseXml } from '../src/core/xml'
import { parseRaw } from '../src/core/raw'

const KINDS = ['single', 'thick', 'double', 'dotted', 'dashed', 'dotDash', 'dotDotDash', 'triple', 'thinThickSmallGap', 'thickThinSmallGap', 'thinThickThinSmallGap', 'thinThickMediumGap', 'thickThinMediumGap', 'thinThickThinMediumGap', 'thinThickLargeGap', 'thickThinLargeGap', 'thinThickThinLargeGap', 'wave', 'doubleWave', 'dashSmallGap', 'dashDotStroked', 'threeDEmboss', 'threeDEngrave', 'outset', 'inset']
const read = (val: string, sz: number) => border(parseXml(`<w:top xmlns:w="w" w:val="${val}" w:sz="${sz}" w:color="112233"/>`))!
const PX = 96 / 72

/** the lines drawn for a horizontal border: where each is (pt below the middle) and how thick */
const drawn = (val: string, sz: number, inner = false) =>
  borderLine(read(val, sz), 0, 0, 100, 0, inner).map((i) => {
    const p = i as Extract<DrawItem, { t: 'path' }>
    const m = p.d[0] as { y: number }
    return [+(m.y / PX).toFixed(3), +(p.stroke!.width / PX).toFixed(3)]
  })

describe('kinds of border line', () => {
  test('the whole thickness goes by the kind: w:sz is that of one line', () => {
    expect([read('double', 24).w, read('triple', 8).w, read('thinThickSmallGap', 24).w, read('thickThinSmallGap', 24).w]).toEqual([9, 5, 4.5, 4.5])
    expect([read('thinThickThinSmallGap', 24).w, read('thinThickMediumGap', 24).w, read('thinThickThinMediumGap', 24).w, read('thinThickLargeGap', 24).w, read('thinThickThinLargeGap', 24).w]).toEqual([6, 6, 9, 5.25, 9])
    expect([read('single', 4).w, read('thick', 24).w, read('dotDash', 8).w, read('double', 4).w]).toEqual([0.5, 3, 1, 1.5])
  })

  test('every kind has its size back from its thickness, and is written as it was', () => {
    for (const val of KINDS)
      for (const sz of [4, 6, 12, 24, 48]) {
        const b = read(val, sz)
        expect(sizeOf(styleOf(val), b.w) * 8).toBeCloseTo(sz, 2)
        const xml = borderXml('w:', 'top', `${b.w}pt ${b.style} ${b.color}`)
        expect(xml).toBe(`<w:top w:val="${val}" w:sz="${sz}" w:space="0" w:color="112233"/>`)
      }
  })

  test('a double line of CSS that is N wide as a whole has lines of a third of it', () => {
    expect(borderXml('w:', 'left', '2.25pt double #000000')).toContain('w:val="double" w:sz="6"')
    expect(borderXml('w:', 'left', '4.5pt double #000000')).toContain('w:val="double" w:sz="12"')
    expect(borderXml('w:', 'left', '3pt ridge #000000')).toContain('w:val="threeDEmboss" w:sz="24"')
  })

  test('what is drawn: thin outside and thick inside, turned on the other side of a box', () => {
    // thinThickSmallGap of 3 pt: 0.75, a gap of 0.75, 3
    expect(drawn('thinThickSmallGap', 24)).toEqual([[-1.875, 0.75], [0.75, 3]])
    expect(drawn('thinThickSmallGap', 24, true)).toEqual([[1.875, 0.75], [-0.75, 3]])
    expect(drawn('thickThinSmallGap', 24)).toEqual([[-0.75, 3], [1.875, 0.75]])
    expect(drawn('triple', 8)).toEqual([[-2, 1], [0, 1], [2, 1]])
    expect(drawn('double', 24)).toEqual([[-3, 3], [3, 3]])
  })

  test('waves and dashes are drawn', () => {
    for (const val of ['wave', 'doubleWave']) {
      const items = borderLine(read(val, 6), 0, 0, 100, 0) as Extract<DrawItem, { t: 'path' }>[]
      expect(items.length).toBe(val === 'wave' ? 1 : 2)
      expect(items[0].d.some((s) => s.k === 'C')).toBe(true)
    }
    const dash = borderLine(read('dotDotDash', 8), 0, 0, 100, 0)[0] as Extract<DrawItem, { t: 'path' }>
    expect(dash.stroke!.dash!.length).toBe(6)
    const stroked = borderLine(read('dashDotStroked', 24), 0, 0, 100, 0)[0] as Extract<DrawItem, { t: 'path' }>
    expect(stroked.fill).toBeDefined()
  })

  test('on screen a border of CSS where CSS has the kind, else a layer under a transparent one', () => {
    expect(screenLine(read('double', 24), 'top')).toEqual({ border: '9pt double #112233' })
    expect(screenLine(read('thick', 24), 'top')).toEqual({ border: '3pt solid #112233' })
    expect(screenLine(read('double', 4), 'top')).toEqual({ border: '2.25pt double #112233' })
    for (const val of KINDS) {
      const shown = screenLine(read(val, 12), 'bottom')
      if (!shown.layer) continue
      expect(shown.border).toEndWith('solid transparent')
      expect(shown.layer).toContain('repeat-x')
    }
    expect(KINDS.filter((v) => screenLine(read(v, 12), 'left').layer).length).toBe(15)
    const svg = decodeURIComponent(lineLayer('triple', 5, '#000000', 'right').split('"')[1].split(',').slice(1).join(','))
    expect(svg.match(/<path/g)!.length).toBe(3)
    expect(plainLine('5pt triple #000000')).toBe('5pt double #000000')
  })

  test('the lines of strips fill the whole and stand apart', () => {
    for (const val of KINDS) {
      const b = read(val, 24)
      const list = strips(b.style, b.w)
      expect(list.length).toBe(lineCount(b.style))
      const last = list[list.length - 1]
      expect(last.at + last.w + (last.wave ?? 0)).toBeCloseTo(b.w)
      expect(thickness(b.style, 3)).toBeCloseTo(b.w)
    }
  })

  test('a document of LibreOffice gets the width of the whole line', () => {
    const attr = (val: string) => borderAttr(parseRaw(`<w:top w:val="${val}" w:sz="8" w:color="000000"/>`)[0] as never)
    expect(attr('triple')).toBe('5pt double #000000')
    expect(attr('double')).toBe('3pt double #000000')
    expect(attr('single')).toBe('1pt solid #000000')
  })
})

describe('the line between two cells', () => {
  const cell = (borders: TableCell['borders'], more: Partial<TableCell> = {}): TableCell => ({ blocks: [], colSpan: 1, rowSpan: 1, borders, pad: [0, 0, 0, 0], ...more })
  const table = (...rows: TableCell[][]): Table => ({ t: 'tbl', cols: [50, 50], rows: rows.map((cells) => ({ cells })) }) as unknown as Table
  const thin = '0.5pt solid #000000'
  const triple = '5pt triple #000000'

  test('is the heavier of the two for both, where one is of several lines', () => {
    const t = table([cell({ r: triple, b: thin }), cell({ l: thin, b: triple })], [cell({ t: triple }), cell({ t: thin })])
    const [[a, b], [c, d]] = t.rows.map((r) => r.cells.map((x) => shownCell(t, x).borders))
    expect([a.r, b.l]).toEqual([triple, triple])
    expect([a.b, c.t]).toEqual([triple, triple])
    expect([b.b, d.t]).toEqual([triple, triple])
    // the model keeps what the cells say
    expect(t.rows[0].cells[1].borders.l).toBe(thin)
  })

  test('a side longer than the one it meets keeps its own, and single lines are left as they are', () => {
    const t = table([cell({ b: triple }), cell({})], [cell({ t: thin }, { colSpan: 2 })])
    expect(shownCell(t, t.rows[1].cells[0]).borders.t).toBe(thin)
    const plain = table([cell({ r: thin }), cell({ l: '3pt solid #000000' })])
    expect(shownCell(plain, plain.rows[0].cells[0])).toBe(plain.rows[0].cells[0])
  })

  test('parseLine reads the model', () => {
    expect(parseLine('4.5pt thinThickSmallGap #ff0000')).toEqual({ w: 4.5, style: 'thinThickSmallGap', color: '#ff0000' })
    expect(parseLine('none')).toBeUndefined()
  })
})
