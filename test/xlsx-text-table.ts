/**
 * A table of cells whose text is wider than they are, for the grid and the web page (`e2e/xlsx-web-text.spec.ts`) and
 * the PDF (`xlsx-web-text.test.ts`). `over`: the columns the text of column `at` may be seen over, from and to (none:
 * nothing stops it on that side).
 */
import { cell } from './xlsx-builder'

export const LONG = 'Revenue report for the year 2026 by region'
const XF = ['', 'centerContinuous', 'right', 'center', 'shrink', 'left']
export const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders>' +
  `<cellXfs count="${XF.length}">${XF.map((a) => (!a ? '<xf/>' : `<xf applyAlignment="1"><alignment ${a === 'shrink' ? 'shrinkToFit="1"' : `horizontal="${a}"`}/></xf>`)).join('')}</cellXfs></styleSheet>`

/** a row of the sheet: its cells by column letter, each a text with a format, or a format alone */
type Row = Record<string, [string, number] | number | { f: string }>
export const TABLE: { row: Row; at: string; over: string }[] = [
  // centred across the selection, over three empty cells set so
  { row: { C: [LONG, 1], D: 1, E: 1 }, at: 'C', over: 'A:' },
  { row: { C: [LONG, 4] }, at: 'C', over: 'C:C' },
  // right-aligned: to the left, as far as a full cell
  { row: { A: ['x', 0], D: [LONG, 2] }, at: 'D', over: 'B:' },
  { row: { D: [LONG, 2] }, at: 'D', over: 'A:' },
  // centred: to both sides, and as far as the full cells beside it
  { row: { D: [LONG, 3] }, at: 'D', over: 'A:' },
  { row: { B: ['x', 0], D: [LONG, 3], F: ['y', 0] }, at: 'D', over: 'C:E' },
  // a formula that shows nothing stops text all the same
  { row: { C: { f: '""' }, D: [LONG, 2] }, at: 'D', over: 'D:' },
  { row: { C: [LONG, 5], D: { f: '""' } }, at: 'C', over: 'A:C' },
  // full neighbours: the side of the alignment stays seen
  { row: { C: ['x', 0], D: [LONG, 2], E: ['y', 0] }, at: 'D', over: 'D:D' },
  // merged cells
  { row: { D: [LONG, 2], E: 0 }, at: 'D', over: 'D:E' },
  // past a hidden column (G)
  { row: { H: [LONG, 2] }, at: 'H', over: 'A:' },
  // left-aligned
  { row: { C: [LONG, 0], F: ['y', 0] }, at: 'C', over: 'A:E' },
]
export const MERGED = TABLE.findIndex((x) => 'E' in x.row && x.row.E === 0)

export const sheetRows = TABLE.map(({ row }, i) => {
  const cells = Object.entries(row).map(([col, v]) => {
    const ref = col + (i + 1)
    if (typeof v === 'number') return `<c r="${ref}" s="${v}"/>`
    if (Array.isArray(v)) return cell(ref, v[0]).replace('<c ', `<c s="${v[1]}" `)
    return cell(ref, { f: v.f, v: '' })
  })
  return `<row r="${i + 1}">${cells.join('')}</row>`
}).join('')
