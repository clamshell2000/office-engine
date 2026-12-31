/** A sheet of tilted headings with borders and fills, for the tests of the grid, the web page and the PDF (#1729) */
import { book } from './xlsx-builder'

const line = (color: string) => ['left', 'right', 'top', 'bottom'].map((s) => `<${s} style="thin"><color rgb="FF${color}"/></${s}>`).join('')
const solid = (color: string) => `<fill><patternFill patternType="solid"><fgColor rgb="FF${color}"/></patternFill></fill>`
/** the formats of the sheet, by what they are */
export const FORMATS = {
  plain: '<xf/>',
  up45: '<xf borderId="1" fillId="2" applyBorder="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" textRotation="45"/></xf>',
  up30: '<xf borderId="1" fillId="2" applyBorder="1" applyFill="1" applyAlignment="1"><alignment textRotation="30"/></xf>',
  down45: '<xf borderId="1" fillId="2" applyBorder="1" applyFill="1" applyAlignment="1"><alignment textRotation="135"/></xf>',
  noBorder: '<xf fillId="2" applyFill="1" applyAlignment="1"><alignment textRotation="45"/></xf>',
  upright: '<xf borderId="1" fillId="3" applyBorder="1" applyFill="1"/>',
  right: '<xf borderId="1" fillId="2" applyBorder="1" applyFill="1" applyAlignment="1"><alignment textRotation="90"/></xf>',
  tilted: '<xf applyAlignment="1"><alignment textRotation="45"/></xf>',
  centred: '<xf fillId="3" applyFill="1" applyAlignment="1"><alignment horizontal="center"/></xf>',
  open: '<xf borderId="1" applyBorder="1" applyAlignment="1"><alignment textRotation="45"/></xf>',
}
type Format = keyof typeof FORMATS
const names = Object.keys(FORMATS) as Format[]
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  `<fills count="4"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>${solid('BDD7EE')}${solid('FFE699')}</fills>` +
  `<borders count="2"><border/><border>${line('203864')}</border></borders><cellXfs count="${names.length}">${Object.values(FORMATS).join('')}</cellXfs><dxfs count="1"><dxf><border>${line('203864')}</border></dxf></dxfs></styleSheet>`

/** px of the heading row and of a column */
export const HIGH = 80
export const WIDE = 40

/** a sheet whose first row, 80 px high, has the `cells` (a format and a text each, null: none), in columns 40 px wide */
export const slantBook = (cells: ([Format, string] | null)[], { tail = '', head = '', rows = '' } = {}) => {
  const first = cells.map((x, c) => (x ? `<c r="${String.fromCharCode(65 + c)}1" s="${names.indexOf(x[0])}"${x[1] ? ` t="inlineStr"><is><t>${x[1]}</t></is></c>` : '/>'}` : '')).join('')
  return book({ styles: STYLES, sheets: [{ name: 'S', head: `${head}<cols><col min="1" max="30" width="5.7109375" customWidth="1"/></cols>`, rows: `<row r="1" ht="60" customHeight="1">${first}</row>${rows}`, tail }] })
}
