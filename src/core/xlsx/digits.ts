/**
 * The unit of a column's width. The file counts digits of the font of the workbook's Normal style (ECMA-376 Part 1,
 * 18.3.1.13), a digit being the whole number of px Windows gives the widest one on a screen of 96 dpi. Every width in
 * px is made of the file's here, and written back.
 *
 * The number is a table's, never measured: the replicas of a room, and a worker without a document, have to agree on it
 * whatever fonts the computer has.
 *
 * Where the numbers are from:
 * - the width of a digit in the em: the font's own (`hmtx`), rounded at the font's size in whole px;
 * - the sizes at which the font asks for another one: the font's own table of widths on a screen (`hdmx`);
 * - Calibri at 11 pt, and every font under 8 pt: the columns of Excel, as PhpSpreadsheet lists them (MIT,
 *   `Shared/Font.php`). Its other sizes, and Arial from 8 to 20 pt, Calibri 14 and 20 and MS Gothic 11 in the files of
 *   Excel among the tests of XlsxWriter (BSD-2-Clause), are what the rule above gives.
 */

import { namedAlphabet } from '../legacy/rtf/codepage'

/** px of a digit of Calibri 11, the font of a workbook that names none */
export const DIGIT_PX = 7
/** the characters a column has room for in a sheet that does not say (`baseColWidth`) */
const BASE_CHARS = 8

/** a digit's width in the em, and by the size in px what the rounding does not give */
type Digit = [em: number, at?: Record<number, number>]

const CALIBRI: Digit = [1038 / 2048, { 15: 7 }]
const ARIAL: Digit = [1139 / 2048]
const TIMES: Digit = [0.5, { 13: 6, 15: 7, 19: 9, 29: 14 }]
const COURIER: Digit = [1229 / 2048]
/** the half-width digits of the East Asian fonts */
const HALF: Digit = [0.5]

const DIGITS = new Map<string, Digit>([
  ['arial', ARIAL], ['helvetica', ARIAL], ['helvetica neue', ARIAL], ['liberation sans', ARIAL], ['arimo', ARIAL], ['arial unicode ms', ARIAL],
  ['microsoft sans serif', [1139 / 2048, { 19: 10 }]],
  ['arial narrow', [934 / 2048]], ['liberation sans narrow', [934 / 2048]],
  ['times new roman', TIMES], ['times', TIMES], ['liberation serif', TIMES], ['tinos', TIMES],
  ['courier new', COURIER], ['courier', COURIER], ['liberation mono', COURIER], ['cousine', COURIER],
  ['verdana', [1302 / 2048]],
  ['tahoma', [1118 / 2048]],
  ['georgia', [1257 / 2048, { 11: 8, 12: 8, 13: 9 }]],
  ['trebuchet ms', [1074 / 2048]],
  ['comic sans ms', [1250 / 2048]],
  ['impact', [1109 / 2048, { 12: 7, 36: 20 }]],
  // (as Selawik has it, Microsoft's font of the same widths)
  ['segoe ui', [1104 / 2048]],
  ...['ms gothic', 'ms pgothic', 'ms ui gothic', 'ms mincho', 'ms pmincho', 'yu gothic', 'simsun', 'nsimsun', 'simhei', 'kaiti', 'fangsong', 'dengxian', 'mingliu', 'pmingliu', 'batang', 'malgun gothic',
    'yu gothic light', 'yu gothic medium', 'yu mincho', 'meiryo', 'dengxian light', 'microsoft yahei', 'microsoft jhenghei', 'gulim', 'dotum'].map((n): [string, Digit] => [n, HALF]),
])
/** a font named in Chinese, Japanese or Korean */
const EAST_ASIAN = /[\u3040-\u30ff\u3400-\u9fff\uac00-\ud7af\uff00-\uffef]/

/** the largest font Excel has: a file may say any number */
const MAX_PT = 409

/** by whole points: under 8 pt Excel's columns are the same in every font */
const SMALL = [2, 2, 2, 3, 3, 4, 5, 5]

/**
 * px of the widest digit of a font of `pt` points. One that is not in the table counts as Calibri (Aptos Narrow is as
 * wide at 11 pt).
 */
export function digitPx(name: string | undefined, pt: number | undefined): number {
  const size = pt && pt > 0 ? Math.min(MAX_PT, pt) : 11
  if (size < 8) return SMALL[Math.floor(size)]
  const own = (name ?? '').trim()
  // ("Arial Cyr", "Arial CE": Arial, as old Windows listed it once for each alphabet)
  const key = (namedAlphabet(own)?.name ?? own).toLowerCase()
  const [em, at] = DIGITS.get(key) ?? (EAST_ASIAN.test(key) ? HALF : CALIBRI)
  const px = Math.round((size * 4) / 3)
  return at?.[px] ?? Math.round(em * px)
}

/** px of a column's width that hold no character: a margin at each side, and the gridline */
export const columnPad = (digit: number): number => 2 * Math.ceil(digit / 4) + 1

/** px of a column `width` digits wide */
export const columnPx = (width: number, digit: number): number => Math.round(width * digit)

/** the width in the file of a column of `px` */
export const columnWidth = (px: number, digit: number): number => +(px / digit).toFixed(4)

/**
 * px of a column that has no width of its own, in a sheet that says none either: room for `chars` characters, rounded
 * up to a multiple of 8 (Microsoft's article Q214123, "Description of how column widths are determined in Excel").
 */
export const defaultColumnPx = (digit: number, chars = BASE_CHARS): number => Math.ceil((chars * digit + columnPad(digit)) / 8) * 8
