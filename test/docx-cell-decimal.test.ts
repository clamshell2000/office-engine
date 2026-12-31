/** Numbers of a table's cells at a decimal tab stop without a tab character, in the page layout of the PDF (#1628) */
import { describe, expect, test } from 'bun:test'
import { docxPages, readDocx } from '../src/core/docx/layout'
import { DocxDocument } from '../src/core/docx/parser'
import type { DrawItem } from '../src/core/draw/types'
import { FontBook } from '../src/core/font'
import { OpcPackage } from '../src/core/opc'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { bareDocx, listParts, type DocxParts } from './docx-builder'
import { testFont } from './font-builder'

/** characters one em wide: at 12 pt, 16 px */
const EM = testFont({ family: 'Test Em', advance: 1000, space: 500 })
const RPR = '<w:rFonts w:ascii="Test Em" w:hAnsi="Test Em" w:cs="Test Em"/><w:sz w:val="24"/><w:szCs w:val="24"/>'
const SECT = '<w:pgSz w:w="7200" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>'

/** each line of the first page: its text and where it begins, px from the text margin of the page */
async function lines(body: string, parts: DocxParts = {}) {
  const blob = await bareDocx(body, { settings: '<w:decimalSymbol w:val="."/><w:listSeparator w:val=","/>', rPrDefault: RPR, sectPr: SECT, ...parts })
  const pkg = new OpcPackage(await ZipArchive.open(new BlobSource(blob)))
  const [page] = await docxPages(await readDocx(await DocxDocument.open(pkg, (await pkg.mainPart()).path)), { fonts: new FontBook([{ family: 'Test Em', src: EM }]), part: async () => null })
  const out = new Map<number, { x: number; text: string }>()
  const walk = (items: DrawItem[]) => {
    for (const it of items) {
      if (it.t === 'group') walk(it.items)
      else if (it.t === 'text') {
        const at = out.get(Math.round(it.y))
        if (at) [at.x, at.text] = [Math.min(at.x, it.x), at.text + it.text]
        else out.set(Math.round(it.y), { x: it.x, text: it.text })
      }
    }
  }
  walk(page.items)
  return [...out].sort(([a], [b]) => a - b).map(([, l]) => `${l.text.trim()} ${Math.round(l.x - 96)}`)
}

/** a decimal stop 80 px from the text margin (and what else the paragraph sets) */
const DEC = '<w:tabs><w:tab w:val="decimal" w:pos="1200"/></w:tabs>'
const run = (t: string) => t.split(/([\t\n])/).map((x) => (x === '\t' ? '<w:r><w:tab/></w:r>' : x === '\n' ? '<w:r><w:br/></w:r>' : `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`)).join('')
const p = (text: string, pPr = DEC) => `<w:p><w:pPr>${pPr}</w:pPr>${run(text)}</w:p>`
/** a table of one column, 288 px wide without room at its sides */
const cells = (...paras: string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="4320" w:type="dxa"/><w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="4320"/></w:tblGrid>${paras.map((x) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="4320" w:type="dxa"/></w:tcPr>${x}</w:tc></w:tr>`).join('')}</w:tbl>`

describe('numbers in cells with a decimal tab stop and no tab', () => {
  test('stand with their decimal points below each other; one without a point ends there, and so does text', async () => {
    // (a character is 16 px wide: before the point of 34.50 are two)
    expect(await lines(cells(p('34.50'), p('8.75'), p('200'), p('-7.125'), p('5%'), p('text'), p('.5')))).toEqual(['34.50 48', '8.75 64', '200 32', '-7.125 48', '5% 48', 'text 16', '.5 80'])
    expect(await lines(cells(p('3,5'), p('1.234,5')), { settings: '<w:decimalSymbol w:val=","/><w:listSeparator w:val=";"/>' })).toEqual(['3,5 64', '1.234,5 0'])
  })

  test('outside a table, and with a tab of its own, all is as before', async () => {
    expect(await lines(p('34.50') + p('\t34.50') + cells(p('\t34.50'), p('8\t.5')))).toEqual(['34.50 0', '34.50 48', '34.50 48', '8.5 0'])
  })

  test('each line between line breaks, and each paragraph of a cell', async () => {
    expect(await lines(cells(p('34.5\n8.25\n\n200') + p('6.5')))).toEqual(['34.5 48', '8.25 64', '200 32', '6.5 64'])
  })

  test('a line goes only as far as all of it has room, and breaks where it did', async () => {
    // (288 px: 18 characters)
    expect(await lines(cells(p('1.23456789012345'), p('1.2345678901234567'), p('a text of two lines, no number')))).toEqual(['1.23456789012345 32', '1.2345678901234567 0', 'a text of two lines, 0', 'no number 0'])
    const far = '<w:tabs><w:tab w:val="decimal" w:pos="9000"/></w:tabs>'
    expect(await lines(cells(p('34.50', far)))).toEqual(['34.50 208'])
    expect(await lines(cells(p('34.50', `${DEC}<w:ind w:right="3000"/>`)))).toEqual(['34.50 8'])
  })

  test('the stop is the first one, after the place the text begins at', async () => {
    const tabs = (...t: [string, number][]) => `<w:tabs>${t.map(([v, pos]) => `<w:tab w:val="${v}" w:pos="${pos}"/>`).join('')}</w:tabs>`
    expect(await lines(cells(p('34.50', tabs(['decimal', 1200], ['left', 2400])), p('34.50', tabs(['left', 600], ['decimal', 1200])), p('34.50', tabs(['bar', 600], ['decimal', 1200])), p('34.50', tabs(['right', 1200]))))).toEqual(['34.50 48', '34.50 0', '34.50 48', '34.50 0'])
    // (an indent: counted from the margin of the cell; one past the stop; a hanging one, which is a stop too)
    expect(await lines(cells(p('8.75', `${DEC}<w:ind w:left="600"/>`), p('8.75', `${DEC}<w:ind w:left="1500"/>`), p('8.75', `${DEC}<w:ind w:left="600" w:hanging="300"/>`)))).toEqual(['8.75 64', '8.75 100', '8.75 20'])
  })

  test('not where the paragraph is centered, at the right, right to left or a list item', async () => {
    const jc = (v: string) => `${DEC}<w:jc w:val="${v}"/>`
    expect(await lines(cells(p('34.50', jc('center')), p('34.50', jc('right')), p('34.50', jc('left')), p('34.50', jc('both'))))).toEqual(['34.50 104', '34.50 208', '34.50 48', '34.50 48'])
    expect(await lines(cells(p('34.50', `<w:bidi/>${DEC}`)))).toEqual(['34.50 208'])
    const list = listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1)"/><w:suff w:val="nothing"/>')
    expect(await lines(cells(p('8.75', `<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>${DEC}`)), { ...list })).toEqual(['1)8.75 0'])
  })

  test('in a table in a cell and in a merged cell; not in turned text', async () => {
    const inner = cells(p('8.75'))
    expect(await lines(cells(inner + p('6.5')))).toEqual(['8.75 64', '6.5 64'])
    const turned = (dir: string) => cells(p('8.75')).replace('</w:tcPr>', `${dir}</w:tcPr>`).replace('<w:tr>', '<w:tr><w:trPr><w:trHeight w:val="3000"/></w:trPr>')
    expect(await lines(turned('<w:textDirection w:val="lrTb"/>'))).toEqual(['8.75 64'])
    expect(await lines(turned('<w:textDirection w:val="btLr"/>'))).toEqual(await lines(turned('<w:textDirection w:val="btLr"/>').replaceAll(DEC, '')))
  })
})
