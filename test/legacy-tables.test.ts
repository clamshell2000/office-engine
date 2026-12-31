/** Tables of older formats: the lines of their cells. */
import { describe, expect, test } from 'bun:test'
import { openDoc } from './legacy-open'
import { odtFile } from './odt-builder'

const CELL = 'fo:border="0.5pt solid #000000" fo:padding="5pt"'
/** a table of one row, a cell for each set of properties */
const odt = (...cells: string[]) =>
  odtFile({
    auto: cells.map((c, i) => `<style:style style:name="C${i}" style:family="table-cell"><style:table-cell-properties ${c}/></style:style>`).join(''),
    body: `<table:table><table:table-column table:number-columns-repeated="${cells.length}"/><table:table-row>${cells.map((_, i) => `<table:table-cell table:style-name="C${i}"><text:p>cell ${i}</text:p></table:table-cell>`).join('')}</table:table-row></table:table><text:p/>`,
  })

describe('ODT', () => {
  test('the padding of a cell is its own, not the distance of its lines too', async () => {
    const d = await openDoc(await odt(CELL, `${CELL} style:border-line-width="0.5pt 0.5pt 0.5pt" fo:border-left="1.5pt double #ff0000"`), 'a.odt')
    const lines = [...d.xml.matchAll(/<w:tcBorders>.*?<\/w:tcBorders>/g)].flatMap((m) => [...m[0].matchAll(/w:space="(\d+)"/g)].map((x) => x[1]))
    expect(lines).toEqual(Array(8).fill('0'))
    expect(d.xml).toContain('<w:tcMar><w:top w:w="100" w:type="dxa"/><w:left w:w="100" w:type="dxa"/>')
    expect(d.tables[0].rows[0].cells[0].pad).toEqual([5, 5, 5, 5])
    // (a paragraph has no such place: there the distance is the line's)
    const p = await openDoc(await odtFile({ body: '<text:p text:style-name="B">x</text:p>', auto: '<style:style style:name="B" style:family="paragraph"><style:paragraph-properties fo:border="0.5pt solid #000000" fo:padding="5pt"/></style:style>' }), 'a.odt')
    expect(p.xml).toMatch(/<w:pBdr><w:top w:val="single" w:sz="4" w:space="5"/)
  })
})
