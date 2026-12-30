// The page setup of OpenDocument spreadsheets (and, for the space of headers, text documents): headers and footers.
import { describe, expect, test } from 'bun:test'
import { convertFlatOdf } from '../src/core/legacy'
import { BlobSource } from '../src/core/source'
import { parseHeaderFooter } from '../src/core/xlsx/pagesetup'
import { ZipArchive } from '../src/core/zip'

const NS = ['office:office', 'style:style', 'text:text', 'table:table', 'fo:xsl-fo-compatible', 'svg:svg-compatible', 'meta:meta']
  .map((n) => `xmlns:${n.split(':')[0]}="urn:oasis:names:tc:opendocument:xmlns:${n.split(':')[1]}:1.0"`)
  .join(' ')

const LIBRE = 'LibreOffice/25.2.1.2$MacOSX_AARCH64'
/** a header of 0.5 cm and 0.25 cm of space as LibreOffice writes them */
const LAYOUT =
  '<style:page-layout style:name="pm"><style:page-layout-properties fo:margin-top="2cm" fo:margin-bottom="2cm"/>' +
  '<style:header-style><style:header-footer-properties fo:min-height="0.75cm" fo:margin-bottom="0.25cm"/></style:header-style>' +
  '<style:footer-style><style:header-footer-properties fo:min-height="0.75cm" fo:margin-top="0.25cm"/></style:footer-style></style:page-layout>'

const p = (inner: string) => `<text:p>${inner}</text:p>`
const span = (style: string, text: string) => `<text:span text:style-name="${style}">${text}</text:span>`
const region = (side: string, inner: string) => `<style:region-${side}>${p(inner)}</style:region-${side}>`
const textStyle = (name: string, attrs: string) => `<style:style style:name="${name}" style:family="text"><style:text-properties ${attrs}/></style:style>`

function doc(kind: 'spreadsheet' | 'text', master: string, o: { generator?: string; auto?: string } = {}): Uint8Array {
  const body = kind === 'spreadsheet' ? '<table:table table:name="A" table:style-name="ta"><table:table-row><table:table-cell><text:p>x</text:p></table:table-cell></table:table-row></table:table>' : p('x')
  return new TextEncoder().encode(
    `<?xml version="1.0"?><office:document ${NS} office:mimetype="application/vnd.oasis.opendocument.${kind}">` +
      (o.generator ? `<office:meta><meta:generator>${o.generator}</meta:generator></office:meta>` : '') +
      `<office:automatic-styles>${LAYOUT}<style:style style:name="ta" style:family="table" style:master-page-name="Default"/>${o.auto ?? ''}</office:automatic-styles>` +
      `<office:master-styles><style:master-page style:name="Default" style:page-layout-name="pm">${master}</style:master-page></office:master-styles>` +
      `<office:body><office:${kind}>${body}</office:${kind}></office:body></office:document>`,
  )
}

async function part(bytes: Uint8Array, path: string) {
  const { file } = await convertFlatOdf(bytes)
  return (await ZipArchive.open(new BlobSource(file))).text(path)
}
const sheet = (master: string, o?: Parameters<typeof doc>[2]) => part(doc('spreadsheet', master, o), 'xl/worksheets/sheet1.xml')
const unescaped = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&amp;/g, '&')
const element = (xml: string, name: string) => {
  const m = new RegExp(`<${name}>([^<]*)</${name}>`).exec(xml)
  return m ? unescaped(m[1]) : undefined
}

const HF = `<style:header>${p('head')}</style:header><style:footer>${p('foot')}</style:footer>`
const inches = (cm: number) => +(cm / 2.54).toFixed(3)

describe('ods: the space of a header (#1304)', () => {
  for (const generator of [LIBRE, 'OpenOffice/4.1.15$Win32', 'Collabora_Office/24.04', undefined, 'MicrosoftOffice/16.0']) {
    const once = !!generator && !generator.startsWith('Microsoft')
    test(`${generator ?? 'no generator'}: counted ${once ? 'once' : 'beside the height'}`, async () => {
      const xml = await sheet(HF, { generator })
      const top = inches(once ? 2.75 : 3)
      expect(xml).toContain(`top="${top}" bottom="${top}" header="${inches(2)}" footer="${inches(2)}"`)
    })
  }

  test('a text document', async () => {
    const xml = await part(doc('text', HF, { generator: LIBRE }), 'word/document.xml')
    expect(xml).toContain(`w:top="${Math.round((2.75 / 2.54) * 1440)}"`)
  })
})

describe('ods: the first page and the looks (#1377)', () => {
  test('a header and footer of the first page', async () => {
    const xml = await sheet(`${HF}<style:header-first>${p('first head')}</style:header-first><style:footer-first>${p('first foot')}</style:footer-first>`)
    expect(xml).toContain('<headerFooter differentFirst="1">')
    expect(element(xml, 'firstHeader')).toBe('&Cfirst head')
    expect(element(xml, 'firstFooter')).toBe('&Cfirst foot')
    expect(element(xml, 'oddHeader')).toBe('&Chead')
  })

  test('only the first page has a header: the margin makes room, the others have none', async () => {
    const xml = await sheet(`<style:header/><style:header-first>${p('cover')}</style:header-first>`, { generator: LIBRE })
    expect(element(xml, 'firstHeader')).toBe('&Ccover')
    expect(element(xml, 'oddHeader')).toBeUndefined()
    expect(xml).toContain(`top="${inches(2.75)}"`)
  })

  test('not shown on its own: as the other pages', async () => {
    const xml = await sheet(`${HF}<style:header-first style:display="false">${p('x')}</style:header-first>`)
    expect(xml).not.toContain('differentFirst')
  })

  test('a header that is off has none on any page', async () => {
    const xml = await sheet(`<style:header style:display="false">${p('x')}</style:header><style:header-first>${p('y')}</style:header-first>`)
    expect(xml).not.toContain('headerFooter')
  })

  const auto =
    textStyle('B', 'fo:font-weight="bold"') +
    textStyle('I', 'fo:font-style="italic"') +
    textStyle('U', 'style:text-underline-style="solid"') +
    textStyle('S', 'style:text-line-through-style="solid"') +
    textStyle('F', 'fo:font-family="Courier New" fo:font-size="14pt" fo:color="#ff0000" fo:font-weight="bold"')

  test('the looks of the parts, as the view reads them back', async () => {
    const header = `<style:header>${region('left', span('B', 'bold') + ' plain ' + span('I', 'it'))}${region('center', span('U', 'under') + span('S', 'gone'))}${region('right', span('F', '2026 &amp; on') + ' end')}</style:header>`
    const code = element(await sheet(header, { auto }), 'oddHeader')!
    const parts = parseHeaderFooter(code)
    expect(parts.left.map((r) => [r.text, !!r.bold, !!r.italic])).toEqual([['bold', true, false], [' plain ', false, false], ['it', false, true]])
    expect(parts.center.map((r) => [r.text, !!r.underline, !!r.strike])).toEqual([['under', true, false], ['gone', false, true]])
    expect(parts.right.map((r) => [r.text, r.size, r.color ?? '#000000', !!r.bold])).toEqual([
      ['2026 & on', 14, '#ff0000', true],
      // (the default again)
      [' end', 10, '#000000', false],
    ])
    expect(parts.right[0].font).toBe('Courier New')
  })

  test('a number after a size or a page number is text', async () => {
    const header = `<style:header>${p(span('F', '1'))}</style:header><style:footer>${p('<text:page-number/>-1')}</style:footer>`
    const xml = await sheet(header, { auto })
    expect(parseHeaderFooter(element(xml, 'oddHeader')!).center).toMatchObject([{ text: '1', size: 14 }])
    expect(parseHeaderFooter(element(xml, 'oddFooter')!).center).toMatchObject([{ field: 'page' }, { text: '-1' }])
  })

  test('hostile: a long header is cut between codes, huge sizes are bounded', async () => {
    const many = (span('B', 'a') + span('F', '&amp;')).repeat(50_000)
    const started = performance.now()
    const xml = await sheet(`<style:header>${p(many)}</style:header><style:footer>${p(span('H', 'x'))}</style:footer>`, {
      auto: auto + textStyle('H', 'fo:font-size="1e308pt" fo:color="red" style:font-name="&quot;,&amp;"'),
    })
    expect(performance.now() - started).toBeLessThan(10_000)
    const code = element(xml, 'oddHeader')!
    expect(code.length).toBeLessThanOrEqual(255)
    expect(code).not.toMatch(/(^|[^&])(&&)*&(K[0-9A-F]{0,5})?$/)
    expect(element(xml, 'oddFooter')!.length).toBeLessThan(60)
  })
})

describe('ods: a digit after a size code', () => {
  test('is not read as part of the size', async () => {
    const master = `<style:header>${p(span('s12', '2024 report'))}</style:header>`
    const xml = await sheet(master, { auto: textStyle('s12', 'fo:font-size="12pt"') })
    expect(parseHeaderFooter(element(xml, 'oddHeader')!).center).toMatchObject([{ text: '2024 report', size: 12 }])
  })
})
