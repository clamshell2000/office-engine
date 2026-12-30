/** What a file is is told by its bytes in one place; its name decides only what they leave open. */
import { describe, expect, test } from 'bun:test'
import { notOffice, textKind } from '../src/core/filetype'
import { mailTextFormat } from '../src/core/mail'
import { plainFormat } from '../src/core/plain'
import { mhtmlToHtml } from '../src/core/mhtml'
import { bytesOf } from '../src/core/mail/mime'

const MSO = '<!--[if gte mso 9]><xml><w:WordDocument><w:View>Print</w:View></w:WordDocument></xml><![endif]-->'
const mhtml = (from: string) =>
  `${from}MIME-Version: 1.0\r\nContent-Type: multipart/related; type="text/html"; boundary="b1"\r\n\r\n--b1\r\nContent-Type: text/html; charset="utf-8"\r\nContent-Location: file:///C:/a.htm\r\n\r\n<html><head>${MSO}</head><body><p>Total</p></body></html>\r\n--b1--\r\n`

const BYTES = {
  page: '<html xmlns:w="urn:schemas-microsoft-com:office:word"><body><p>Total</p></body></html>',
  msoPage: `\ufeff<!DOCTYPE html><html xmlns:w="urn:schemas-microsoft-com:office:word"><head>${MSO}</head><body><p>Total</p></body></html>`,
  ie8: mhtml('From: "Saved by Windows Internet Explorer 8"\r\nSubject: a page\r\nDate: Wed, 30 Dec 2026 10:00:00 -0000\r\n'),
  chrome: mhtml('From: <Saved by Blink>\r\nSnapshot-Content-Location: https://example.invalid/a\r\nSubject: a page\r\nDate: Wed, 30 Dec 2026 10:00:00 -0000\r\n'),
  word: mhtml(''),
  wordXml: '<?xml version="1.0"?>\r\n<?mso-application progid="Word.Document"?>\r\n<w:wordDocument xmlns:w="http://schemas.microsoft.com/office/word/2003/wordml"><w:body/></w:wordDocument>',
  excelXml: '<?xml version="1.0"?>\r\n<?mso-application progid="Excel.Sheet"?>\r\n<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet"></Workbook>',
  talks: 'MIME-Version: the header of a message.\r\nWhat it names is below.\r\n\r\nContent-Type: multipart/related is one of them.\r\n',
  mail: 'From: a@example.invalid\r\nTo: b@example.invalid\r\nSubject: hello\r\nMIME-Version: 1.0\r\nContent-Type: text/html\r\n\r\n<p>Hi</p>\r\n',
}
type Kind = keyof typeof BYTES

/** what a file opens as, the way the engine asks: a mail first, then a plain format (or the reader of the packages) */
function opens(name: string | undefined, kind: Kind, type?: string): string {
  const head = new TextEncoder().encode(BYTES[kind])
  try {
    if (mailTextFormat(name, type, head)) return 'mail'
    return plainFormat(name, type, head, true) ?? 'package'
  } catch (e) {
    const m = (e as Error).message
    return /Word 2003/.test(m) ? 'refused: Word XML' : /Excel 2003/.test(m) ? 'refused: Excel XML' : `refused: ${m}`
  }
}

/** by the name: what each of the bytes above opens as */
const SNIFFED = ['html', 'html', 'html', 'html', 'html', 'refused: Word XML', 'refused: Excel XML', 'text', 'html']
const TABLE: Record<string, string[]> = {
  'a.doc': SNIFFED,
  'a.xls': SNIFFED,
  // (not read as text whatever is in it: the reader of the packages says what it is)
  'a.ppt': Array(9).fill('package'),
  'a.html': Array(9).fill('html'),
  'a.mhtml': ['html', 'html', 'html', 'html', 'html', 'text', 'text', 'text', 'html'],
  'a.mht': ['html', 'html', 'html', 'html', 'html', 'text', 'text', 'text', 'html'],
  // (source code, shown as code)
  'a.xml': Array(9).fill('code'),
  'a.txt': Array(9).fill('text'),
  'a.eml': Array(9).fill('mail'),
  // a mail with no name is told by its headers
  '': ['html', 'html', 'html', 'html', 'html', 'text', 'text', 'text', 'mail'],
  'a.zzz': Array(9).fill('code'),
}

describe('a name and the bytes under it', () => {
  for (const [name, expected] of Object.entries(TABLE)) {
    test(name || '(no name)', () => {
      expect((Object.keys(BYTES) as Kind[]).map((k) => opens(name || undefined, k))).toEqual(expected)
    })
  }

  test('a web server’s type for a page saved as one file does not make a mail of it', () => {
    expect(opens('a.mht', 'chrome', 'message/rfc822')).toBe('html')
    expect(opens('a.mhtml', 'word', 'multipart/related')).toBe('html')
    expect(opens('a.mhtml', 'word', 'text/plain')).toBe('html')
    expect(opens(undefined, 'mail', 'message/rfc822')).toBe('mail')
    expect(opens('a.eml', 'chrome', 'message/rfc822')).toBe('mail')
  })

  test('a mail named .mht and served as a message is shown as a mail', () => {
    expect(opens('a.mht', 'mail', 'message/rfc822')).toBe('mail')
  })

  test.each([
    'From: the team\nContent-Type: text/html\n\n- a',
    'From: x,To: y\nContent-Type: text/html,2\n',
    'MIME-Version: 1.0\nis how such a file begins.\nContent-Type: text/html is one of its headers.\n',
    'MIME-Version: 1.0\n\nContent-Type: text/html is one of the headers.\n',
  ])('what only looks like headers is no page: %j', (text) => {
    expect(textKind(text)).toBeNull()
  })

  test('a page with a block of Word’s settings is no Word 2003 XML, under any name', () => {
    expect(textKind(BYTES.msoPage)).toBe('page')
    // (also of a name that is read as a package)
    expect(notOffice(new TextEncoder().encode(BYTES.msoPage), BYTES.msoPage.length)).toContain('web page')
    // (a fragment without <html> is told apart by the case of the root's name)
    expect(textKind(`<div>${MSO}</div>`)).toBeNull()
  })

  test('a flat OPC file says so, though it names Word as its program', () => {
    expect(textKind('<?xml version="1.0"?><?mso-application progid="Word.Document"?><pkg:package xmlns:pkg="x"/>')).toBe('flat-opc')
  })

  test('a long address of a saved page does not hide its headers', () => {
    const long = mhtml(`From: <Saved by Blink>\r\nSnapshot-Content-Location: https://example.invalid/${'a'.repeat(3000)}\r\n`)
    expect(textKind(long)).toBe('mhtml')
  })
})

describe('the style sheets of a page saved as one file', () => {
  const part = (type: string, at: string, body: string) => `--b1\r\nContent-Type: ${type}\r\nContent-Location: ${at}\r\n\r\n${body}\r\n`
  const file = (links: string, ...parts: string[]) =>
    `MIME-Version: 1.0\r\nContent-Type: multipart/related; boundary="b1"\r\n\r\n${part('text/html; charset="utf-8"', 'https://example.invalid/a.htm', `<html><head>${links}</head><body><p class="no">gone</p></body></html>`)}${parts.join('')}--b1--\r\n`
  const read = (f: string) => mhtmlToHtml(bytesOf(f))

  test('stand in the page where their links did, by address and by cid:', () => {
    const out = read(file('<link rel="stylesheet" href="s.css"><link rel="stylesheet" href="cid:two@x" media="print">', part('text/css', 'https://example.invalid/s.css', '.no { display: none }'), part('text/css', 'cid:two@x', 'p { color: red } </style><script>x()</script>')))
    expect(out).toContain('<style>.no { display: none }</style>')
    expect(out).toContain('<style>@media print{p { color: red } <\\/style><script>x()</script>}</style>')
    expect(out).not.toContain('<link')
  })

  test('one that is not in the file keeps its link, and nothing is fetched', () => {
    const out = read(file('<link rel="stylesheet" href="https://elsewhere.invalid/t.css">', part('text/css', 'https://example.invalid/s.css', 'p {}')))
    expect(out).toContain('<link rel="stylesheet" href="https://elsewhere.invalid/t.css">')
  })

  test('a message with thousands of links and sheets is read in no time', () => {
    const n = 4000
    const f = file(Array.from({ length: n }, (_, i) => `<link rel="stylesheet" href="s${i}.css">`).join(''), ...Array.from({ length: n }, (_, i) => part('text/css', `https://example.invalid/s${i}.css`, 'p {}')))
    const t = performance.now()
    expect(read(f).match(/<style>/g)).toHaveLength(n)
    expect(performance.now() - t).toBeLessThan(10_000)
  })
})
