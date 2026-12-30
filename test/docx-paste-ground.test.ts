/**
 * What a pasted paragraph is, it says itself; what it does not say is of the paragraph it is pasted into: not of the one
 * pasted before it (#1257 #1315 #1321 #1322), nor of the paragraph mark (#1327), nor of the place it was copied from (#1319)
 */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Paragraph, StyleInfo } from '../src/core/docx/types'
import { htmlToParas } from '../src/core/html'
import { saveHtml } from '../src/core/htmlcheck'
import { saveMarkdown } from '../src/core/markdown/save'
import { docxBodyHtml } from '../src/react/file/text'
import { bareDocx, type DocxParts, item, listParts, para, table } from './docx-builder'
import { problems } from './docx-valid'
import { closeAll, type Doc, open, textOf, zipOf } from './odt-check'

afterEach(closeAll)

const W = (id: string, name: string, pPr = '', rPr = '', more = '') => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/>${more}<w:pPr>${pPr}</w:pPr><w:rPr>${rPr}</w:rPr></w:style>`
const HEADS = W('Heading1', 'heading 1', '<w:outlineLvl w:val="0"/>', '<w:b/><w:sz w:val="36"/>') + W('Heading2', 'heading 2', '<w:outlineLvl w:val="1"/>', '<w:b/><w:sz w:val="32"/>') + W('Heading3', 'heading 3', '<w:outlineLvl w:val="2"/>', '<w:b/><w:sz w:val="28"/>')
const TITLE = W('Title', 'Title', '<w:jc w:val="center"/>', '<w:b/><w:sz w:val="48"/>')
const ORDER = '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr>'
const DEEPER = '<w:numFmt w:val="lowerLetter"/><w:lvlText w:val="%2."/><w:pPr><w:ind w:left="1440" w:hanging="360"/></w:pPr>'
const named = (styles: string): StyleInfo[] =>
  Array.from(styles.matchAll(/w:styleId="([^"]*)"><w:name w:val="([^"]*)"\/>(?:<w:next w:val="([^"]*)")?/g), ([, id, name, next]) => ({ id, name, ...(next ? { next } : {}), ...(/^heading (\d)$/.test(name) ? { outline: Number(name.at(-1)) - 1 } : {}) })) as StyleInfo[]
const docx = async (body: string, { styles = HEADS, ...parts }: DocxParts = {}) => {
  const d = await open(await bareDocx(body, { styles, ...parts }), {}, 'x.docx')
  d.ed.styles = [{ id: 'Normal', name: 'Normal' } as StyleInfo, ...named(styles)]
  return d
}
const settled = async (d: Doc) => {
  await Bun.sleep(3)
  await d.settle()
}
const data = (html: string) => ({ files: [], getData: (t: string) => (t === 'text/html' ? html : '') }) as unknown as DataTransfer
const paste = async (d: Doc, html: string, pa = '0', o = 0) => {
  d.ed.pasteRich((d.ed.input.lastSel = { a: { pa, o }, f: { pa, o } }), data(html))
  await settled(d)
}
/** all of `from` copied, and pasted into `d` as the clipboard gives it to another document */
const carry = async (from: Doc, d: Doc, pa = '0', o = 0) => {
  const got = new Map<string, string>()
  const last = from.st.blocks.length - 1
  const len = (from.st.blocks[last] as Paragraph).runs.reduce((n, r) => n + (r.t === 'text' ? r.text.length : 1), 0)
  from.ed.copy({ a: { pa: '0', o: 0 }, f: { pa: String(last), o: len } }, { files: [], setData: (t: string, v: string) => got.set(t, v), getData: (t: string) => got.get(t) ?? '' } as unknown as DataTransfer, false)
  await paste(d, got.get('text/html')!, pa, o)
}
const kind = (p: Paragraph): string =>
  [
    p.marker ? `${p.marker.text}${p.ilvl ? `(${p.ilvl})` : ''}` : '',
    p.sid && p.sid !== 'Normal' ? `<${p.sid}>` : '',
    p.ps.align && p.ps.align !== 'left' ? `|${p.ps.align}|` : '',
    p.ps.indL ? `>${p.ps.indL}` : '',
    textOf(p),
  ].filter(Boolean).join(' ')
const shown = (bs: Block[]): string[] => bs.map((b) => (b.t === 'p' ? kind(b) : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => shown(c.blocks).join('/')).join('|')).join(';')}]` : b.t))
const looks = (bs: Block[]): string[] =>
  bs.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => looks(c.blocks))) : b.t === 'p' ? b.runs.flatMap((r) => (r.t === 'text' && r.text ? [[r.text.trim(), r.s.sz, r.s.b && 'b', r.s.i && 'i', r.s.color, r.s.vanish && 'hidden'].filter(Boolean).join(' ')] : [])) : []))
/** what is shown, which is what the saved file says when it is read again */
const both = async (d: Doc, of = shown) => {
  const blob = (await d.client.call('save')) as Blob
  expect(problems(await (await zipOf(blob)).text('word/document.xml'))).toEqual([])
  expect(of((await open(blob, {}, 'again.docx')).st.blocks)).toEqual(of(d.st.blocks))
  return of(d.st.blocks)
}
/** one Undo takes it all back, and Redo brings it again */
const oneStep = async (d: Doc, was: string[]) => {
  const now = shown(d.st.blocks)
  d.ed.undo()
  await d.settle()
  expect([shown(d.st.blocks), d.ed.canUndo]).toEqual([was, false])
  d.ed.redo()
  await d.settle()
  expect(shown(d.st.blocks)).toEqual(now)
}

const TABLE = '<table><tr><td>Desk</td><td>120</td></tr></table>'
const REST = '<p>May.</p><p>Ask.</p><p>Fridays.</p>'

describe('what stands before a table in a paste is not what stands after it', () => {
  for (const [name, html, want] of [
    ['a list', `<h2>Prices</h2><ul><li>Euro</li><li>Tax</li></ul>${TABLE}${REST}`, ['<Heading2> Prices', '• >36 Euro', '• >36 Tax', '[Desk|120]', 'May.', 'Ask.', 'Fridays.']],
    ['a list, and a heading after', `<ul><li>Euro</li></ul>${TABLE}<h2>More</h2><p>Ask.</p>`, ['• >36 Euro', '[Desk|120]', '<Heading2> More', 'Ask.']],
    ['a heading', `<h2>Prices</h2>${TABLE}${REST}`, ['<Heading2> Prices', '[Desk|120]', 'May.', 'Ask.', 'Fridays.']],
    ['a centered line', `<p style="text-align:center">Prices</p>${TABLE}${REST}`, ['|center| Prices', '[Desk|120]', 'May.', 'Ask.', 'Fridays.']],
    ['a list, and one line after', `<ul><li>Euro</li></ul>${TABLE}<p>May.</p>`, ['• >36 Euro', '[Desk|120]', 'May.']],
    ['a list, and nothing after', `<ul><li>Euro</li></ul>${TABLE}`, ['• >36 Euro', '[Desk|120]', '']],
    ['a heading, and another table', `<h2>Prices</h2>${TABLE}<h3>Old</h3>${TABLE}<p>May.</p>`, ['<Heading2> Prices', '[Desk|120]', '<Heading3> Old', '[Desk|120]', 'May.']],
  ] as const)
    test(name, async () => {
      const d = await docx(para('') + para('Below'))
      await paste(d, html)
      expect(await both(d)).toEqual([...want, 'Below'])
      await oneStep(d, ['', 'Below'])
    })
  test('in the middle of an item: the text after the caret stays an item', async () => {
    const d = await docx(item('onetwo') + para('Below'), listParts(ORDER))
    await paste(d, `<h2>Prices</h2>${TABLE}`, '0', 3)
    expect(await both(d)).toEqual(['1. >36 onePrices', '[Desk|120]', '2. >36 two', 'Below'])
  })
})

describe('copied to another document', () => {
  const body = (style: string) => para('Report', `<w:pStyle w:val="${style}"/>`) + para('One', '<w:pStyle w:val="BodyText"/>') + para('Two', '<w:pStyle w:val="BodyText"/>')
  const own = HEADS + TITLE + W('Quote', 'Quote', '<w:jc w:val="center"/>', '<w:i/>') + W('BodyText', 'Body Text')
  for (const style of ['Title', 'Quote', 'Heading1'])
    test(`below a ${style}, a style that is not there: as the paragraph pasted into`, async () => {
      const d = await docx(para(''), { styles: HEADS + TITLE + W('Quote', 'Quote', '<w:jc w:val="center"/>', '<w:i/>') })
      await carry(await docx(body(style), { styles: own }), d)
      expect(await both(d)).toEqual([`<${style}>${style === 'Heading1' ? '' : ' |center|'} Report`, 'One', 'Two'])
    })
  test('a style that says which one follows: that one', async () => {
    const next = W('Title', 'Title', '<w:jc w:val="center"/>', '<w:b/>', '<w:next w:val="Lead"/>') + W('Lead', 'Lead')
    const d = await docx(para(''), { styles: HEADS + next })
    await carry(await docx(body('Title'), { styles: own }), d)
    expect((await both(d)).slice(0, 2)).toEqual(['<Title> |center| Report', '<Lead> One'])
  })
  test('a title keeps its size where the document has no such style', async () => {
    const d = await docx(para(''))
    await carry(await docx(para('Plan', '<w:pStyle w:val="Title"/>') + para('All'), { styles: own }), d)
    expect(await both(d, looks)).toEqual(['Plan 24 b', 'All 11'])
  })
  test('a list below an indented paragraph has the indents of its levels', async () => {
    const from = await docx(para('Far', '<w:ind w:left="720"/>') + para('Plain') + item('a') + item('b', 1) + item('c') + para('End'), listParts(ORDER, DEEPER))
    const d = await docx(para(''))
    await carry(from, d)
    expect(await both(d)).toEqual(['>36 Far', 'Plain', '1. >36 a', 'a.(1) >72 b', '2. >36 c', 'End'])
  })
  test('one right below an indented paragraph, and a plain one after it', async () => {
    const from = await docx(para('Far', '<w:ind w:left="432"/>') + item('a') + para('End') + para('Last'), listParts(ORDER))
    const d = await docx(para(''))
    await carry(from, d)
    expect(await both(d)).toEqual(['>21.6 Far', '1. >36 a', 'End', 'Last'])
  })
})

describe('a heading that its style numbers', () => {
  const NUMBERED = W('Heading1', 'heading 1', '<w:numPr><w:numId w:val="1"/></w:numPr><w:outlineLvl w:val="0"/>', '<w:b/>')
  test('keeps its number after a list', async () => {
    const d = await docx(para(''), { styles: NUMBERED, ...listParts(`<w:pStyle w:val="Heading1"/>${ORDER}`) })
    await paste(d, '<h1>Hours</h1><ul><li>Monday</li><li>Nine</li></ul><h1>Holidays</h1><ul><li>Twelve</li></ul><h1>Contact</h1><p>Ask.</p>')
    expect(await both(d)).toEqual(['1. <Heading1> >36 Hours', '• >36 Monday', '• >36 Nine', '2. <Heading1> >36 Holidays', '• >36 Twelve', '3. <Heading1> >36 Contact', 'Ask.'])
  })
})

describe('text that says nothing of its look', () => {
  const MARK = '<w:rPr><w:b/><w:color w:val="FF0000"/><w:sz w:val="44"/></w:rPr>'
  for (const o of [0, 4, 11])
    test(`is as the text beside it, not as the mark (at ${o})`, async () => {
      const d = await docx(para('The budget.', MARK))
      await paste(d, '<p>New</p>', '0', o)
      expect([...new Set((await both(d, looks)).map((x) => x.replace(/^.*?(?= 11)/, '')))]).toEqual([' 11'])
    })
  test('several paragraphs and a table too', async () => {
    const d = await docx(para('The budget.', MARK))
    await paste(d, `<p>One</p><p>Two</p>${TABLE}<p>Three</p>`, '0', 11)
    expect((await both(d, looks)).every((x) => x.endsWith(' 11'))).toBe(true)
  })
  test('is never hidden as the mark is', async () => {
    for (const html of ['<p>Room</p>', `<p>Room</p><p>Hall</p>${TABLE}<p>End</p>`]) {
      const d = await docx(para('Next.', '<w:rPr><w:vanish/></w:rPr>') + para('', '<w:rPr><w:vanish/></w:rPr>') + para('Below'))
      await paste(d, html, '0', 5)
      await paste(d, html, String(d.st.blocks.length - 2))
      const seen = (await both(d, looks)).join('|')
      for (const text of html.match(/[A-Z][a-z]+/g)!) expect([html, text, seen.split(text).length - 1]).toEqual([html, text, 2])
    }
  })
  test('beside bold text it is bold, and what it says itself holds', async () => {
    const d = await docx('<w:p><w:r><w:rPr><w:b/><w:sz w:val="30"/></w:rPr><w:t>Loud</w:t></w:r></w:p>')
    await paste(d, '<p>er <i>yes</i> <span style="font-weight:400">no</span></p>', '0', 4)
    expect(await both(d, looks)).toEqual(['Louder 15 b', 'yes 15 b i', '15 b', 'no 15'])
  })
  test('a pasted heading has the look of its style', async () => {
    const d = await docx(para('The budget.', MARK))
    await paste(d, '<p>One</p><h2>Head</h2><p>Two</p>', '0', 11)
    expect(await both(d, looks)).toEqual(['The budget.One 11', 'Head 16 b', 'Two 11'])
  })
})

describe('lines copied into a cell', () => {
  const GRID = '<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:tblStylePr w:type="firstRow"><w:rPr><w:b/><w:color w:val="FFFFFF"/></w:rPr></w:tblStylePr></w:style>'
  const styled = (rows: string[][]) => table(rows).replace('<w:tblPr>', '<w:tblPr><w:tblStyle w:val="Grid"/>').replace('</w:tblPr>', '<w:tblLook w:val="0020" w:firstRow="1"/></w:tblPr>')
  const full = (bs: Block[]): string[] => bs.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => full(c.blocks))) : b.t === 'p' ? [`${looks([b]).join(' + ')} after ${b.ps.after ?? 0} line ${b.ps.line ?? 1}`] : []))
  for (const [name, a, b, into] of [
    ['into a cell of the first row', '0', '1', '3.0.1.0'],
    ['into one of the last row', '0', '1', '3.1.1.0'],
    ['three lines', '0', '2', '3.0.1.0'],
    ['beside text', '0', '1', '3.0.0.0'],
  ] as const)
    test(`${name}: they follow the table style at once`, async () => {
      const d = await docx(para('First') + para('January') + para('Third') + styled([['Head', ''], ['x', '']]) + para('End'), { styles: GRID, pPrDefault: '<w:spacing w:after="160" w:line="259" w:lineRule="auto"/>' })
      const got = new Map<string, string>()
      const dt = { files: [], setData: (t: string, v: string) => got.set(t, v), getData: (t: string) => got.get(t) ?? '' } as unknown as DataTransfer
      d.ed.copy({ a: { pa: a, o: 0 }, f: { pa: b, o: 5 } }, dt, false)
      const at = { pa: into, o: 0 }
      d.ed.pasteRich((d.ed.input.lastSel = { a: at, f: at }), dt)
      await settled(d)
      await both(d, full)
      // (and out of the cell again)
      d.ed.copy({ a: { pa: into, o: 0 }, f: { pa: into.replace(/\d$/, '1'), o: 3 } }, dt, false)
      const end = { pa: '4', o: 0 }
      d.ed.pasteRich((d.ed.input.lastSel = { a: end, f: end }), dt)
      await settled(d)
      await both(d, full)
    })
})

describe('pasted from a web page', () => {
  const box = 'font-size: 14px; font-weight: 400; color: rgb(0, 0, 0);'
  test('headings and header cells in a block with a size and a weight', async () => {
    const d = await docx(para('') + para('Below'))
    await paste(d, `<section style="${box}"><h2>Hours</h2><p>Nine.</p></section><section style="${box}"><h2>Prices</h2><table><tr><th>Item</th><td>x</td></tr></table></section>`)
    expect(await both(d, looks)).toEqual(['Hours 16 b #000000', 'Nine. 10.5 #000000', 'Prices 16 b #000000', 'Item 10.5 b #000000', 'x 10.5 #000000', 'Below 11'])
  })
  test('what they say of themselves holds', async () => {
    const d = await docx(para(''))
    await paste(d, `<div style="${box}"><h2 style="font-weight: 400; font-size: 40px">Big</h2><table><tr><th style="font-weight: 400">Item</th></tr></table></div>`)
    expect(await both(d, looks)).toEqual(['Big 30 #000000', 'Item 10.5 #000000'])
  })
  test('a list whose items begin with a heading', async () => {
    const d = await docx(para(''))
    await paste(d, '<ol><li><h3>Install</h3><p>Run.</p></li><li><h3>Start</h3><p>Open.</p></li><li><pre>code</pre></li></ol>')
    expect(await both(d)).toEqual(['1. <Heading3> >36 Install', '>36 Run.', '2. <Heading3> >36 Start', '>36 Open.', '3. >36 code'])
  })
  // (a heading in an item has no place in these files: the save would say that it is lost)
  for (const [name, source] of [['x.md', 'one\n\ntwo\n'], ['x.html', '<p>one</p>\n<p>two</p>\n']])
    test(`such a list in ${name}: the items are in bold`, async () => {
      const d = await open(new Blob([source]), {}, name)
      await paste(d, '<p>.</p><ul><li><h3>Install</h3><p>Run it</p></li><li><h3>Go</h3></li></ul>', '0', 3)
      expect(d.st.blocks.map((b) => [(b as Paragraph).marker?.text, looks([b]).join()])).toEqual([[undefined, 'one. 11'], ['•', 'Install 11 b'], [undefined, 'Run it 11'], ['•', 'Go 11 b'], [undefined, 'two 11']])
      const saved = name === 'x.md' ? saveMarkdown(source, d.st.blocks, new Map()) : await saveHtml((await d.client.call('plain.source')) as string, d.st.blocks, (t) => docxBodyHtml([t], new Map(), 'file'), new Map(), (t) => d.client.call('text.reread', t, name) as never)
      expect(saved.lost).toEqual([])
      expect(saved.text).toContain(name === 'x.md' ? '- **Install**\n\n  Run it\n\n- **Go**' : '<li><strong>Install</strong></li>')
    })
  test('hidden rows, cells and text are left out', async () => {
    const d = await docx(para(''))
    await paste(
      d,
      `<p>Seen<span style='display:none;mso-hide:all'> not</span></p><table><tr><td>Item</td><td style="display:none">Cost</td><td>Price</td></tr><tr style='display:none'><td>Buying</td><td>1</td><td>45</td></tr><tr><td>Chair</td><td style="display:none">2</td><td>60</td></tr></table>`,
    )
    expect((await both(d)).slice(0, 2)).toEqual(['Seen', '[Item|Price;Chair|60]'])
  })
})

describe('rows and columns a page hides', () => {
  const NONE = ' style="display:none"'
  const read = (rows: string, part = '') => htmlToParas(`<table>${part}${rows}</table>`, true, { tables: true, paste: true, cells: true }).find((p) => p.table)!
  const cells = (rows: string, part?: string) =>
    read(rows, part).table!.map((r) => r.map((c) => [c.paras.map((p) => p.runs.map((x) => (x as { text?: string }).text).join('')).join('/'), c.colSpan > 1 && `${c.colSpan} columns`, c.rowSpan > 1 && `${c.rowSpan} rows`].filter(Boolean).join(', ')).join(' | '))
  test('a row over all columns, the first part of a table, a row that is hidden by an attribute', async () => {
    const rest = '<tr><td>c</td><td>d</td></tr>'
    expect(cells(`<tr><td>a</td><td>b</td></tr><tr${NONE}><td colspan="2">detail</td></tr>${rest}`)).toEqual(['a | b', 'c | d'])
    expect(cells(rest, `<thead${NONE}><tr><th colspan="2">all</th></tr></thead>`)).toEqual(['c | d'])
    expect(cells(`<tr hidden><td>all</td></tr>${rest}`)).toEqual(['c | d'])
    const d = await docx(para('Text') + para('Below'))
    await paste(d, `<p>One</p><table><tr${NONE}><td>all</td></tr>${rest}</table>`, '0', 4)
    expect(await both(d)).toEqual(['TextOne', '[c|d]', '', 'Below'])
  })
  test('a merge that counts the hidden rows', () => {
    const at = (first: string, second: string) => cells(`<tr${first}><td rowspan="3">Europe</td><td>Paris</td></tr><tr${second}><td>Rome</td></tr><tr><td>Oslo</td></tr><tr><td>Asia</td><td>Tokyo</td></tr>`)
    expect(at('', NONE)).toEqual(['Europe, 2 rows | Paris', 'Oslo', 'Asia | Tokyo'])
    expect(at(NONE, '')).toEqual(['Europe, 2 rows | Rome', 'Oslo', 'Asia | Tokyo'])
    expect(at(NONE, NONE)).toEqual(['Europe | Oslo', 'Asia | Tokyo'])
  })
  test('and one that counts what is shown, as a browser does', () => {
    expect(cells(`<tr><td rowspan="2">Europe</td><td>Paris</td></tr><tr${NONE}><td>Rome</td></tr><tr><td>Oslo</td></tr><tr><td>Asia</td><td>Tokyo</td></tr>`)).toEqual(['Europe, 2 rows | Paris', 'Oslo', 'Asia | Tokyo'])
    expect(cells(`<tr><td colspan="2">Sales</td><td>Note</td></tr><tr><td>Q1</td><td${NONE}>Q2</td><td>Q3</td><td>n</td></tr>`)).toEqual(['Sales, 2 columns | Note', 'Q1 | Q3 | n'])
  })
  test('a merge over a hidden column', () => {
    expect(cells(`<tr><td colspan="3">Sales</td><td>Note</td></tr><tr><td>Q1</td><td${NONE}>Q2</td><td>Q3</td><td>n</td></tr>`)).toEqual(['Sales, 2 columns | Note', 'Q1 | Q3 | n'])
    expect(cells(`<tr><td>Year</td><td colspan="2"${NONE}>Sales</td><td>Note</td></tr><tr><td>1</td><td${NONE}>Q1</td><td${NONE}>Q2</td><td>n</td></tr><tr><td colspan="3">All</td><td>m</td></tr>`)).toEqual(['Year | Note', '1 | n', 'All | m'])
  })
  test('a hidden column beside a cell merged down', () => {
    expect(cells(`<tr><td${NONE}>A</td><td>Q1</td><td rowspan="2">Total</td></tr><tr><td colspan="2">Notes</td></tr>`)).toEqual(['Q1 | Total, 2 rows', 'Notes'])
  })
  test('a cell that is only not visible keeps its place, as in a browser', () => {
    const at = (cell: string) => cells(`<tr><td>a</td>${cell}<td>c</td></tr><tr><td>1</td><td>2</td><td>3</td></tr>`)
    expect(at('<td style="visibility:hidden">x</td>')).toEqual(['a |  | c', '1 | 2 | 3'])
    expect(at('<td style="visibility:hidden">x <b style="visibility:visible">y</b></td>')).toEqual(['a | x y | c', '1 | 2 | 3'])
    expect(cells('<tr style="visibility:hidden"><td>a</td></tr><tr><td>b</td></tr>')).toEqual(['b'])
  })
  test('the widths are those of the cells that are shown', () => {
    expect(read(`<tr><td${NONE} width="50">x</td><td width="300">a</td><td width="100">b</td></tr>`).cols).toEqual([{ pt: 225 }, { pt: 75 }])
    expect(read(`<tr${NONE}><td width="50">x</td></tr><tr><td width="300">a</td><td width="100">b</td></tr>`).cols).toEqual([{ pt: 225 }, { pt: 75 }])
  })
})

describe('the look of the place', () => {
  const run = (rPr: string, text: string) => `<w:r><w:rPr>${rPr}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`
  const LOUD = `<w:p>${run('<w:i/><w:sz w:val="40"/>', 'Loud line')}</w:p>`
  test('text pasted into a link is none, and does not look like one', async () => {
    const link = `<w:p>${run('', 'See ')}<w:hyperlink w:anchor="x">${run('<w:rStyle w:val="Hyperlink"/>', 'linktext')}</w:hyperlink></w:p>`
    for (const html of ['<p>NEW</p>', '<p>NEW</p><p>MORE</p>']) {
      const d = await docx(link, { styles: '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>' })
      await paste(d, html, '0', 8)
      const got = await both(d, (bs) => bs.flatMap((b) => (b as Paragraph).runs.flatMap((r) => (r.t === 'text' ? [[r.text, r.lk ?? r.href ? 'link' : '', r.s.color ?? '', r.s.u ?? ''].join(' ').trim()] : []))))
      expect(got).toEqual(['See', 'link link #0563c1 single', ...html.match(/[A-Z]+/g)!, 'text link #0563c1 single'])
    }
  })
  test('lines and cells of another document of ours are plain where they are plain there', async () => {
    const from = para('first') + para('fancy', '<w:pStyle w:val="Fancy"/>') + para('') + table([['c1', 'c2']]) + para('last')
    const styles = HEADS + W('Fancy', 'Fancy', '', '<w:color w:val="FF0000"/>')
    const d = await docx(LOUD)
    await carry(await docx(from, { styles }), d, '0', 5)
    expect(await both(d, looks)).toEqual(['Loud 20 i', 'first 11', 'fancy 11 #ff0000', 'c1 11', 'c2 11', 'last 11', 'line 20 i'])
  })
  test('a word of one is as the text it is put in', async () => {
    const from = await docx(para('a word'))
    const d = await docx(LOUD)
    const got = new Map<string, string>()
    from.ed.copy({ a: { pa: '0', o: 2 }, f: { pa: '0', o: 6 } }, { files: [], setData: (t: string, v: string) => got.set(t, v), getData: (t: string) => got.get(t) ?? '' } as unknown as DataTransfer, false)
    await paste(d, got.get('text/html')!, '0', 5)
    expect((await both(d, looks)).map((x) => x.replace(/^.*?(?= 20)/, ''))).toEqual([' 20 i'])
    expect(textOf(d.st.blocks[0] as Paragraph)).toBe('Loud wordline')
    // (and the paragraph is still of its style)
    const quote = await docx(para('One two', '<w:pStyle w:val="Quote"/>'), { styles: HEADS + W('Quote', 'Quote', '<w:jc w:val="center"/>', '<w:i/>') })
    await paste(quote, got.get('text/html')!, '0', 4)
    expect(await both(quote)).toEqual(['<Quote> |center| One wordtwo'])
  })
  test('one paragraph or heading, in a line that has text, is as that text and not as the mark', async () => {
    const mark = '<w:rPr><w:b/><w:color w:val="FF0000"/><w:sz w:val="44"/></w:rPr>'
    for (const o of [0, 4, 11]) {
      const own = await docx(para('The budget.', mark))
      await carry(await docx(para('whole')), own, '0', o)
      const head = await docx(para('The budget.', mark))
      await paste(head, '<h2>Head</h2>', '0', o)
      for (const d of [own, head]) expect((await both(d, looks)).every((x) => x.endsWith(' 11'))).toBe(true)
    }
  })
  test('an empty line of another document is none of the heading it is pasted into', async () => {
    const d = await docx(para('Head one', '<w:pStyle w:val="Heading1"/>'))
    await carry(await docx(para('x') + para('') + para('y')), d, '0', 8)
    expect((await both(d)).slice(1)).toEqual(['', 'y'])
  })
  test('text with a size of its own takes nothing else from its neighbour', async () => {
    const d = await docx(LOUD)
    await paste(d, '<p>a <span style="font-size:14pt">b</span> <b style="font-family:Arial">c</b></p>', '0', 9)
    expect(await both(d, looks)).toEqual(['Loud linea 20 i', 'b 14', '20 i', 'c 11 b'])
  })
  for (const [name, html, o] of [['a list', '<ul><li>One</li><li>Two</li></ul>', 4], ['a list at its end', '<ul><li>One</li><li>Two</li></ul>', 11], ['a list at its start', '<ul><li>One</li><li>Two</li></ul>', 0], ['a heading last', '<p>One</p><h2>Two</h2>', 0], ['a heading first', '<h2>One</h2><p>Two</p>', 4]] as const)
    test(`suggested: with ${name} rejected, the paragraph's mark is as it was`, async () => {
      const mark = '<w:rPr><w:b/><w:color w:val="FF0000"/></w:rPr>'
      const d = await docx(para('The budget.', mark) + para('Below'))
      d.ed.tracking = true
      await paste(d, html, '0', o)
      d.ed.review(false, true)
      await settled(d)
      const xml = await (await zipOf((await d.client.call('save')) as Blob)).text('word/document.xml')
      expect(d.st.blocks.map((b) => textOf(b as Paragraph))).toEqual(['The budget.', 'Below'])
      expect(xml).toContain(mark)
    })
  test('suggested in a paragraph that a paste gave its mark, and rejected: it keeps that one', async () => {
    const d = await docx(`<w:p>${run('<w:b/><w:color w:val="0000FF"/>', 'The budget.')}</w:p>` + para('Below'))
    const marks = async () => {
      const xml = await (await zipOf((await d.client.call('save')) as Blob)).text('word/document.xml')
      return (xml.match(/<w:p[ >].*?<\/w:p>/g) ?? []).map((p) => /<w:pPr>.*?(<w:rPr>.*?<\/w:rPr>).*?<\/w:pPr>/.exec(p)?.[1] ?? '')
    }
    await paste(d, '<ul><li>Aaaa</li><li>Bbbb</li></ul><p>Cccc</p>', '0', 11)
    const was = await marks()
    expect(was[0]).toContain('0000FF')
    d.ed.tracking = true
    await paste(d, '<ul><li>One</li><li>Two</li></ul>', '0', 2)
    d.ed.review(false, true)
    await settled(d)
    expect(await marks()).toEqual(was)
  })
})
