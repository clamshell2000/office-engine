/**
 * Which paragraph's look (style, list, alignment, page break before) is left when two become one, as in Word: a
 * selection from the start of one into another leaves that of the other (#1593), and the page shows what the file has, after a
 * paste with a table too (#1594).
 */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, Inline, Paragraph } from '../src/core/docx/types'
import { saveMarkdown } from '../src/core/markdown/save'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, listParts, type DocxParts } from './docx-builder'
import { docxRoom } from './docx-room'
import { load } from './docx-table-harness'

type Doc = Awaited<ReturnType<typeof load>>
const open: Doc[] = []
afterEach(() => open.splice(0).forEach((d) => d.close()))

const HEAD = '<w:pStyle w:val="H1"/>'
const QUOTE = '<w:pStyle w:val="Q"/>'
const ITEM = '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>'
const MID = '<w:jc w:val="center"/>'
const PAGE = '<w:pageBreakBefore/>'
const SECT = '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>'
const r = (text: string, rPr = '') => `<w:r>${rPr && `<w:rPr>${rPr}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (text: string, pPr = '') => `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}${text.startsWith('<') || !text ? text : r(text)}</w:p>`
const cell = (inner: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${inner}</w:tc></w:tr></w:tbl>`

const PARTS: DocxParts = {
  ...listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>'),
  styles:
    '<w:style w:type="paragraph" w:default="1" w:styleId="N"><w:name w:val="Normal"/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/><w:next w:val="N"/><w:pPr><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Q"><w:name w:val="Quote"/><w:rPr><w:i/></w:rPr></w:style>',
}

/** a paragraph: H a heading, Q a quote, * an item, ~ centered, ^ a page starts there; then its text. A table in brackets */
const look = (b: Block): string => {
  if (b.t === 'tbl') return `[${b.rows.map((x) => x.cells.map((c) => c.blocks.map(look).join('/')).join(',')).join(';')}]`
  if (b.t !== 'p') return `<${b.t}>`
  return `${b.sid === 'H1' ? 'H' : b.sid === 'Q' ? 'Q' : ''}${b.marker ? '*' : ''}${b.ps.align === 'center' ? '~' : ''}${b.pb ? '^' : ''} ${b.runs.map((x) => (x.t === 'text' ? x.text : '?')).join('')}`
}
const looks = (d: { blocks: Block[] }) => d.blocks.map(look)
/** all that the page draws of the paragraphs: the look above, and how each piece of text is written */
const drawn = (d: { blocks: Block[] }): string[] => {
  const runs = (list: Inline[]) => {
    const out: [string, string][] = []
    for (const x of list) {
      if (x.t !== 'text' || !x.text) continue
      const s = `${x.s.b ? 'b' : ''}${x.s.i ? 'i' : ''}${x.s.sz ?? ''}${x.s.color ?? ''}${x.tc ? x.tc.k : ''}`
      if (out.at(-1)?.[1] === s) out.at(-1)![0] += x.text
      else out.push([x.text, s])
    }
    return out.map((x) => x.join(':')).join('+')
  }
  const paras = (b: Block): Paragraph[] => (b.t === 'p' ? [b] : b.t === 'tbl' ? b.rows.flatMap((x) => x.cells.flatMap((c) => c.blocks.flatMap(paras))) : [])
  return d.blocks.map((b) => `${look(b)} {${paras(b).map((x) => runs(x.runs)).join('|')}}`)
}

async function file(body: string, more: DocxParts = {}): Promise<Doc> {
  const d = await load(await bareDocx(body, { ...PARTS, ...more }))
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  open.push(d)
  return d
}
const sel = (pa: string, a: number, end = pa, b = a): Sel => ({ a: { pa, o: a }, f: { pa: end, o: b } })
type Act = (d: Doc) => void
const at = (d: Doc, s: Sel) => (d.ed.input.lastSel = s)
const cut = (...s: [string, number, string, number]): Act => (d) => opDelete(d.ed, at(d, sel(...s)))
const typed = (text: string, ...s: [string, number, string, number]): Act => (d) => opInsert(d.ed, at(d, sel(...s)), text)
const enter = (...s: [string, number, string, number]): Act => (d) => opEnter(d.ed, at(d, sel(...s)))
const back = (pa: string): Act => (d) => opBackspace(d.ed, at(d, sel(pa, 0)))
const del = (pa: string, o: number): Act => (d) => opDeleteForward(d.ed, at(d, sel(pa, o)))
/** what `from` copies of `s`, pasted at `to` */
const copied = (from: Doc, s: Sel) => {
  const data = new Map<string, string>()
  const dt = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
  from.ed.copy(s, dt, false)
  return dt
}

/** `act` done: what is shown is what the file has; undone, all is as it was; done again, as it became */
async function does(d: Doc, act: Act, want?: string[]) {
  const was = drawn(d)
  act(d)
  await d.settle()
  const now = drawn(d)
  if (want) expect(looks(d)).toEqual(want)
  const same = async (what: string[]) => {
    await d.settle()
    expect(drawn(d)).toEqual(what)
    const again = await d.reopen()
    expect(drawn(again)).toEqual(what)
    again.close()
  }
  await same(now)
  while (d.ed.canUndo) d.ed.undo()
  await same(was)
  while (d.ed.canRedo) d.ed.redo()
  await same(now)
}

describe('a selection from the start of a paragraph into another: what is left is the other one (#1593)', () => {
  const two = p('Term', HEAD) + p('All work is done.') + p('End')
  test.each<[string, string, Act, string[]]>([
    ['Delete', two, cut('0', 0, '1', 3), ['  work is done.', ' End']],
    ['typed over', two, typed('X', '0', 0, '1', 3), [' X work is done.', ' End']],
    ['Enter', two, enter('0', 0, '1', 3), [' ', '  work is done.', ' End']],
    ['to the end of it', two, cut('0', 0, '1', 17), [' ', ' End']],
    ['several paragraphs', p('a', HEAD) + p('b', ITEM) + p('c', QUOTE) + p('last', MID), cut('0', 0, '3', 2), ['~ st']],
    ['into a heading', p('plain') + p('Heading', HEAD), cut('0', 0, '1', 3), ['H ding']],
    ['into an item', p('plain') + p('item', ITEM) + p('z', ITEM), cut('0', 0, '1', 2), ['* em', '* z']],
    ['from an item', p('item', ITEM) + p('plain'), cut('0', 0, '1', 2), [' ain']],
    ['into one that starts a page', p('one') + p('two', HEAD) + p('three', PAGE), cut('1', 0, '2', 2), [' one', '^ ree']],
    ['from one that starts a page', p('one') + p('two', HEAD + PAGE) + p('three'), cut('1', 0, '2', 2), [' one', ' ree']],
    ['from an empty one', p('', HEAD) + p('three'), cut('0', 0, '1', 2), [' ree']],
    ['over a table', p('Term', HEAD) + cell(p('c')) + p('plain'), cut('0', 0, '2', 2), [' ain']],
    ['in a cell', cell(p('Term', HEAD) + p('plain')) + p('z'), cut('0.0.0.0', 0, '0.0.0.1', 2), ['[ ain]', ' z']],
    ['into the end of a section', p('Term', HEAD) + p('plain', SECT) + p('z'), cut('0', 0, '1', 2), [' ain', '<sect>', ' z']],
  ])('%s', async (_, body, act, want) => does(await file(body), act, want))

  // some of the first one is left: the text of the second goes on in it
  test.each<[string, string, Act, string[]]>([
    ['Delete from inside it', two, cut('0', 2, '1', 3), ['H Te work is done.', ' End']],
    ['typed over from inside it', two, typed('X', '0', 2, '1', 3), ['H TeX work is done.', ' End']],
    ['Delete from inside it, over a table', p('Term', HEAD) + cell(p('c')) + p('plain'), cut('0', 2, '2', 2), ['H Teain']],
    ['Backspace at the start of the second', two, back('1'), ['H TermAll work is done.', ' End']],
    ['Delete at the end of the first', two, del('0', 4), ['H TermAll work is done.', ' End']],
    ['an empty second one', p('Term', HEAD) + p('') + p('z'), back('1'), ['H Term', ' z']],
  ])('as before: %s', async (_, body, act, want) => does(await file(body), act, want))

  test('pasted over: the last line is in the second one', async () => {
    const d = await file(two)
    await does(d, (d) => opInsert(d.ed, at(d, sel('0', 0, '1', 3)), 'one\ntwo'), [' one', ' two work is done.', ' End'])
  })

  // (what is typed over text looks as that did, as in Word: it is said of it, for its paragraph is the second one)
  const LINE = '<w:i/><w:sz w:val="40"/>'
  test.each<[string, string, string]>([
    ['a heading', p('Term', HEAD) + p('plain'), ' Xain {X:b16+ain:11}'],
    ['a heading in red', p(r('Term', '<w:color w:val="FF0000"/>'), HEAD) + p('plain'), ' Xain {X:b16#ff0000+ain:11}'],
    ['plain text, into a heading', p('Term') + p('Heading', HEAD), 'H Xading {X:11+ading:b16}'],
    ['a quote, into a heading', p('Term', QUOTE) + p('Heading', HEAD), 'H Xading {X:i11+ading:b16}'],
    ['bold text, into plain text', p(r('Term', '<w:b/>')) + p('plain'), ' Xain {X:b11+ain:11}'],
    ['plain text, into plain text', p('Term') + p('plain'), ' Xain {Xain:11}'],
    ['an empty line with a look', p('', `<w:rPr>${LINE}</w:rPr>`) + p('plain'), ' Xain {X:i20+ain:11}'],
    ['an empty heading', p('', HEAD) + p('plain'), ' Xain {X:b16+ain:11}'],
    ['an empty line, into one with an italic mark', p('') + p('plain', '<w:rPr><w:i/></w:rPr>'), ' Xain {Xain:11}'],
    ['an empty line with a look, into one with a bold mark', p('', `<w:rPr>${LINE}</w:rPr>`) + p('plain', '<w:rPr><w:b/></w:rPr>'), ' Xain {X:i20+ain:11}'],
  ])('typed over: %s', async (_, body, want) => {
    const d = await file(body)
    await does(d, typed('X', '0', 0, '1', 2))
    expect(drawn(d)).toEqual([want])
  })

  test('typed over an empty line with more of a look', async () => {
    const more = '<w:strike/><w:highlight w:val="yellow"/><w:u w:val="single"/><w:vertAlign w:val="superscript"/>'
    const d = await file(p('', `<w:rPr>${more}</w:rPr>`) + p('plain'))
    typed('X', '0', 0, '1', 2)(d)
    expect(await d.xml()).toContain(`<w:p><w:r><w:rPr>${more}</w:rPr><w:t xml:space="preserve">X</w:t></w:r><w:r><w:t xml:space="preserve">ain<`)
  })

  test('typed over: a line just made by Enter in a paragraph with a look', async () => {
    const d = await file(p(r('Term', LINE), `<w:rPr>${LINE}</w:rPr>`) + p('plain'))
    opEnter(d.ed, at(d, sel('0', 4)))
    typed('X', '1', 0, '2', 2)(d)
    const again = await d.reopen()
    for (const it of [d, again]) expect(drawn(it)).toEqual([' Term {Term:i20}', ' Xain {X:i20+ain:11}'])
    again.close()
  })

  test('typed over from inside a heading: only the text is new', async () => {
    const d = await file(two)
    typed('X', '0', 2, '1', 3)(d)
    expect(await d.xml()).toMatch(/<\/w:pPr><w:r><w:t[^>]*>TeX work is done\.<\/w:t>/)
  })

  test('typed over plain text, into a heading in red: it is said to have the automatic color', async () => {
    const d = await file(p('Term') + p('Heading', HEAD), { styles: PARTS.styles!.replace('<w:b/>', '<w:b/><w:color w:val="FF0000"/>') })
    await does(d, typed('X', '0', 0, '1', 2))
    expect(drawn(d)).toEqual(['H Xading {X:11+ading:b16#ff0000}'])
  })

  test('typed over as a change: it is in the first one, and says how that looks', async () => {
    const d = await file(two)
    d.ed.setTracking(true)
    typed('X', '0', 0, '1', 3)(d)
    expect(await d.xml()).toMatch(/<w:ins [^>]*><w:r><w:rPr><w:b\/><w:bCs\/><w:sz w:val="32"\/><w:szCs w:val="32"\/><\/w:rPr><w:t[^>]*>X<\/w:t>/)
  })

  // (`off`: what is said of the text, for the style it now stands in has it and the one it was in has not)
  const CLAUSE = '<w:caps/><w:smallCaps/><w:strike/><w:u w:val="single"/><w:spacing w:val="40"/>'
  const OFF = '<w:caps w:val="0"/><w:smallCaps w:val="0"/><w:strike w:val="0"/><w:spacing w:val="0"/><w:u w:val="none"/>'
  test.each([
    ['in the style menu', '<w:qFormat/>'],
    ['that the style menu has not', '<w:semiHidden/>'],
  ])('typed over plain text into a style %s, and back: underline, capitals and spacing too', async (_, menu) => {
    const styles = `${PARTS.styles}<w:style w:type="paragraph" w:customStyle="1" w:styleId="C"><w:name w:val="Clause"/>${menu}<w:rPr>${CLAUSE}</w:rPr></w:style>`
    const clause = '<w:pStyle w:val="C"/>'
    const kinds = (s: string) => [...s.matchAll(/<w:(\w+)[^>]*>/g)].map((m) => m[0]).sort()
    for (const tracking of [false, true])
      for (const [body, want] of [[p('Term') + p('Clause', clause), OFF], [p('Term', clause) + p('plain'), CLAUSE]]) {
        const d = await file(body, { styles })
        d.ed.setTracking(tracking)
        typed('X', '0', 0, '1', 2)(d)
        const said = /<w:rPr>((?:(?!<\/w:rPr>).)*)<\/w:rPr><w:t[^>]*>X</.exec(await d.xml())?.[1] ?? ''
        expect(kinds(said)).toEqual(kinds(want))
        // (Clear formatting takes all of it away again)
        at(d, sel('0', 0, '0', 1))
        d.ed.clearFormat()
        expect(await d.xml()).toMatch(/<w:r>(<w:rPr\/>)?<w:t[^>]*>X/)
      }
  })

  test('typed over a heading whose style was changed just now: as that looks now', async () => {
    const d = await file(p('Term', HEAD) + p('plain'))
    d.ed.styled(await d.client.call('docx.styleSet', 'H1', { u: 'single' }))
    typed('X', '0', 0, '1', 2)(d)
    expect(await d.xml()).toMatch(/<w:u w:val="single"\/><\/w:rPr><w:t[^>]*>X</)
  })

  test('typed over an empty heading that is not bold itself: it is not', async () => {
    const d = await file(p('', `${HEAD}<w:rPr><w:b w:val="0"/></w:rPr>`) + p('plain'))
    typed('X', '0', 0, '1', 2)(d)
    expect(drawn(d)).toEqual([' Xain {X:16+ain:11}'])
  })

  test.each([
    ['yellow, superscript and struck', '<w:strike/><w:highlight w:val="yellow"/><w:vertAlign w:val="superscript"/>'],
    ['underlined, struck and spaced', '<w:strike/><w:spacing w:val="20"/><w:u w:val="single"/>'],
  ])('typed over text that is %s itself: so is that', async (_, more) => {
    const d = await file(p(r('Term', more), HEAD) + p('plain'))
    typed('X', '0', 0, '1', 2)(d)
    const said = /<w:rPr>((?:(?!<\/w:rPr>).)*)<\/w:rPr><w:t[^>]*>X</.exec(await d.xml())?.[1] ?? ''
    for (const el of more.match(/<[^>]*>/g)!) expect(said).toContain(el)
    expect(said).toContain('<w:b/>')
  })

  test('a cell emptied: what is typed in it then is like the paragraph that is left', async () => {
    const d = await file(cell(p(r('Term', '<w:color w:val="FF0000"/>'), HEAD) + p('plain')).replace('</w:tr>', `<w:tc><w:tcPr/>${p('k')}</w:tc></w:tr>`) + p('z'))
    opDelete(d.ed, at(d, sel('0.0.0.0', 0, '0.0.1.0', 1)))
    opInsert(d.ed, at(d, sel('0.0.0.0', 0)), 'x')
    await d.settle()
    expect(drawn(d)).toEqual(['[ x, ] {x:11|}', ' z {z:11}'])
  })

  test('the selection ends behind the second page break of a paragraph: it is that one still', async () => {
    const page = '<w:r><w:br w:type="page"/></w:r>'
    const d = await file(p('Term', HEAD) + p(r('one') + page + r('two') + page + r('three'), MID) + p('z'))
    await does(d, cut('0', 0, '3', 2), ['~ ree', ' z'])
  })

  test('typed over in a Markdown file: only the styles of its lines are saved', async () => {
    const d = await load(new Blob(['# Term\n\nplain\n']), 'a.md')
    open.push(d)
    typed('X', '0', 0, '1', 2)(d)
    await d.settle()
    expect(drawn(d)).toEqual([' Xain {Xain:11}'])
    expect(saveMarkdown((await d.client.call('plain.source')) as string, d.blocks).text).toBe('Xain\n')
  })

  test('typed over a heading with a color of the theme: it is that color still, not its value', async () => {
    const d = await file(p(r('Blue', '<w:color w:val="4472C4" w:themeColor="accent1"/>'), HEAD) + p('plain'))
    typed('X', '0', 0, '1', 2)(d)
    expect(await d.xml()).toContain('<w:p><w:r><w:rPr><w:b/><w:bCs/><w:color w:val="4472C4" w:themeColor="accent1"/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>')
  })

  test('typed over text in the font and the color of its style, into a style with others, and back', async () => {
    const font = (n: string) => `<w:rFonts w:ascii="${n}" w:hAnsi="${n}"/>`
    const rPrDefault = `${font('Arial')}<w:color w:val="333333"/>`
    const styles = PARTS.styles!.replace('<w:b/>', `${font('Georgia')}<w:color w:val="FF0000"/><w:b/>`)
    for (const [body, want] of [
      [p('Term') + p('Heading', HEAD), ['Arial', '#333333', 'Georgia', '#ff0000']],
      [p('Term', HEAD) + p('plain'), ['Georgia', '#ff0000', 'Arial', '#333333']],
      [p(r('Term', font('Verdana')), HEAD) + p('plain'), ['Verdana', '#ff0000', 'Arial', '#333333']],
    ] as const) {
      const d = await file(body, { styles, rPrDefault })
      typed('X', '0', 0, '1', 2)(d)
      await d.settle()
      for (const it of [d, await d.reopen()]) expect((it.blocks[0] as Paragraph).runs.flatMap((x) => (x.t === 'text' ? [x.s.font?.match(/\w+/)?.[0], x.s.color] : []))).toEqual([...want])
    }
  })

  test('typed over text in the font of the document: nothing is said of that', async () => {
    const d = await file(p('Term', HEAD) + p('plain'), { rPrDefault: '<w:rFonts w:ascii="Arial" w:hAnsi="Arial"/>' })
    typed('X', '0', 0, '1', 2)(d)
    expect(await d.xml()).toContain('<w:body><w:p><w:r><w:rPr><w:b/><w:bCs/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr>')
  })

  test('what is typed then is like the text there', async () => {
    const d = await file(p(r('Term', '<w:color w:val="FF0000"/>'), HEAD) + p('plain'))
    cut('0', 0, '1', 2)(d)
    opInsert(d.ed, at(d, d.ed.pendingSel ?? sel('0', 0)), 'x')
    await d.settle()
    expect(drawn(d)).toEqual([' xain {xain:11}'])
  })

  test('into an empty line that is hidden: the first one is left, a line that is seen', async () => {
    const d = await file(p('Term', HEAD) + p('', '<w:rPr><w:vanish/></w:rPr>') + p('End'))
    await does(d, cut('0', 0, '1', 0), ['H ', ' End'])
  })

  test('with a page break in the second one before the end of the selection', async () => {
    const d = await file(p('Term', HEAD) + p(r('one') + '<w:r><w:br w:type="page"/></w:r>' + r('two'), MID) + p('z'))
    await does(d, cut('0', 0, '2', 1), ['~ wo', ' z'])
  })
})

describe('a table and a paragraph pasted before text: the page shows what is saved (#1594)', () => {
  const source = p('Before') + cell(p('c')) + p(r('Notices') + r(' red', '<w:color w:val="FF0000"/>'), HEAD) + p('z')
  for (const [name, into, o] of [
    ['at the start', p('text here'), 0],
    ['in the middle', p('text here'), 5],
    ['at the end', p('text here'), 9],
    ['in a quote', p('text here', QUOTE), 0],
    ['in an empty one', p(''), 0],
  ] as const) {
    for (const tracking of [false, true]) {
      test(`${name}${tracking ? ', as a change' : ''}`, async () => {
        const d = await file(p('a') + into + source)
        d.ed.setTracking(tracking)
        const [kind] = look(d.blocks[1]).split(' ')
        await does(d, (d) => d.ed.pasteRich(at(d, sel('1', o)), copied(d, sel('3.0.0.0', 0, '4', 11))))
        // the look of the paragraph pasted into, and the color that is the text's own
        const line = drawn(d).find((x) => x.includes('Notices'))!
        const mark = tracking ? 'ins' : ''
        expect(line).toStartWith(`${kind} Notices red`)
        expect(line).toContain(into.includes('"Q"') ? `{Notices:i11${mark}+ red:i11#ff0000${mark}` : `{Notices:11${mark}+ red:11#ff0000${mark}`)
      })
    }
  }
})

/** a repeatable random number below `n` */
const dice = (seed: number) => (n: number) => {
  seed = (Math.imul(seed ^ (seed >>> 15), 0x2c1b3c6d) + 0x9e3779b9) | 0
  return ((seed ^ (seed >>> 13)) >>> 0) % n
}

test('made-up documents: joins of every kind, the page is the file, Undo and Redo bring all back', async () => {
  const KINDS = ['', '', HEAD, QUOTE, ITEM, MID, PAGE]
  let joins = 0
  for (let seed = 1; seed <= Number(process.env.SEEDS ?? 40); seed++) {
    const of = dice(seed)
    const line = (i: number) => p(of(4) ? r(`t${i}`) + (of(3) ? '' : r('red', '<w:color w:val="FF0000"/>')) : '', KINDS[of(KINDS.length)])
    const body = Array.from({ length: 4 + of(4) }, (_, i) => (!i || of(6) ? line(i) : cell(line(i) + line(i + 10)))).join('') + p('End')
    const d = await file(body + p('x', QUOTE) + cell(p('c', MID)) + p('Notes', HEAD) + p('y'))
    // (what is copied and pasted stands at the end)
    const steps: string[] = []
    const states = [drawn(d)]
    const check = async () => {
      await d.settle()
      const again = await d.reopen()
      expect([`seed ${seed}`, ...steps, ...drawn(again)]).toEqual([`seed ${seed}`, ...steps, ...drawn(d)])
      again.close()
    }
    for (let k = 0; k < 4; k++) {
      const src = d.blocks.length - 4
      const tops = d.blocks.slice(0, src - 1).flatMap((_, i) => (d.ed.para(String(i)) ? [i] : []))
      if (!tops.length) break
      const [i, j] = [tops[of(tops.length)], tops[of(tops.length)]].sort((a, b) => a - b)
      const len = (i: number) => (d.blocks[i] as Paragraph).runs.reduce((n, x) => n + (x.t === 'text' ? x.text.length : 1), 0)
      const [a, b] = [of(2) ? 0 : of(len(i) + 1), of(len(j) + 1)]
      const s = sel(String(i), i === j ? Math.min(a, b) : a, String(j), i === j ? Math.max(a, b) : b)
      const how = of(6)
      ;[
        () => opDelete(d.ed, at(d, s)),
        () => opInsert(d.ed, at(d, s), 'X'),
        () => opEnter(d.ed, at(d, s)),
        () => opBackspace(d.ed, at(d, sel(String(j), 0))),
        () => opDeleteForward(d.ed, at(d, sel(String(i), len(i)))),
        () => d.ed.pasteRich(at(d, s), copied(d, [sel(`${src}`, 0, `${src + 2}`, 5), sel(`${src + 1}.0.0.0`, 0, `${src + 2}`, 5), sel(`${src + 2}`, 0, `${src + 3}`, 1)][of(3)])),
      ][how]()
      if (i !== j) joins++
      steps.push(`${how} ${JSON.stringify(s)}`)
      await check()
      const now = drawn(d)
      if (now.join('\n') !== states.at(-1)!.join('\n')) states.push(now)
    }
    const last = states.at(-1)!
    while (d.ed.canUndo) d.ed.undo()
    await check()
    expect([`seed ${seed}`, ...drawn(d)]).toEqual([`seed ${seed}`, ...states[0]])
    while (d.ed.canRedo) d.ed.redo()
    await check()
    expect([`seed ${seed}`, ...drawn(d)]).toEqual([`seed ${seed}`, ...last])
    open.splice(0).forEach((d) => d.close())
  }
  expect(joins).toBeGreaterThan(60)
}, 60_000)

describe('in a room', () => {
  const shape = (blocks: Block[]) => blocks.map(look)
  const body = p('Term', HEAD) + p('All work is done.') + p('End')

  test('one deletes from the start of a heading into the text while another types in both', async () => {
    for (const first of [0, 1]) {
      const { a, b, shows } = await docxRoom(body, shape, PARTS)
      const acts = [() => opDelete(a.ed, sel('0', 0, '1', 3)), () => (opInsert(b.ed, sel('1', 17), ' Yes.'), opInsert(b.ed, sel('0', 2), 'QQ'))]
      for (const k of [first, 1 - first]) acts[k]()
      const now = (await shows()) as string[]
      // (what was typed in the heading is kept, and the line is the text)
      expect(now.join('|')).toMatch(/^ .*work is done\. Yes\.\| End$/)
      a.ed.undo()
      const undone = (await shows()) as string[]
      expect(undone.join('|')).toContain('work is done. Yes.')
      a.ed.redo()
      await shows()
    }
  })

  test('two join the same two paragraphs at once, each in a way of its own', async () => {
    for (const first of [0, 1]) {
      const { a, b, shows } = await docxRoom(body, shape, PARTS)
      const acts = [() => opDelete(a.ed, sel('0', 0, '1', 3)), () => opBackspace(b.ed, sel('1', 0))]
      for (const k of [first, 1 - first]) acts[k]()
      const now = (await shows()) as string[]
      expect(now.join('|')).toContain('work is done.')
      expect(now.at(-1)).toBe(' End')
      opInsert(b.ed, sel('0', 0), 'x')
      await shows()
    }
  })

  test('a table and a heading pasted by one, text typed behind it by the other', async () => {
    const { a, b, shows } = await docxRoom(p('one') + p('text here', QUOTE) + cell(p('c')) + p('Notices', HEAD) + p('z'), shape, PARTS)
    a.ed.pasteRich(sel('1', 0), copied(a, sel('2.0.0.0', 0, '3', 7)))
    opInsert(b.ed, sel('1', 9), '!')
    expect(await shows()).toEqual([' one', '[ c]', 'Q Noticestext here!', '[ c]', 'H Notices', ' z'])
    a.ed.undo()
    expect(await shows()).toEqual([' one', 'Q text here!', '[ c]', 'H Notices', ' z'])
  })
})
