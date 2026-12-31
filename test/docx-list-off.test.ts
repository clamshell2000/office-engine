/** A list item of the style List Paragraph goes back to the default style when its number is turned off (#1715) */
import { expect, test } from 'bun:test'
import type { Block, Paragraph } from '../src/core/docx/types'
import { saveMarkdown } from '../src/core/markdown/save'
import { opEnter } from '../src/react/edit/input'
import { bareDocx, listParts, para, type DocxParts } from './docx-builder'
import { docxRoom } from './docx-room'
import { caret, load, textOf } from './docx-table-harness'

const style = (id: string, name: string, pPr: string, on = 'Normal') => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${name}"/><w:basedOn w:val="${on}"/><w:pPr>${pPr}</w:pPr></w:style>`
const styles = (id = 'ListParagraph') =>
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:pPr><w:spacing w:after="160"/></w:pPr></w:style>' +
  style(id, 'List Paragraph', '<w:ind w:left="720"/><w:contextualSpacing/>') +
  style('Steps', 'Steps', '<w:ind w:left="1440"/>') +
  style('Mine', 'My list', '<w:ind w:right="200"/>', id)
const level = (left: number, fmt = 'decimal', text = '%1.') => `<w:numFmt w:val="${fmt}"/><w:lvlText w:val="${text}"/><w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr>`
const LIST = listParts(level(720), level(1440, 'lowerLetter', '%2)'))
const item = (text: string, ilvl = 0, id = 'ListParagraph', more = '') => para(text, `<w:pStyle w:val="${id}"/><w:numPr><w:ilvl w:val="${ilvl}"/><w:numId w:val="1"/></w:numPr>${more}`)
const open = async (body: string, parts: DocxParts = {}) => load(await bareDocx(body, { styles: styles(), ...LIST, ...parts }))
/** "marker text style indent" of each paragraph; the default style is '' */
const shape = (blocks: Block[]) => blocks.filter((b): b is Paragraph => b.t === 'p').map((p) => [p.marker?.text.trim() ?? '-', textOf(p), p.sid === 'Normal' ? '' : (p.sid ?? ''), p.ps.indL ?? 0].join(' '))
const at = (d: Awaited<ReturnType<typeof open>>, a: string, f = a) => (d.ed.input.lastSel = { a: { pa: a, o: 0 }, f: { pa: f, o: 1 } })
const THREE = item('a') + item('b') + item('c') + para('end')

for (const kind of ['the button', 'the API of the host'])
  test(`the number turned off by ${kind}: at the margin in the default style, in the file too; Undo and Redo`, async () => {
    const d = await open(THREE)
    const was = shape(d.blocks)
    expect(was).toEqual(['1. a ListParagraph 36', '2. b ListParagraph 36', '3. c ListParagraph 36', '- end  0'])
    at(d, '1')
    if (kind === 'the button') d.ed.toggleList('number')
    else d.ed.setList(null)
    await d.settle()
    const off = ['1. a ListParagraph 36', '- b  0', '2. c ListParagraph 36', '- end  0']
    expect(shape(d.blocks)).toEqual(off)
    expect((await d.xml()).match(/<w:p>(?:(?!<w:p>).)*>b<.*?<\/w:p>/)![0]).not.toMatch(/pStyle|numPr|w:ind/)
    const again = await d.reopen()
    expect(shape(again.blocks)).toEqual(off)
    d.ed.undo()
    await d.settle()
    expect(shape(d.blocks)).toEqual(was)
    d.ed.redo()
    await d.settle()
    expect(shape(d.blocks)).toEqual(off)
    d.close(), again.close()
  })

test('turned on again it is the item it was; a style given in between stays', async () => {
  const d = await open(THREE)
  const was = shape(d.blocks)
  at(d, '0', '2')
  d.ed.toggleList('number')
  await d.settle()
  expect(shape(d.blocks)).toEqual(['- a  0', '- b  0', '- c  0', '- end  0'])
  d.ed.toggleList('number')
  await d.settle()
  expect(shape(d.blocks)).toEqual(was)
  // (parted by Enter while it was none: both parts)
  at(d, '1')
  d.ed.toggleList('number')
  opEnter(d.ed, caret('1', 1))
  await d.settle()
  at(d, '1', '2')
  d.ed.toggleList('number')
  await d.settle()
  expect(shape(d.blocks).map((x) => x.split(' ').slice(1).join(' '))).toEqual(['a ListParagraph 36', 'b ListParagraph 36', ' ListParagraph 36', 'c ListParagraph 36', 'end  0'])
  d.ed.undo()
  d.ed.undo()
  d.ed.undo()
  await d.settle()
  expect(shape(d.blocks)).toEqual(was)
  at(d, '1')
  d.ed.toggleList('number')
  d.ed.setPara({ style: 'Steps' })
  d.ed.toggleList('number')
  await d.settle()
  expect(d.ed.para('1')!.sid).toBe('Steps')
  // (another marker is no turning off, and what never had the style does not get it)
  at(d, '0', '3')
  d.ed.toggleList('bullet')
  await d.settle()
  expect(shape(d.blocks).map((x) => x.split(' ')[2])).toEqual(['ListParagraph', 'Steps', 'ListParagraph', ''])
  d.close()
})

test('the style is known by its name; another style, one based on it, and an indent of the paragraph stay', async () => {
  const d = await open(item('a', 0, 'Listenabsatz') + item('b', 0, 'Steps') + item('c', 0, 'Mine') + item('d', 0, 'Listenabsatz', '<w:ind w:left="500" w:hanging="200"/>') + para('e', '<w:pStyle w:val="Listenabsatz"/>'), { styles: styles('Listenabsatz') })
  at(d, '0', '3')
  d.ed.toggleList('number')
  await d.settle()
  expect(shape(d.blocks)).toEqual(['- a  0', '- b Steps 72', '- c Mine 36', '- d  25', '- e Listenabsatz 36'])
  // (a paragraph of the style that is no item is none after it, and keeps the style)
  d.ed.undo()
  await d.settle()
  at(d, '3', '4')
  d.ed.setList(null)
  await d.settle()
  expect(shape(d.blocks).slice(3)).toEqual(['- d  25', '- e Listenabsatz 36'])
  d.close()
})

test('Enter in an empty item ends the list at the margin; Backspace at the start keeps the text where it is', async () => {
  const d = await open(item('a') + item('', 1) + item('c'))
  d.ed.input.lastSel = caret('1')
  opEnter(d.ed, caret('1'))
  await d.settle()
  expect(shape(d.blocks)[1]).toBe('2.  ListParagraph 36')
  opEnter(d.ed, caret('1'))
  await d.settle()
  expect(shape(d.blocks)).toEqual(['1. a ListParagraph 36', '-   0', '2. c ListParagraph 36'])
  expect(d.ed.backspaceAtStart('2', d.ed.para('2')!)).toBe(true)
  await d.settle()
  expect(shape(d.blocks)[2]).toBe('- c ListParagraph 36')
  d.close()
})

test('in a room both copies show it and save it', async () => {
  const r = await docxRoom(THREE, shape, { styles: styles(), ...LIST })
  at(r.a, '0', '1')
  r.a.ed.toggleList('number')
  at(r.b, '2')
  r.b.ed.setList(null)
  expect(await r.shows()).toEqual(['- a  0', '- b  0', '- c  0', '- end  0'])
  at(r.a, '0')
  r.a.ed.toggleList('number')
  expect((await r.shows() as string[])[0]).toBe('1. a ListParagraph 36')
  r.a.ed.undo()
  r.a.ed.undo()
  expect(await r.shows()).toEqual(['1. a ListParagraph 36', '2. b ListParagraph 36', '- c  0', '- end  0'])
})

test('an item cut by a page break: all of it, and one Undo', async () => {
  const cut = '<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr><w:r><w:t>one</w:t></w:r><w:r><w:br w:type="page"/></w:r><w:r><w:t>two</w:t></w:r></w:p>'
  const d = await open(cut + item('b'))
  const was = shape(d.blocks)
  at(d, '1')
  d.ed.toggleList('number')
  await d.settle()
  expect(shape(d.blocks)).toEqual(['- one  0', '- two  0', '1. b ListParagraph 36'])
  d.ed.undo()
  await d.settle()
  expect(shape(d.blocks)).toEqual(was)
  d.close()
})

test('in a Markdown file the paragraph below an item stays one of the item', async () => {
  const d = await load(new File(['- one\n- two\n'], 'x.md', { type: 'text/markdown' }))
  at(d, '1')
  d.ed.toggleList('bullet')
  await d.settle()
  expect(saveMarkdown('- one\n- two\n', d.blocks).text).toBe('- one\n\n  two\n')
  d.close()
})
