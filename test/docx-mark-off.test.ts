/** Bold, italic… switched off where no style has it leaves nothing on the text, and the style chosen next decides (#1330) */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opEnter, opInsert } from '../src/react/edit/input'
import { plen, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, type DocxParts } from './docx-builder'

const clients: DocumentClient[] = []
afterEach(() => {
  for (const client of clients.splice(0)) client.destroy()
})

const style = (type: 'paragraph' | 'character' | 'table', id: string, rPr: string, more = '') => `<w:style w:type="${type}" w:styleId="${id}"><w:name w:val="${id}"/>${more}<w:rPr>${rPr}</w:rPr></w:style>`
const STYLES =
  style('paragraph', 'H2', '<w:b/><w:sz w:val="28"/>', '<w:next w:val="Normal"/>') +
  style('paragraph', 'Quote', '<w:i/><w:u w:val="single"/><w:strike/>') +
  style('paragraph', 'Arabic', '<w:bCs/>') +
  style('character', 'Strong', '<w:b/>')
const run = (text: string, rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (sid: string, ...runs: string[]) => `<w:p>${sid ? `<w:pPr><w:pStyle w:val="${sid}"/></w:pPr>` : ''}${runs.join('')}</w:p>`

async function open(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  const ed = new DocxEditor(client, st, () => {})
  client.on('docx:meta', (m) => {
    if (m.styles) ed.styles = m.styles
    ed.marks = m.marks
  })
  await client.call('docx.start')
  let at: Sel | null = null
  ed.input.sel = () => at
  ed.input.readSel = () => null
  const select = (pa: string, o: number, to = o) => (at = ed.input.lastSel = { a: { pa, o }, f: { pa, o: to } })
  const settle = async () => {
    while (ed.busy) await Bun.sleep(1)
  }
  const type = (text: string) => {
    const { pa, o } = at!.a
    opInsert(ed, at!, text)
    select(pa, o + text.length)
  }
  const enter = () => {
    const i = Number(at!.a.pa)
    opEnter(ed, at!)
    select(String(i + 1), 0)
  }
  /** the text of each paragraph with the marks of each run */
  const looks = () => {
    const of = (b: Block): string[] =>
      b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.flatMap(of))) : b.t !== 'p' ? [] : [b.runs.map((r) => (r.t !== 'text' ? '*' : r.text + [r.s.b && 'b', r.s.i && 'i', r.s.u && r.s.u !== 'none' && 'u', r.s.strike && 's', r.s.va].filter(Boolean).map((k) => `<${k}>`).join(''))).join('|')]
    return st.blocks.flatMap(of)
  }
  const reopen = async () => {
    await settle()
    const file = await client.call('save')
    const xml = await (await ZipArchive.open(new BlobSource(file))).text('word/document.xml')
    return { xml, ...(await open(file)) }
  }
  /** what is shown is what the file gives, and the file says nothing "off" but `n` times */
  const same = async (want: string[], n = 0) => {
    await settle()
    const now = looks()
    const again = await reopen()
    // (runs that look alike are one in the file)
    const one = (l: string[]) => l.map((x) => x.split('|').reduce((out: string[], r) => { const k = /(<.*)?$/.exec(r)![0]; const last = out.at(-1); if (last !== undefined && /(<.*)?$/.exec(last)![0] === k) out[out.length - 1] = last.slice(0, last.length - k.length) + r; else out.push(r); return out }, []).join('|'))
    expect(one(now)).toEqual(want)
    expect(one(again.looks())).toEqual(want)
    // (the look each letter is kept with, "not bold" said or not: another copy in a room has that of the file.)
    const kept = (blocks: Block[]): string[] =>
      blocks.flatMap((b) => {
        if (b.t === 'tbl') return b.rows.flatMap((r) => r.cells.flatMap((c) => kept(c.blocks)))
        const look = (s: object) => JSON.stringify(Object.entries(s).filter(([, v]) => v !== undefined).sort())
        return b.t === 'p' ? b.runs.flatMap((r) => (r.t === 'text' ? Array<string>(r.text.length).fill(look(r.s)) : [])) : []
      })
    expect(kept(st.blocks)).toEqual(kept(again.st.blocks))
    expect((again.xml.match(/<w:(b|i|strike) w:val="0"\/>|<w:u w:val="none"\/>|w:val="baseline"/g) ?? []).length).toBe(n)
    return again
  }
  return { client, ed, st, select, settle, type, enter, looks, reopen, same, len: (pa: string) => plen(ed.para(pa)!.runs as RRun[]) }
}
const docx = async (body: string, parts: DocxParts = {}) => open(await bareDocx(body, { styles: STYLES, ...parts }))

describe('in plain text', () => {
  for (const wait of [true, false])
    test(`bold on, a word, bold off, more text, Enter, a heading ${wait ? '' : '(typed at once)'}`, async () => {
      const d = await docx(p('H2', run('Our plan')) + p('') + p('', run('End')))
      const then = () => (wait ? d.settle() : undefined)
      d.select('1', 0)
      d.ed.toggle('b')
      d.type('Goals:')
      await then()
      d.ed.toggle('b')
      expect(d.ed.state()).toMatchObject({ b: false })
      d.type(' more trees')
      await then()
      d.enter()
      await then()
      d.ed.setPara({ style: 'H2' })
      await then()
      d.type('Next steps')
      await d.settle()
      expect(d.ed.state()).toMatchObject({ b: true })
      await d.same(['Our plan<b>', 'Goals:<b>| more trees', 'Next steps<b>', 'End'])
    })

  test('selected, each mark on and off, then a style that has it', async () => {
    const d = await docx(p('', run('Plain text')) + p('', run('Other text')))
    d.select('0', 0, 10)
    for (const k of ['b', 'b', 'i', 'i', 'u', 'u', 'strike', 'strike'] as const) d.ed.toggle(k)
    for (const k of ['sup', 'sup', 'sub', 'sub'] as const) d.ed.toggleScript(k)
    await d.same(['Plain text', 'Other text'])
    d.ed.setPara({ style: 'H2' })
    await d.same(['Plain text<b>', 'Other text'])
    d.ed.setPara({ style: 'Quote' })
    await d.same(['Plain text<i><u><s>', 'Other text'])
  })

  test('bold of the file taken off: nothing is left of it, and Undo brings it back', async () => {
    const d = await docx(p('', run('A '), run('bold', '<w:b/><w:color w:val="C00000"/>'), run(' word')))
    d.select('0', 2, 6)
    d.ed.toggle('b')
    const again = await d.same(['A bold word'])
    expect(again.xml).toContain('<w:rPr><w:color w:val="C00000"/></w:rPr>')
    d.ed.undo()
    await d.same(['A |bold<b>| word'])
    d.ed.redo()
    await d.same(['A bold word'])
  })

  test('on and off again at the caret, with nothing typed, before a style is chosen', async () => {
    const d = await docx(p('') + p('', run('End')))
    d.select('0', 0)
    d.ed.toggle('b')
    d.ed.toggle('b')
    d.ed.setPara({ style: 'H2' })
    await d.settle()
    d.type('Head')
    await d.same(['Head<b>', 'End'])
  })

  test('painted with the look of plain text', async () => {
    const d = await docx(p('', run('plain ')) + p('', run('bold', '<w:b/><w:i/><w:vertAlign w:val="superscript"/>')))
    d.select('0', 1)
    d.ed.copyKeyFormat()
    d.select('1', 0, 4)
    d.ed.pasteKeyFormat()
    await d.same(['plain ', 'bold'])
  })
})

describe('where a style has the mark, "off" is said', () => {
  test('a word of a heading; it stays off in another heading, and on again is on', async () => {
    const d = await docx(p('H2', run('Our plan')) + p('Quote', run('Said')))
    d.select('0', 0, 3)
    d.ed.toggle('b')
    await d.same(['Our| plan<b>', 'Said<i><u><s>'], 1)
    d.ed.toggle('b')
    await d.same(['Our plan<b>', 'Said<i><u><s>'])
    d.select('1', 0, 4)
    for (const k of ['i', 'u', 'strike'] as const) d.ed.toggle(k)
    await d.same(['Our plan<b>', 'Said'], 3)
  })

  test('chosen a moment ago, before the engine has answered', async () => {
    const d = await docx(p('', run('Some text')))
    d.select('0', 0, 9)
    d.ed.setPara({ style: 'H2' })
    d.ed.toggle('b')
    d.ed.toggle('b')
    await d.same(['Some text'], 1)
  })

  test('a character style, the defaults of the document, bold of complex scripts, a table style', async () => {
    const d = await docx(p('', run('so '), run('strong', '<w:rStyle w:val="Strong"/>')) + p('Arabic', run('text')))
    d.select('0', 3, 9)
    d.ed.toggle('b')
    await d.same(['so strong', 'text'], 1)
    d.select('1', 0, 4)
    d.ed.toggle('b')
    d.ed.toggle('b')
    await d.same(['so strong', 'text'], 2)

    const all = await docx(p('', run('text')) + p('Light', run('light')), { rPrDefault: '<w:b/>', styles: STYLES + style('paragraph', 'Light', '<w:b w:val="0"/>') })
    all.select('0', 0, 4)
    all.ed.toggle('b')
    await all.same(['text', 'light'], 1)
    all.select('1', 0, 5)
    all.ed.toggle('b')
    all.ed.toggle('b')
    await all.same(['text', 'light'], 1)

    const cell = (t: string) => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p('', run(t))}</w:tc>`
    const tbl = `<w:tbl><w:tblPr><w:tblStyle w:val="Grid"/><w:tblLook w:firstRow="1" w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell('Head')}</w:tr><w:tr>${cell('body')}</w:tr></w:tbl>`
    const t = await docx(tbl + p(''), { styles: STYLES + '<w:style w:type="table" w:styleId="Grid"><w:name w:val="Grid"/><w:tblStylePr w:type="firstRow"><w:rPr><w:b/></w:rPr></w:tblStylePr></w:style>' })
    t.select('0.0.0.0', 0, 4)
    t.ed.toggle('b')
    t.select('0.1.0.0', 0, 4)
    t.ed.toggle('i')
    t.ed.toggle('i')
    await t.same(['Head', 'body', ''], 1)
  })

  test('a style that switches a mark off itself, on a bold one: "off" is in the look, as the file has it', async () => {
    const d = await docx(p('Off', run('Selected')) + p('Off', run('Typed')), { styles: STYLES + style('paragraph', 'Off', '<w:b w:val="0"/><w:iCs w:val="0"/><w:u w:val="none"/><w:strike w:val="0"/>', '<w:basedOn w:val="H2"/>') })
    d.select('0', 0, 8)
    for (const k of ['b', 'b', 'i', 'i', 'u', 'u', 'strike', 'strike'] as const) d.ed.toggle(k)
    await d.same(['Selected', 'Typed'])
    d.select('1', 5)
    for (const k of ['b', 'b', 'i', 'i', 'u', 'u', 'strike', 'strike'] as const) d.ed.toggle(k)
    d.type(' more')
    await d.same(['Selected', 'Typed more'])
  })

  test('a table style that says "not bold"', async () => {
    const tbl = `<w:tbl><w:tblPr><w:tblStyle w:val="Thin"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p('', run('cell'))}</w:tc></w:tr></w:tbl>`
    const d = await docx(tbl + p(''), { styles: STYLES + style('table', 'Thin', '<w:b w:val="0"/>') })
    d.select('0.0.0.0', 0, 4)
    d.ed.toggle('b')
    d.ed.toggle('b')
    await d.same(['cell', ''], 1)
  })

  test('a style whose look is changed here', async () => {
    const d = await docx(p('Normal', run('Text')) + p('', run('End')))
    const res = await d.client.call('docx.styleSet', 'Normal', { b: true })
    d.ed.styled(res)
    await d.settle()
    d.select('0', 0, 4)
    // (shown as before until the engine has answered, so the first of the two switches it on)
    d.ed.toggle('b')
    d.ed.toggle('b')
    await d.same(['Text', 'End<b>'], 1)
  })
})
