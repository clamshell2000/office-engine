/** What an edit saves is a file Word opens without a question: tracked changes and content controls (#1213 #1214 #1258 #1259 #1333 #1386). */
import { afterEach, describe, expect, test } from 'bun:test'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import type { RRun, Sel } from '../src/react/edit/rich'
import { bareDocx, wordPart, type DocxParts } from './docx-builder'
import { PNG } from './docx-tracks-only'
import { assertPackageClosed, unzipBlob } from './package-closed'
import { problems } from './docx-valid'
import { closeAll, type Doc, open, zipOf } from './odt-check'

afterEach(closeAll)

const r = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`
const P = (x: string) => `<w:p>${x}</w:p>`
const BY = 'w:author="Ann" w:date="2026-11-01T10:00:00Z"'
const load = async (body: string, parts?: DocxParts) => open(await bareDocx(body, parts), {}, 'test.docx')
/** the body as it is saved, checked */
async function saved(d: Doc): Promise<string> {
  await d.settle()
  const xml = await (await zipOf(await d.client.call('save'))).text('word/document.xml')
  const body = xml.replace(/^[^]*<w:body>|<w:sectPr[^]*$/g, '')
  expect(problems(body)).toEqual([])
  return body.replace(/ xml:space="preserve"| w:(id|author|date)="[^"]*"| w16du:dateUtc="[^"]*"/g, '')
}

describe('the parts of a content control keep the order of the schema (#1386)', () => {
  test('the properties of its end mark stay before its content', async () => {
    const d = await load(P(`<w:sdt><w:sdtPr><w:id w:val="1"/></w:sdtPr><w:sdtEndPr/><w:sdtContent>${r('a')}</w:sdtContent></w:sdt>`))
    opInsert(d.ed, d.select('a', 1), 'b')
    expect(await saved(d)).toContain('</w:sdtPr><w:sdtEndPr/><w:sdtContent><w:r><w:t>ab</w:t></w:r></w:sdtContent></w:sdt>')
  })
})

describe('where moved text was, its text stays w:t (#1259)', () => {
  const moved = () => load(P(`<w:moveFrom w:id="5" ${BY}>${r('moved away')}</w:moveFrom>`) + P(`<w:moveTo w:id="6" ${BY}>${r('moved away')}</w:moveTo>`))
  test('typed in', async () => {
    const d = await moved()
    opInsert(d.ed, d.select('moved', 2), 'x')
    const body = await saved(d)
    expect(body).not.toContain('delText')
    expect(body).toContain('<w:moveFrom><w:r><w:t>mo</w:t></w:r></w:moveFrom>')
  })
  test('formatted', async () => {
    const d = await moved()
    d.select('moved')
    d.ed.toggle('i')
    const body = await saved(d)
    expect(body).not.toContain('delText')
    expect(body).toMatch(/<w:moveFrom><w:r><w:rPr><w:i\/>.*?<w:t>moved away<\/w:t>/)
  })
  test('the instruction of a field there stays w:instrText, and what is deleted there says so', async () => {
    const chr = (t: string) => `<w:r><w:fldChar w:fldCharType="${t}"/></w:r>`
    const field = `${chr('begin')}<w:r><w:instrText xml:space="preserve"> DATE </w:instrText></w:r>${chr('separate')}${r('2026')}${chr('end')}`
    const d = await load(P(`<w:moveFrom w:id="5" ${BY}>${r('on ')}${field}</w:moveFrom><w:del w:id="7" ${BY}><w:r><w:delText>gone</w:delText></w:r></w:del>${r(' here')}`))
    d.select('on', 1)
    opInsert(d.ed, d.ed.input.lastSel!, 'x')
    const body = await saved(d)
    expect(body).toContain('<w:instrText> DATE </w:instrText>')
    expect(body).toContain('<w:delText>gone</w:delText>')
  })
})

/** the body as saved, not looked at */
async function saved_(d: Doc) {
  await d.settle()
  const zip = await zipOf(await d.client.call('save'))
  return /<w:body>([^]*)<\/w:body>/.exec(await zip.text('word/document.xml'))![1]
}
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const notePart = (kind: 'footnote' | 'endnote', text: string) =>
  wordPart(`${kind}s`, `<w:${kind} w:type="separator" w:id="-1">${P('<w:r><w:separator/></w:r>')}</w:${kind}><w:${kind} w:id="1">${P(`<w:r><w:${kind}Ref/></w:r>` + r(text))}</w:${kind}>`)
const NOTES: DocxParts = {
  files: { 'word/footnotes.xml': notePart('footnote', 'Foot.'), 'word/endnotes.xml': notePart('endnote', 'End.') },
  rels: `<Relationship Id="rIdF" Type="${REL}/footnotes" Target="footnotes.xml"/><Relationship Id="rIdE" Type="${REL}/endnotes" Target="endnotes.xml"/>`,
  types: ['footnotes', 'endnotes'].map((k) => `<Override PartName="/word/${k}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${k}+xml"/>`).join(''),
}
const chr = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
const OBJECTS: Record<string, string> = {
  'two notes': '<w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r>',
  'an equation': '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x+1</m:t></m:r></m:oMath>',
  'a reference field': `${chr('begin')}<w:r><w:instrText xml:space="preserve"> REF x </w:instrText></w:r>${chr('separate')}${r('one')}${chr('end')}`,
}

describe('notes, pictures, equations and fields are tracked as text is (#1258)', () => {
  for (const [name, object] of Object.entries(OBJECTS)) {
    const make = async () => {
      const d = await load(P(r('This sentence has ') + object + r(' in it.')) + P(r('Next.')), NOTES)
      d.ed.setTracking(true)
      return d
    }
    test(`${name}: deleted, they are struck out, and Reject all brings them back`, async () => {
      const d = await make()
      const was = await saved(d)
      d.select('This')
      opInsert(d.ed, d.ed.input.lastSel!, '')
      const struck = await saved(d)
      // (all of it is in the deletion)
      expect(struck.split('<w:p>')[1].replace(/<w:del>.*?<\/w:del>/g, '')).not.toMatch(/footnoteReference|oMath|fldChar|<w:t>/)
      d.ed.review(false, true)
      expect(await saved(d)).toBe(was)
    })
    test(`${name}: deleted and accepted, they are gone`, async () => {
      const d = await make()
      d.select('This')
      opInsert(d.ed, d.ed.input.lastSel!, '')
      d.ed.review(true, true)
      expect(await saved(d)).not.toMatch(/footnoteReference|endnoteReference|oMath|fldChar/)
    })
  }

  test('the text of a note struck out stays in the file', async () => {
    const d = await load(P(r('a') + OBJECTS['two notes']), NOTES)
    d.ed.setTracking(true)
    d.select('a')
    opInsert(d.ed, d.ed.input.lastSel!, '')
    await d.settle()
    const zip = await zipOf(await d.client.call('save'))
    expect(await zip.text('word/footnotes.xml')).toContain('Foot.')
    expect(await zip.text('word/endnotes.xml')).toContain('End.')
  })

  const picture = async (d: Doc, at: number) => {
    const added = await d.client.call('docx.image', PNG.slice().buffer, 'png')
    const sel = d.select('Text', at)
    opInsertRuns(d.ed, sel, [[{ t: 'img', target: added.path, rid: added.rid, w: 20, h: 20 } as RRun]], { label: 'image' })
  }
  test('a picture put in is marked as inserted, and Reject all takes it out', async () => {
    const d = await load(P(r('Text')))
    d.ed.setTracking(true)
    await picture(d, 4)
    expect(await saved(d)).toMatch(/<w:ins><w:r><w:drawing>/)
    d.ed.review(false, true)
    expect(await saved(d)).not.toContain('drawing')
  })
  test('a picture one put in and deletes again goes at once', async () => {
    const d = await load(P(r('Text')))
    d.ed.setTracking(true)
    await picture(d, 4)
    opBackspace(d.ed, d.select('Text', 5))
    expect(await saved(d)).not.toMatch(/drawing|w:del|w:ins/)
  })
})

const CT = 'application/vnd.openxmlformats-officedocument.'
const NS = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram"'
const inline = (id: number, data: string) => `<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="${id}" name="o${id}"/><a:graphic><a:graphicData uri="x">${data}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
const vml = (inner: string) => `<w:r><w:object><v:shape id="_x0000_i1025" style="width:20pt;height:20pt"/>${inner}</w:object></w:r>`
/** what has parts of its own, by the paragraph that holds it */
const FRAMES: Record<string, string> = {
  chart: inline(1, `<c:chart ${NS} r:id="rIdChart"/>`),
  smartart: inline(2, `<dgm:relIds ${NS} r:dm="rIdDm" r:lo="rIdLo" r:qs="rIdQs" r:cs="rIdCs"/>`),
  object: vml('<o:OLEObject xmlns:o="urn:schemas-microsoft-com:office:office" Type="Embed" ProgID="Excel.Sheet.12" ShapeID="_x0000_i1025" DrawAspect="Content" ObjectID="_1" r:id="rIdOle"/>'),
  control: vml('<w:control r:id="rIdControl" w:name="CheckBox1" w:shapeid="_x0000_i1025"/>'),
  ink: '<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><mc:Choice Requires="w14"><w14:contentPart r:id="rIdInk"/></mc:Choice><mc:Fallback><w:t>ink</w:t></mc:Fallback></mc:AlternateContent></w:r>',
}
const PARTS: [id: string, type: string, path: string, ct: string, body: string, rels?: string][] = [
  ['rIdChart', `${REL}/chart`, 'charts/chart1.xml', `${CT}drawingml.chart+xml`, `<c:chartSpace ${NS}/>`, `<Relationship Id="rId1" Type="${REL}/package" Target="../embeddings/book1.xlsx"/>`],
  ['rIdDm', `${REL}/diagramData`, 'diagrams/data1.xml', `${CT}drawingml.diagramData+xml`, `<dgm:dataModel ${NS}><dgm:extLst><a:ext xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><dsp:dataModelExt xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram" relId="rIdDrawing"/></a:ext></dgm:extLst></dgm:dataModel>`],
  ['rIdDrawing', 'http://schemas.microsoft.com/office/2007/relationships/diagramDrawing', 'diagrams/drawing1.xml', 'application/vnd.ms-office.drawingml.diagramDrawing+xml', '<dsp:drawing xmlns:dsp="http://schemas.microsoft.com/office/drawing/2008/diagram"/>'],
  ['rIdLo', `${REL}/diagramLayout`, 'diagrams/layout1.xml', `${CT}drawingml.diagramLayout+xml`, `<dgm:layoutDef ${NS}/>`],
  ['rIdQs', `${REL}/diagramQuickStyle`, 'diagrams/quickStyle1.xml', `${CT}drawingml.diagramStyle+xml`, `<dgm:styleDef ${NS}/>`],
  ['rIdCs', `${REL}/diagramColors`, 'diagrams/colors1.xml', `${CT}drawingml.diagramColors+xml`, `<dgm:colorsDef ${NS}/>`],
  ['rIdOle', `${REL}/package`, 'embeddings/book2.xlsx', `${CT}spreadsheetml.sheet`, 'bytes'],
  ['rIdControl', `${REL}/control`, 'activeX/activeX1.xml', 'application/vnd.ms-office.activeX+xml', '<ax:ocx xmlns:ax="http://schemas.microsoft.com/office/2006/activeX"/>'],
  ['rIdInk', `${REL}/customXml`, 'ink/ink1.xml', 'application/inkml+xml', '<inkml:ink xmlns:inkml="http://www.w3.org/2003/InkML"/>'],
]
const framed = (name: string) =>
  load(P(r('before ') + FRAMES[name] + r(' after')) + P(r('The paragraph after.')), {
    files: Object.fromEntries([
      ...PARTS.map(([, , path, , body]) => [`word/${path}`, body]),
      ['word/charts/_rels/chart1.xml.rels', `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${PARTS[0][5]}</Relationships>`],
      ['word/embeddings/book1.xlsx', 'bytes'],
    ]),
    rels: PARTS.map(([id, type, path]) => `<Relationship Id="${id}" Type="${type}" Target="${path}"/>`).join(''),
    types: '<Default Extension="xlsx" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"/>' + PARTS.map(([, , path, ct]) => `<Override PartName="/word/${path}" ContentType="${ct}"/>`).join(''),
  })
const clip = () => {
  const data = new Map<string, string>()
  return { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
}
/** cuts the whole first paragraph and pastes it at the end of the second (`times` times) */
async function move(d: Doc, times = 1) {
  const dt = clip()
  d.select('before')
  d.ed.copy(d.ed.input.lastSel!, dt, true)
  await d.settle()
  for (let i = 0; i < times; i++) {
    d.select('The paragraph after.', 20)
    d.ed.pasteRich(d.ed.input.lastSel!, dt)
    await d.settle()
  }
}
const bytes = async (d: Doc) => {
  await d.settle()
  const blob = await d.client.call('save')
  await assertPackageClosed(blob)
  return unzipBlob(blob)
}
const named = (body: string) => [...body.matchAll(/(?:<c:chart [^>]*r:id|r:dm|r:lo|r:qs|r:cs|OLEObject [^>]*r:id|control r:id|contentPart r:id)="([^"]+)"/g)].map((m) => m[1])

describe('a part that one frame has for itself is named by one frame (#1213)', () => {
  for (const name of Object.keys(FRAMES)) {
    test(`${name}: cut and pasted while changes are tracked, the pasted frame has parts of its own`, async () => {
      const d = await framed(name)
      d.ed.setTracking(true)
      await move(d)
      const body = await saved(d)
      expect(body).toContain('<w:del>')
      const ids = named(body)
      expect(ids.length).toBeGreaterThan(0)
      expect(new Set(ids).size).toBe(ids.length)
      const parts = await bytes(d)
      expect(await bytes(d)).toEqual(parts)
    })
    for (const accept of [true, false])
      test(`${name}: ${accept ? 'accepted' : 'rejected'}, one frame is left and the file's parts with it`, async () => {
        const d = await framed(name)
        const was = named(await saved(d))
        d.ed.setTracking(true)
        await move(d)
        d.ed.review(accept, true)
        expect(named(await saved(d))).toEqual(was)
        expect(Object.keys(await bytes(d)).filter((p) => /[2-9]\.(xml|xlsx)$/.test(p) && !/book2/.test(p))).toEqual([])
      })
  }
  test('Undo of the paste and of the cut gives the file its parts back, and a paste after Undo has them again', async () => {
    const d = await framed('chart')
    const before = await bytes(d)
    d.ed.setTracking(true)
    await move(d)
    const moved = await bytes(d)
    d.ed.undo()
    d.ed.undo()
    await d.settle()
    expect(await bytes(d)).toEqual(before)
    await move(d)
    expect(await bytes(d)).toEqual(moved)
  })
  test('a second paste leaves it out', async () => {
    const d = await framed('chart')
    d.ed.setTracking(true)
    await move(d, 2)
    expect(named(await saved(d))).toHaveLength(2)
  })
  test('the copy of a chart has its workbook, and that of a diagram its drawing', async () => {
    const d = await framed('chart')
    d.ed.setTracking(true)
    await move(d)
    const parts = await bytes(d)
    expect(Object.keys(parts)).toEqual(expect.arrayContaining(['word/charts/chart2.xml', 'word/charts/_rels/chart2.xml.rels', 'word/embeddings/book3.xlsx']))
    const e = await framed('smartart')
    e.ed.setTracking(true)
    await move(e)
    const own = await bytes(e)
    const data = new TextDecoder().decode(own['word/diagrams/data2.xml'])
    expect(data).not.toContain('relId="rIdDrawing"')
    expect(own['word/diagrams/drawing2.xml']).toBeDefined()
    expect(new TextDecoder().decode(own['word/_rels/document.xml.rels'])).toContain(`Id="${/relId="([^"]+)"/.exec(data)![1]}"`)
  })
})

const sdt = (alias: string, inner: string, kind = '') => `<w:sdt><w:sdtPr><w:alias w:val="${alias}"/>${kind}</w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`
const MINUTES = P(r('Agenda:')) + sdt('Agenda', P(r('Approve the plan.')) + P(r('Choose a date.'))) + P(r('Decision:')) + sdt('Decision', P(r('The plan is approved.'))) + P(r('End.'))
/** what each control of `body` holds, by its alias, and the text of all of it */
const controlled = (body: string) => Object.fromEntries([...body.matchAll(/<w:sdt>.*?<w:alias w:val="([^"]+)".*?<w:sdtContent>(.*?)<\/w:sdtContent>/g)].map((m) => [m[1], m[2].split('</w:p>').map((p) => [...p.matchAll(/<w:(?:t|delText)>([^<]*)/g)].map((t) => t[1]).join('')).filter(Boolean)]))
const forward = (d: Doc, text: string) => opDeleteForward(d.ed, d.select(text, text.length))
const back = (d: Doc, text: string) => opBackspace(d.ed, d.select(text, 0))
const KEPT = { Agenda: ['Approve the plan.', 'Choose a date.'], Decision: ['The plan is approved.'] }

describe('an edit over the edge of a content control leaves the text in it (#1333)', () => {
  for (const tracked of [false, true]) {
    const how = tracked ? ', tracked and accepted' : ''
    const run = async (edit: (d: Doc) => void, body = MINUTES) => {
      const d = await load(body)
      if (tracked) d.ed.setTracking(true)
      edit(d)
      await d.settle()
      if (tracked) {
        await saved(d)
        d.ed.review(true, true)
      }
      return saved(d)
    }
    test(`Delete before a control of several paragraphs does nothing${how}`, async () => {
      expect(controlled(await run((d) => forward(d, 'Agenda:')))).toEqual(KEPT)
    })
    test(`Delete before a control of one paragraph joins the lines, the control around its own text${how}`, async () => {
      const body = await run((d) => forward(d, 'Decision:'))
      expect(controlled(body).Agenda).toEqual(KEPT.Agenda)
      expect(body).toMatch(/Decision:<\/w:t><\/w:r><w:sdt>.*The plan is approved\..*<\/w:sdt><\/w:p>/)
    })
    test(`Backspace at the start of the paragraph after a control does not pull it in${how}`, async () => {
      expect(controlled(await run((d) => back(d, 'Decision:')))).toEqual(KEPT)
    })
    test(`Backspace at the start of a control of several paragraphs, and Delete at its end, do nothing${how}`, async () => {
      const body = await run((d) => {
        back(d, 'Approve')
        forward(d, 'Choose a date.')
      })
      expect(controlled(body)).toEqual(KEPT)
    })
    test(`a selection over both edges leaves what is not covered where it was${how}`, async () => {
      const body = await run((d) => {
        d.select('Agenda:')
        const a = { pa: d.at('Choose'), o: 7 }
        opDelete(d.ed, (d.ed.input.lastSel = { a, f: { pa: d.at('The plan'), o: 4 } }))
      })
      expect(controlled(body)).toEqual({ Agenda: ['Approve the plan.', 'Choose '], Decision: ['plan is approved.'] })
      expect(body).not.toContain('Decision:')
    })
    test(`a control covered whole goes${how}`, async () => {
      const body = await run((d) => {
        opDelete(d.ed, (d.ed.input.lastSel = { a: { pa: d.at('Agenda:'), o: 7 }, f: { pa: d.at('End.'), o: 3 } }))
      })
      expect(controlled(body)).toEqual({})
    })
  }
  test('the empty line before a control goes', async () => {
    const d = await load(P(r('a')) + '<w:p/>' + sdt('Name', P(r('Ann'))))
    opDeleteForward(d.ed, (d.ed.input.lastSel = { a: { pa: '1', o: 0 }, f: { pa: '1', o: 0 } }))
    const body = await saved(d)
    expect(body).not.toContain('<w:p/>')
    expect(controlled(body)).toEqual({ Name: ['Ann'] })
  })
  test('typing over a selection that crosses the edge', async () => {
    const d = await load(MINUTES)
    opInsert(d.ed, (d.ed.input.lastSel = { a: { pa: d.at('Choose'), o: 7 }, f: { pa: d.at('Decision:'), o: 3 } }), 'the day')
    expect(controlled(await saved(d)).Agenda).toEqual(['Approve the plan.', 'Choose the day'])
  })
  test('nested controls, controls in a cell and around a table', async () => {
    const cell = (x: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${x}</w:tc>`
    const table = (x: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(x)}</w:tr></w:tbl>`
    const d = await load(table(P(r('Name:')) + sdt('Cell', P(r('Ann'))) + P(r('x'))) + sdt('Around', table(P(r('one')) + P(r('two')))) + sdt('Outer', P(r('first')) + sdt('Inner', P(r('second')) + P(r('third')))) + P(r('End.')))
    back(d, 'x')
    forward(d, 'first')
    back(d, 'End.')
    await d.settle()
    expect(controlled(await saved(d)).Cell).toEqual(['Ann'])
    forward(d, 'Name:')
    const body = await saved(d)
    expect(body).toMatch(/Name:<\/w:t><\/w:r><w:sdt>/)
    expect(body).toContain('<w:alias w:val="Inner"/>')
    expect(body).toContain('third</w:t></w:r></w:p></w:sdtContent></w:sdt></w:sdtContent></w:sdt><w:p>')
  })

  // what a second look at this found: each was right before it
  test('a line with a note, an equation or a field joined over the edge with changes tracked: Reject all gives the file back', async () => {
    for (const [name, object] of Object.entries(OBJECTS)) {
      const d = await load(P(r('before')) + sdt('Held', P(r('in ') + object)) + P(r('after')), NOTES)
      d.ed.setTracking(true)
      const was = await saved(d)
      for (const edit of [() => back(d, 'after'), () => forward(d, 'before')]) {
        edit()
        const objects = (x: string) => x.match(/<w:(?:footnote|endnote)Reference|<m:oMath>|<w:instrText/g)?.length
        expect([name, objects(await saved(d))]).toEqual([name, objects(was)])
        d.ed.review(false, true)
        expect([name, await saved(d)]).toEqual([name, was])
      }
    }
  })
  test('typed, Enter or two lines put in over a selection that crosses the edge: one Undo', async () => {
    const edits: ((d: Doc, sel: Sel) => void)[] = [
      (d, sel) => opInsert(d.ed, sel, 'X'),
      (d, sel) => opEnter(d.ed, sel),
      (d, sel) => opInsertRuns(d.ed, sel, [[{ t: 'text', text: 'X', s: {} }], [{ t: 'text', text: 'Y', s: {} }]]),
    ]
    for (const tracked of [false, true])
      for (const edit of edits) {
        const d = await load(P(r('head')) + sdt('Held', P(r('One'))) + P(r('Two')))
        const was = await saved(d)
        d.ed.setTracking(tracked)
        edit(d, (d.ed.input.lastSel = { a: { pa: d.at('One'), o: 1 }, f: { pa: d.at('Two'), o: 1 } }))
        expect(await saved(d)).not.toBe(was)
        d.ed.undo()
        expect(await saved(d)).toBe(was)
      }
  })
  test('from right behind a page break in a control to outside it: what is before the break stays before what is left', async () => {
    const d = await load(sdt('Held', P(`${r('ab')}<w:r><w:br w:type="page"/></w:r>${r('cd')}`)) + P(r('efgh')))
    opDelete(d.ed, (d.ed.input.lastSel = { a: { pa: d.at('cd'), o: 0 }, f: { pa: d.at('efgh'), o: 3 } }))
    const body = await saved(d)
    expect(controlled(body).Held.join('')).toBe('ab')
    expect(body.replace(/<w:br w:type="page"\/>/g, '|').replace(/<[^>]*>/g, '')).toBe('ab|h')
  })
  test('a control that holds another one and nothing else stays around it', async () => {
    const d = await load(P(r('x')) + sdt('Outer', sdt('Inner', P(r('One')))) + P(r('Two')))
    back(d, 'Two')
    const body = await saved(d)
    expect(body).toContain('<w:alias w:val="Outer"/>')
    expect(body).toContain('<w:alias w:val="Inner"/>')
  })
  test('a bookmark that begins in a line deleted whole begins at what is left', async () => {
    const d = await load(P(r('keep')) + P(`<w:bookmarkStart w:id="1" w:name="b"/>${r('abc')}`) + sdt('Held', P(`${r('def')}<w:bookmarkEnd w:id="1"/>${r('ghi')}`) + P(r('z'))))
    opDelete(d.ed, (d.ed.input.lastSel = { a: { pa: d.at('abc'), o: 0 }, f: { pa: d.at('def'), o: 2 } }))
    expect(await saved(d)).toMatch(/<w:bookmarkStart w:name="b"\/>.*f<\/w:t><\/w:r><w:bookmarkEnd\/>/)
  })
})

const kinds: Record<string, string> = {
  text: '<w:text/>',
  list: '<w:dropDownList><w:listItem w:displayText="Red" w:value="r"/></w:dropDownList>',
  combo: '<w:comboBox><w:listItem w:displayText="Red" w:value="r"/></w:comboBox>',
  date: '<w:date w:fullDate="2026-05-01T00:00:00Z"><w:dateFormat w:val="d.M.yyyy"/></w:date>',
}
const reason = (kind: string) => P(r('Reason:')) + sdt('Reason', P(r('Family visit')), kind) + P(r('End.'))
/** the properties of the control, and the paragraphs in it */
const control = (body: string) => /<w:sdtPr>(.*?)<\/w:sdtPr><w:sdtContent>(.*?)<\/w:sdtContent>/.exec(body)!.slice(1)
const end = (d: Doc) => d.select('Family', 'Family visit'.length)

describe('a control holds what its kind may (#1214)', () => {
  test('Enter in a control of plain text is a line break', async () => {
    const d = await load(reason(kinds.text))
    opEnter(d.ed, end(d))
    opInsert(d.ed, d.ed.pendingSel ?? d.ed.input.lastSel!, 'and a check-up')
    const [pr, inner] = control(await saved(d))
    expect(pr).toContain('<w:text/>')
    expect(inner.match(/<\/w:p>/g)).toHaveLength(1)
    expect(inner).toContain('<w:br/>')
  })
  for (const name of ['list', 'combo', 'date'])
    test(`Enter in a ${name} makes it a rich text control`, async () => {
      const d = await load(reason(kinds[name]))
      opEnter(d.ed, end(d))
      const [pr, inner] = control(await saved(d))
      expect(pr).not.toMatch(/dropDownList|comboBox|date/)
      expect(inner.match(/<\/w:p>|<w:p\/>/g)).toHaveLength(2)
      d.ed.undo()
      expect(control(await saved(d))[0]).toContain(kinds[name].slice(0, 8))
    })
  const PUT: Record<string, (d: Doc) => unknown> = {
    'two pasted lines': (d) => opInsert(d.ed, end(d), 'one\ntwo'),
    'a picture': (d) => d.ed.insertImages([new File([PNG], 'p.png', { type: 'image/png' })], end(d)),
    'a link': (d) => d.ed.setLink('https://example.com', end(d) && d.select('Family', 0, 6)),
    'a comment': (d) => {
      const range = d.ed.commentRange(d.select('Family', 0, 6))!
      void d.client.call('comments.set', 'A0000001', { id: 'A0000001', author: { name: 'Ann' }, time: '2026-12-01T10:00:00Z', text: 'why?' })
      return d.ed.markComment('A0000001', range)
    },
    'a table': (d) => (end(d), d.ed.insertTable(1, 1)),
  }
  for (const [name, put] of Object.entries(PUT))
    test(`${name} put into a control of plain text makes it a rich text one`, async () => {
      const d = await load(reason(kinds.text))
      await put(d)
      await d.settle()
      const body = await saved(d)
      expect(/<w:sdtPr>(.*?)<\/w:sdtPr>/.exec(body)![1]).toBe('<w:alias w:val="Reason"/>')
    })
  test('a control the file has with more than its kind may keeps its kind, and so does one whose text alone changed', async () => {
    const d = await load(sdt('Two', P(r('a')) + P(r('b')), kinds.text) + reason(kinds.text))
    opInsert(d.ed, d.select('a', 1), '!')
    opInsert(d.ed, end(d), ' now')
    const body = await saved_(d)
    expect(body.match(/<w:text\/>/g)).toHaveLength(2)
  })
})
