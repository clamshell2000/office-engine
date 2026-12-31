/** The caret in a link means the whole link, whatever is in it (#633); a field in a link that is taken off stays a field */
import { afterEach, describe, expect, test } from 'bun:test'
import type { RRun } from '../src/react/edit/rich'
import { bareDocx, wordPart } from './docx-builder'
import { clients, field, openBlob, p, parts, run } from './docx-holds'
import { problems } from './docx-valid'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const OLD = 'https://old.example/a'
const NEW = 'https://new.example/b'
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')
const PARTS = {
  files: { 'word/media/p.png': PNG, 'word/footnotes.xml': wordPart('footnotes', '<w:footnote w:id="2"><w:p><w:r><w:t>Note.</w:t></w:r></w:p></w:footnote>') },
  rels: `<Relationship Id="rIdF" Type="${R}/footnotes" Target="footnotes.xml"/><Relationship Id="rIdL" Type="${R}/hyperlink" Target="${OLD}" TargetMode="External"/><Relationship Id="rIdP" Type="${R}/image" Target="media/p.png"/>`,
  types: '<Default Extension="png" ContentType="image/png"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
}
const KINDS = {
  'w:hyperlink': (inside: string) => `<w:hyperlink r:id="rIdL">${inside}</w:hyperlink>`,
  field: (inside: string) => field(`HYPERLINK "${OLD}"`, inside),
}
const INSIDE = {
  'a footnote mark': '<w:r><w:footnoteReference w:id="2"/></w:r>',
  'a symbol': '<w:r><w:sym w:font="Wingdings" w:char="F0FE"/></w:r>',
  'an equation': '<m:oMath><m:r><m:t>x</m:t></m:r></m:oMath>',
  'a page number': field('PAGEREF _Toc1 \\h', run('7')),
  'a tab': '<w:r><w:tab/></w:r>',
  'a line break': '<w:r><w:br/></w:r>',
}
const line = (link: string) => p(run('See '), link, run(' now'))

async function open(body: string) {
  const d = await openBlob(await bareDocx(body, PARTS))
  /** the caret after `what`, and the link there given `url` (none: taken off); as the dialog does it: `asked` */
  const link = async (what: string, url: string | null, asked = false) => {
    const at = d.sel(d.text().indexOf(what) + what.length)
    d.ed.input.lastSel = at
    d.ed.input.sel = () => at
    await d.ed.setLink(url, at, asked ? d.ed.holdLink() : undefined)
    await d.settle()
  }
  const save = async () => {
    const blob = (await d.client.call('save')) as Blob
    const { body } = await parts(blob)
    expect(problems(`<w:body>${body}</w:body>`)).toEqual([])
    return { blob, body }
  }
  /** the text of each link of the saved file, opened again: `address: text` */
  const links = async () => {
    const e = await openBlob((await save()).blob)
    const out: string[] = []
    let last: string | undefined
    for (const r of e.para().runs as RRun[]) {
      if (r.t !== 'text') continue
      if (r.href) r.href === last ? (out[out.length - 1] += r.text) : out.push(`${r.href}: ${r.text}`)
      last = r.href
    }
    return out
  }
  return { ...d, link, save, links }
}

for (const [kind, linked] of Object.entries(KINDS))
  describe(`a link written as ${kind}`, () => {
    for (const [name, inside] of Object.entries(INSIDE)) {
      const body = line(linked(run('page ') + inside + run(' of it')))
      test(`with ${name} in it is taken off whole, the caret before or after that`, async () => {
        for (const at of ['pa', ' of']) {
          const d = await open(body)
          const [text, was] = [d.text().replace(/\ufffc/g, ''), (await d.save()).body]
          await d.link(at, null)
          const now = await d.save()
          expect(now.body).not.toMatch(/HYPERLINK|w:hyperlink|old\.example/)
          expect(d.text().replace(/\ufffc/g, '')).toBe(text)
          for (const tag of inside.match(/<w:(?:footnoteReference|sym|tab|br)\b|<m:oMath>|PAGEREF/g)!) expect(now.body).toContain(tag)
          expect(await d.links()).toEqual([])
          d.ed.undo()
          await d.settle()
          expect((await d.save()).body).toBe(was)
          d.ed.redo()
          await d.settle()
          expect((await d.save()).body).toBe(now.body)
        }
      })

      test(`with ${name} in it is one link to the new address`, async () => {
        for (const asked of [false, true]) {
          const d = await open(body)
          await d.link('pa', NEW, asked)
          const now = (await d.save()).body
          expect(now).not.toMatch(/HYPERLINK|rIdL/)
          expect(now.match(/<w:hyperlink /g)).toHaveLength(1)
          for (const tag of inside.match(/<w:(?:footnoteReference|sym|tab|br)\b|<m:oMath>|PAGEREF/g)!) expect(/<w:hyperlink [^]*<\/w:hyperlink>/.exec(now)![0]).toContain(tag)
        }
      })
    }

    test('in a tracked insertion: the link goes, the insertion stays', async () => {
      const d = await open(line(`<w:ins w:id="9" w:author="Ann">${linked(run('page ') + INSIDE['a symbol'] + run(' of it'))}</w:ins>`))
      await d.link('pa', null)
      const { body } = await d.save()
      expect(body).not.toMatch(/HYPERLINK|w:hyperlink|fldChar/)
      expect([...body.matchAll(/<w:ins [^>]*>([^]*?)<\/w:ins>/g)].map((m) => m[1].replace(/<[^>]*>/g, '')).join('')).toBe('page  of it')
    })

    test('a caret beside it is in none; at its last letter it is in it', async () => {
      const d = await open(line(linked(INSIDE['a symbol'] + run('page'))))
      await d.link('See ', null)
      expect(await d.links()).toEqual([`${OLD}: page`])
      await d.link(' n', null)
      expect(await d.links()).toEqual([`${OLD}: page`])
      await d.link('page', null)
      expect(await d.links()).toEqual([])
    })
  })

test('an entry of a table of contents of one line is taken off whole, the table stays', async () => {
  const d = await open(p(field('TOC \\o "1-3"', KINDS.field(run('Chapter') + INSIDE['a tab'] + INSIDE['a page number']))))
  await d.link('Chap', null)
  const { body } = await d.save()
  expect(body).not.toContain('HYPERLINK')
  expect(body).toMatch(/TOC [^]*<w:tab\/>[^]*PAGEREF/)
})

const PICTURE = `<w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"><wp:extent cx="500000" cy="300000"/><wp:docPr id="1" name="P"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="0" name="P"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip xmlns:r="${R}" r:embed="rIdP"/></pic:blipFill><pic:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
for (const [name, inside] of [['a picture', PICTURE], ...Object.entries(INSIDE)])
  test(`a field with nothing but ${name} in it is taken off and changed, the caret right after that`, async () => {
    for (const url of [null, NEW]) {
      const d = await open(line(KINDS.field(inside)))
      const was = (await d.save()).body
      // (the end mark of the field, then " now")
      const at = d.sel(d.end() - ' now'.length - 1)
      d.ed.input.lastSel = at
      d.ed.input.sel = () => at
      await d.ed.setLink(url, at, d.ed.holdLink())
      await d.settle()
      const now = (await d.save()).body
      expect(now).not.toMatch(/HYPERLINK|old\.example/)
      const tag = /<w:(?:footnoteReference|sym|tab|br|drawing)\b|<m:oMath>|PAGEREF/.exec(inside)![0]
      expect(url ? /<w:hyperlink [^]*<\/w:hyperlink>/.exec(now)![0] : now).toContain(tag)
      expect(now.match(/<w:hyperlink /g)?.length ?? 0).toBe(url ? 1 : 0)
      d.ed.undo()
      await d.settle()
      expect((await d.save()).body).toBe(was)
    }
  })

test('two fields side by side with one address are two links', async () => {
  const link = (text: string) => KINDS.field(run(text) + INSIDE['a tab'])
  const d = await open(line(link('one') + link('two')))
  await d.link('on', null)
  expect(await d.links()).toEqual([`${OLD}: two`])
  expect((await d.save()).body.match(/HYPERLINK/g)).toHaveLength(1)
})

test('a part of a field selected, with a tab in it: the whole link', async () => {
  const d = await open(line(KINDS.field(run('page ') + INSIDE['a tab'] + run('of it'))))
  const a = d.text().indexOf('page')
  await d.ed.setLink(null, d.sel(a, a + 2))
  await d.settle()
  expect(await d.links()).toEqual([])
})

describe('only the field that is the link goes', () => {
  const inner = field('PAGEREF _Toc1 \\h', run('7'))
  for (const [name, body, stays] of [
    ['a page number in it', line(KINDS.field(run('page ') + inner)), /PAGEREF/],
    ['nothing but a field in it', line(KINDS.field(inner)), /PAGEREF/],
    ['an entry of a table of contents of one line', p(field('TOC \\o "1-3"', KINDS.field(run('Chapter') + INSIDE['a tab'] + inner))), /TOC [^]*PAGEREF/],
    ['in the result of another field', line(field('IF 1 = 1', KINDS.field(run('page 7')))), /IF 1 = 1/],
  ] as const)
    for (const url of [null, NEW])
      test(`${name}: ${url ? 'a new address' : 'taken off'}`, async () => {
        const d = await open(body)
        const [was, marks] = [(await d.save()).body, (x: string) => x.match(/fldCharType="\w+"/g)!.length]
        await d.ed.setLink(url, d.sel(d.text().search(/[Cp7]/), d.text().indexOf('7') + 1))
        await d.settle()
        const now = (await d.save()).body
        expect(now).not.toContain('HYPERLINK')
        expect(now).toMatch(stays)
        expect(marks(now)).toBe(marks(was) - 3)
        expect(now.match(/<w:hyperlink /g)?.length ?? 0).toBe(url ? 1 : 0)
        d.ed.undo()
        await d.settle()
        expect((await d.save()).body).toBe(was)
      })
})
