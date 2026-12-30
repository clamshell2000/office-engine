/** Tracked paragraph marks and table rows of RTF: Accept all and Reject all give what Word would (#1159). */
import { afterEach, describe, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { rtfToDocx } from '../src/core/legacy/rtf'
import { load, textOf } from './docx-table-harness'

const docs: { close(): void }[] = []
afterEach(() => {
  for (const d of docs.splice(0)) d.close()
})

const rtf = (body: string) => String.raw`{\rtf1\ansi\deff0{\fonttbl{\f0 Arial;}}{\*\revtbl{Unknown;}{Ann;}{Bob;}}` + '\n' + body + '}'
const DTTM = '-1909263090'
const ins = String.raw`\revised\revauth1\revdttm${DTTM} `
const del = String.raw`\deleted\revauthdel2\revdttmdel${DTTM} `

async function open(body: string) {
  const d = await load(await rtfToDocx(Uint8Array.from(rtf(body), (c) => c.charCodeAt(0))))
  docs.push(d)
  return d
}
const lines = (blocks: Block[]) => blocks.map((b) => (b.t === 'p' ? textOf(b) : b.t === 'tbl' ? b.rows.map((r) => r.cells.map((c) => c.blocks.map(textOf).join('/')).join('|')).join(';') : b.t))

/** what is left after Accept all and after Reject all, saved and opened again; no mark is left */
async function decided(body: string) {
  const out: string[][] = []
  for (const accept of [true, false]) {
    const d = await open(body)
    await d.ed.reviewAll(accept)
    await d.settle()
    expect(await d.xml()).not.toMatch(/<w:(ins|del) /)
    const again = await d.reopen()
    docs.push(again)
    out.push(lines(again.blocks))
  }
  return { accepted: out[0], rejected: out[1] }
}

describe('paragraph marks', () => {
  test('a paragraph that was put in goes whole when rejected', async () => {
    const body = String.raw`\pard keep\par{${ins}new\par}end\par`
    expect((await (await open(body)).xml()).match(/<w:rPr><w:ins w:id="\d+" w:author="Ann" w:date="[^"]+"\/>/g)).toHaveLength(1)
    expect(await decided(body)).toEqual({ accepted: ['keep', 'new', 'end'], rejected: ['keep', 'end'] })
  })

  test('a mark that was taken out joins its paragraphs when accepted', async () => {
    expect(await decided(String.raw`\pard one{${del}\par} two\par end\par`)).toEqual({ accepted: ['one two', 'end'], rejected: ['one', ' two', 'end'] })
  })

  test('an empty paragraph that was put in, and one with the paragraph’s own look', async () => {
    expect(await decided(String.raw`\pard a\par{${ins}\par}\pard\qc{${ins}\b c\par}\pard d\par`)).toEqual({ accepted: ['a', '', 'c', 'd'], rejected: ['a', 'd'] })
  })

  test('the end of a section', async () => {
    const xml = await (await open(String.raw`\sectd\pard a{${del}\sect}\sectd\pard b\par`)).xml()
    expect(xml).toMatch(/<w:rPr><w:del [^>]*\/><\/w:rPr><w:sectPr>/)
  })

  test('what was put in and then taken out is in neither', async () => {
    const body = String.raw`\pard a {${ins}{${del}x}}b{${ins}${del}\par}c\par`
    expect(await decided(body)).toEqual({ accepted: ['a bc'], rejected: ['a bc'] })
    const xml = await (await open(body)).xml()
    expect(xml).toMatch(/<w:ins [^>]*><w:del [^>]*><w:r>/)
    expect(xml).toMatch(/<w:rPr><w:ins [^>]*\/><w:del [^>]*\/><\/w:rPr>/)
  })
})

describe('table rows', () => {
  const row = (cells: string[], mark = '') => String.raw`\trowd\cellx2000\cellx4000 ` + cells.map((c) => (mark ? `{${mark}${c}\\cell }` : `${c}\\cell `)).join('') + (mark ? `{${mark}\\row}` : '\\row')
  const table = (...rows: string[]) => String.raw`\pard\intbl ` + rows.join('') + String.raw`\pard after\par`

  test('a row that was put in and one that was taken out', async () => {
    const body = table(row(['a', 'b']), row(['new', 'row'], ins), row(['old', 'row'], del))
    expect((await (await open(body)).xml()).match(/<w:trPr><w:(ins|del) /g)).toEqual(['<w:trPr><w:ins ', '<w:trPr><w:del '])
    expect(await decided(body)).toEqual({ accepted: ['a|b;new|row', 'after'], rejected: ['a|b;old|row', 'after'] })
  })
})

describe('a row whose end alone says it is tracked', () => {
  test('rejecting does not take away a cell that is not', async () => {
    const body = String.raw`\pard\intbl \trowd\cellx2000\cellx4000 a\cell ${ins}b\cell\row\pard after\par`
    expect((await (await open(body)).xml())).not.toContain('<w:trPr><w:ins ')
    expect((await decided(body)).rejected[0]).toStartWith('a|')
  })

  test('the same of a row taken out', async () => {
    const body = String.raw`\pard\intbl \trowd\cellx2000\cellx4000 a\cell ${del}b\cell\row\pard after\par`
    expect((await decided(body)).accepted[0]).toStartWith('a|')
  })
})
