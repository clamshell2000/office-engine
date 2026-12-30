/** A bookmark stays around its text: where a paragraph is cut in two, and where a deleted row held one end of it (#1261) */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { BlobSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import type { Paragraph } from '../src/core/docx/types'
import { DocxEditor, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opEnter, opInsert, opInsertRuns } from '../src/react/edit/input'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx } from './docx-builder'

const clients: DocumentClient[] = []
afterEach(() => clients.splice(0).forEach((c) => c.destroy()))

/** the text each bookmark of `xml` is around, `/` for the end of a paragraph; one end alone, or a second one, is an error */
function marks(xml: string): Record<string, string> {
  const out: Record<string, string> = {}
  const open = new Map<string, string>()
  for (const [tag, , id, name] of xml.matchAll(/<w:bookmark(Start|End) w:id="(\d+)"(?: w:name="([^"]*)")?\/>/g)) {
    if (name !== undefined) {
      if (name in out || [...open.values()].includes(name)) throw new Error(`${name} is there twice`)
      open.set(id, name)
      continue
    }
    const of = open.get(id)
    if (of === undefined) throw new Error(`an end without a start: ${tag}`)
    open.delete(id)
    const from = xml.indexOf(`<w:bookmarkStart w:id="${id}"`)
    out[of] = [...xml.slice(from, xml.indexOf(tag, from)).matchAll(/<w:t(?: [^>]*)?>([^<]*)|<\/w:p>/g)].map((m) => m[1] ?? '/').join('')
  }
  if (open.size) throw new Error(`a start without an end: ${[...open.values()]}`)
  return out
}

async function load(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (b) => st.blocks.push(...b))
  await client.call('docx.start')
  const ed = new DocxEditor(client, st, () => {})
  ed.input.sel = () => ed.input.lastSel
  ed.input.readSel = () => null
  const settle = async () => {
    // (a paste begins once its headings are there)
    await Bun.sleep(1)
    while (ed.busy) await Bun.sleep(1)
  }
  const file = async () => (await settle(), client.call('save'))
  return { client, st, ed, settle, file, marks: async () => marks(await (await ZipArchive.open(new BlobSource(await file()))).text('word/document.xml')) }
}
type Doc = Awaited<ReturnType<typeof load>>
type Act = (d: Doc) => void

const at = (d: Doc, pa: string, a: number, end = pa, b = a): Sel => (d.ed.input.lastSel = { a: { pa, o: a }, f: { pa: end, o: b } })
const enter = (pa: string, o: number): Act => (d) => opEnter(d.ed, at(d, pa, o))
const back = (pa: string): Act => (d) => opBackspace(d.ed, at(d, pa, 0))
const type = (pa: string, o: number, text: string, to = o): Act => (d) => opInsert(d.ed, at(d, pa, o, pa, to), text)
const cut = (pa: string, o: number, end: string, to: number): Act => (d) => opDelete(d.ed, at(d, pa, o, end, to))
const lines = (pa: string, o: number): Act => (d) => opInsertRuns(d.ed, at(d, pa, o), ['a', 'b', 'c'].map((text) => [{ t: 'text', text, s: {} }]))
const op = (kind: 'delRow' | 'delTable', pa: string): Act => (d) => (at(d, pa, 0), d.ed.tableOp(kind))
const paste = (pa: string, o: number, html: string): Act => (d) => void d.ed.pasteRich(at(d, pa, o), { types: ['text/html'], files: [], items: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)

const BOLD = '<w:rPr><w:b/></w:rPr>'
const r = (text: string, pr = '') => `<w:r>${pr}<w:t xml:space="preserve">${text}</w:t></w:r>`
const S = (name = 'x', id = 1) => `<w:bookmarkStart w:id="${id}" w:name="${name}"/>`
const E = (id = 1) => `<w:bookmarkEnd w:id="${id}"/>`
const p = (inner: string) => `<w:p>${inner}</w:p>`
const PAGE = '<w:r><w:br w:type="page"/></w:r>'
const table = (...rows: string[]) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>${rows.map((x) => `<w:tr><w:tc><w:tcPr/>${x}</w:tc></w:tr>`).join('')}</w:tbl>`

const HEAD = p(S() + r('Safety rules') + E())
const SEE = p(r('see ') + S() + r('rules', BOLD) + E() + r(' now'))
const TWO = p(S('a', 1) + r('one ') + E(1) + r('mid ', BOLD) + S('b', 2) + r('two') + E(2))
const OVER = p(r('a ') + S() + r('bc')) + p(r('de') + E() + r(' f'))

/** the last: what is done where changes are tracked, a deleted row is still there then */
type Case = [string, string, Act[], Record<string, string>, Act[]?]
const SPLIT: Case[] = [
  ['Enter before a heading', HEAD, [enter('0', 0)], { x: 'Safety rules' }],
  ['three times', HEAD, [enter('0', 0), enter('1', 0), enter('0', 0)], { x: 'Safety rules' }],
  ['and Backspace', HEAD, [enter('0', 0), back('1')], { x: 'Safety rules' }],
  ['Enter before the text of a bookmark, inside a paragraph', SEE, [enter('0', 4)], { x: 'rules' }],
  ['Enter in the text of a bookmark', SEE, [enter('0', 6)], { x: 'ru/les' }],
  ['twice, and one taken back', SEE, [enter('0', 5), enter('1', 2), back('1')], { x: 'rul/es' }],
  ['Enter right behind it', SEE, [enter('0', 9)], { x: 'rules' }],
  ['Enter after it', SEE, [enter('0', 10)], { x: 'rules' }],
  ['Enter between two', TWO, [enter('0', 5)], { a: 'one ', b: 'two' }],
  ['Enter after text typed at its start', HEAD, [type('0', 0, 'My '), enter('0', 3)], { x: 'My /Safety rules' }],
  ['Enter before one whose text is gone', SEE, [cut('0', 4, '0', 9), enter('0', 2)], { x: '' }],
  ['Enter in an empty paragraph', p(S() + E()), [enter('0', 0)], { x: '' }],
  ['Enter before one of no text', p(r('ab') + S() + E() + r('cd', BOLD)), [enter('0', 2)], { x: '' }],
  ['a bookmark over two paragraphs: Enter in the first', OVER, [enter('0', 3)], { x: 'b/c/de' }],
  ['its text in the first deleted', OVER, [cut('0', 2, '0', 4)], { x: '/de' }],
  ['a part of it deleted', OVER, [cut('0', 1, '0', 3)], { x: 'c/de' }],
  ['its text in the first replaced', OVER, [type('0', 2, 'Q', 4)], { x: 'Q/de' }],
  ['all of the first paragraph deleted', OVER, [cut('0', 0, '0', 4)], { x: '/de' }],
  ['Enter after its end in the second', OVER, [enter('1', 3)], { x: 'bc/de' }],
  ['one in another', p(S('o', 1) + r('one ') + S('i', 2) + r('two', BOLD) + E(2) + r(' three') + E(1)), [enter('0', 4)], { o: 'one /two three', i: 'two' }],
  ['a joined paragraph cut', p(r('A ')) + SEE, [back('1'), enter('0', 6)], { x: 'rules' }],
  ['in a cell', table(SEE), [enter('0.0.0.0', 4)], { x: 'rules' }],
  ['three lines pasted before it', SEE, [lines('0', 2)], { x: 'rules' }],
  ['three lines pasted in it', SEE, [lines('0', 6)], { x: 'rua/b/cles' }],
  // (the last of them is put in at its start, where text typed is of it too)
  ['paragraphs of a web page before a heading', HEAD, [paste('0', 0, '<h1>q</h1><p>w</p>')], { x: 'wSafety rules' }],
  ['a page break before it', SEE, [(d) => (at(d, '0', 4), d.ed.insertPageBreak())], { x: 'rules' }],
  ['a table before it', SEE, [(d) => (at(d, '0', 4), d.ed.insertTable(1, 1))], { x: 'rules' }],
  ['after a page break of the paragraph', p(r('intro') + PAGE + S() + r('Safety') + E()), [enter('1', 3)], { x: 'Saf/ety' }],
  // (what is deleted takes the paragraph that had the start: nothing left of it says that an end is gone)
  ['the start deleted after an Enter before it', p(S() + r('Title')) + p(r('abc')) + p(r('def') + E()), [enter('0', 0), cut('0', 0, '2', 2)], { x: 'c/def' }],
  ['the end deleted after an Enter in it', p(S() + r('abc')) + p(r('def')) + p(r('Title') + E() + r('gh', BOLD)), [enter('2', 2), cut('0', 1, '3', 3)], { x: 'a' }],
  ['before a page break of the paragraph', p(S('q', 7) + r('intro') + E(7) + PAGE + S() + r('Safety') + E()), [enter('0', 2)], { q: 'in/tro', x: 'Safety' }],
]
const ROWS: Case[] = [
  ['the row with the start', table(p(r('a')), p(S() + r('b')), p(r('c') + E()), p(r('d'))), [op('delRow', '0.1.0.0')], { x: 'c' }],
  ['the row with the end', table(p(r('a')), p(S() + r('b')), p(r('c') + E()), p(r('d'))), [op('delRow', '0.2.0.0')], { x: 'b' }],
  ['both, a row between them stays', table(p(r('a')), p(S() + r('b')), p(r('m')), p(r('c') + E()), p(r('d'))), [op('delRow', '0.1.0.0'), op('delRow', '0.2.0.0')], { x: 'm' }, [op('delRow', '0.1.0.0'), op('delRow', '0.3.0.0')]],
  // (the text that is left is more than one paragraph: the end goes to the last of them)
  ['the row with the end, Enter in the text left', table(p(r('a')), p(S() + r('def')), p(r('c') + E()), p(r('d'))), [op('delRow', '0.2.0.0'), enter('0.1.0.0', 2)], { x: 'de/f' }],
  ['Enter first, then the row', table(p(r('a')), p(S() + r('def')), p(r('c') + E()), p(r('d'))), [enter('0.1.0.0', 2), op('delRow', '0.2.0.0')], { x: 'de/f' }],
  ['the row with the end, Enter before the text left', table(p(r('a')), p(S() + r('def')), p(r('c') + E()), p(r('d'))), [op('delRow', '0.2.0.0'), enter('0.1.0.0', 0)], { x: 'def' }],
  ['the row with the end, lines put in the text left', table(p(r('a')), p(S() + r('def')), p(r('c') + E()), p(r('d'))), [op('delRow', '0.2.0.0'), lines('0.1.0.0', 1)], { x: 'da/b/cef' }],
  ['the row with the start, Enter in the text left', table(p(r('a')), p(S() + r('bc')), p(r('def') + E()), p(r('d'))), [op('delRow', '0.1.0.0'), enter('0.1.0.0', 1)], { x: 'd/ef' }, [op('delRow', '0.1.0.0'), enter('0.2.0.0', 1)]],
  ['the row with all of it', table(p(r('a')), HEAD, p(r('d'))), [op('delRow', '0.1.0.0')], {}],
  ['all its rows', table(p(r('a')), p(S() + r('b')), p(r('c') + E()), p(r('d'))), [op('delRow', '0.1.0.0'), op('delRow', '0.1.0.0')], {}, [op('delRow', '0.1.0.0'), op('delRow', '0.2.0.0')]],
  ['the start in the table, the end after it', table(p(r('a')), p(S() + r('b'))) + p(r('c') + E() + r(' d')), [op('delRow', '0.1.0.0')], { x: 'c' }],
  ['the start before the table', p(r('a ') + S() + r('b')) + table(p(r('c') + E()), p(r('d'))), [op('delRow', '1.0.0.0')], { x: 'b' }],
  ['the whole table, with the start', table(p(S() + r('b'))) + p(r('c') + E() + r(' d')), [op('delTable', '0.0.0.0')], { x: 'c' }],
  ['the whole table, with the end', p(r('a ') + S() + r('b')) + table(p(r('c') + E())) + p(r('z')), [op('delTable', '1.0.0.0')], { x: 'b' }],
]

describe.each([
  ['a paragraph cut in two', SPLIT],
  ['a deleted row', ROWS],
])('%s: a bookmark is around its text', (_, cases) => {
  test.each(cases)('%s', async (_, body, plain, want, other = plain) => {
    for (const tracked of [false, true]) {
      const acts = tracked ? other : plain
      const d = await load(await bareDocx(body))
      const was = await d.marks()
      d.ed.setTracking(tracked)
      for (const act of acts) {
        act(d)
        await d.settle()
      }
      const now = await d.marks()
      if (!tracked) expect(now).toEqual(want)
      else
        for (const accept of [true, false]) {
          const saved = await load(await d.file())
          await saved.ed.reviewAll(accept)
          expect(await saved.marks()).toEqual(accept ? want : was)
        }
      expect(await (await load(await d.file())).marks()).toEqual(now)
      for (const _ of acts) d.ed.undo()
      expect(await d.marks()).toEqual(was)
      for (const _ of acts) d.ed.redo()
      expect(await d.marks()).toEqual(now)
    }
  })
})

async function room(body: string, people: number) {
  const src = await bareDocx(body)
  const hub = new CollabHub()
  const all: (Doc & { collab: ReturnType<typeof startCollab> })[] = []
  for (let i = 0; i < people; i++) {
    const d = await load(src)
    registerHost(d.client, 'docx', { editor: d.ed, st: d.st })
    all.push({ ...d, collab: startCollab(d.client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name: `P${i}` } }) })
  }
  const same = async () => {
    for (let i = 0; i < 3000; i++) {
      await Bun.sleep(1)
      await Promise.all(all.map((d) => d.collab.session.idle()))
      if (all.every((d) => d.collab.pending === 0 && d.collab.status === 'live' && !d.ed.busy && d.collab.session.rev === all[0].collab.session.rev)) return
    }
    throw new Error('the copies did not meet')
  }
  await same()
  return { all, same, end: () => all.forEach((d) => d.collab.close()) }
}

test('the part with the beginning has the number of its paragraph too: an editor that knows no parts reads that', async () => {
  for (const [at, first, second] of [[0, [], ['1', '1:-']], [6, ['1', '1:-0.5'], ['1:0.5-']]] as const) {
    const d = await load(await bareDocx(HEAD))
    enter('0', at)(d)
    await d.settle()
    expect((d.st.blocks as Paragraph[]).map((b) => b.orig?.map(String))).toEqual([[...first], [...second]])
  }
})

describe('two people at once', () => {
  const PAIR = p(S('a', 1) + r('abc') + E(1) + S('b', 2) + r('def', BOLD) + E(2)) + p(r('end'))
  test.each<[string, Act, Act, Record<string, string>]>([
    ['both press Enter at the start', enter('0', 0), enter('0', 0), { a: 'abc', b: 'def' }],
    ['Enter at the start, Enter between the two', enter('0', 0), enter('0', 3), { a: 'abc', b: 'def' }],
    ['Enter in each of the two', enter('0', 2), enter('0', 4), { a: 'ab/c', b: 'd/ef' }],
    ['Enter between them, text typed', enter('0', 3), type('0', 1, 'Q'), { a: 'aQbc', b: 'def' }],
    ['Enter between them, the next one joined', enter('0', 3), back('1'), { a: 'abc', b: 'def' }],
  ])('%s', async (_, one, two, want) => {
    for (const order of [[one, two], [two, one]]) {
      const { all, same, end } = await room(PAIR, 2)
      order.forEach((act, i) => act(all[i]))
      await same()
      const [a, b] = [await all[0].marks(), await all[1].marks()]
      end()
      expect(a).toEqual(want)
      expect(b).toEqual(want)
    }
  })

  test('each deletes a table or a row that holds ends of two bookmarks: the copies save the same', async () => {
    const body = table(p(r('x')), p(S('a', 1) + S('b', 2) + r('keep'))) + p(r('m')) + table(p(r('c') + E(2)), p(r('d') + E(1))) + p(r('z'))
    const { all, same, end } = await room(body, 2)
    op('delTable', '2.0.0.0')(all[0])
    op('delRow', '0.0.0.0')(all[1])
    await same()
    const xml = async (d: Doc) => (await ZipArchive.open(new BlobSource(await d.file()))).text('word/document.xml')
    const [a, b] = [await xml(all[0]), await xml(all[1])]
    end()
    expect(Object.keys(marks(a)).sort()).toEqual(['a', 'b'])
    expect(b).toBe(a)
  })

  test('the end of a bookmark deleted, then Enter by both in what is left of it', async () => {
    const { all, same, end } = await room(p(S() + r('ab', BOLD)) + p(r('cd') + E()) + p(r('ef')), 2)
    cut('0', 1, '2', 0)(all[1])
    await same()
    enter('0', 0)(all[0])
    enter('0', 1)(all[1])
    await same()
    const [a, b] = [await all[0].marks(), await all[1].marks()]
    end()
    expect(a).toEqual({ x: 'a' })
    expect(b).toEqual(a)
  })

  test('made-up edits of two people over paragraphs with page breaks: no bookmark is there twice, or with one end', async () => {
    for (let seed = 1; seed <= 12; seed++) {
      let x = seed * 7919
      const of = (n: number) => ((x = (Math.imul(x, 1103515245) + 12345) & 0x7fffffff) >> 8) % n
      const { all, same, end } = await room([1, 2, 3].map((i) => p(S(`m${i}`, i) + r('abcd') + PAGE + r('efgh', BOLD) + E(i) + r('ij'))).join('') + p(S('over', 9) + r('k')) + p(r('l') + E(9)), 2)
      for (let round = 0; round < 3; round++) {
        for (const d of all)
          for (let k = 1 + of(2); k--; ) {
            const at = of(d.st.blocks.length)
            const b = d.st.blocks[at]
            const len = b.t === 'p' ? b.runs.reduce((n, x) => n + (x.t === 'text' ? x.text.length : 1), 0) : 0
            ;[enter(String(at), of(len + 1)), enter(String(at), 0), back(String(at)), lines(String(at), of(len + 1)), (d: Doc) => d.ed.undo()][of(5)](d)
          }
        await same()
      }
      // (`marks` throws where one is not whole)
      const [a, b] = [await all[0].marks(), await all[1].marks()]
      end()
      expect([seed, b]).toEqual([seed, a])
    }
  })
})

test('twenty thousand bookmarks at one place: Enter behind them takes no longer than it has to', async () => {
  const ids = Array.from({ length: 20000 }, (_, i) => i + 1)
  const d = await load(await bareDocx(p(r('ab') + ids.map((i) => S(`m${i}`, i)).join('') + r('cd', BOLD) + ids.map((i) => E(i)).join('') + r('ef'))))
  const from = performance.now()
  enter('0', 4)(d)
  await d.settle()
  // (each mark compared with all others took 12 s)
  expect(performance.now() - from).toBeLessThan(3000)
  expect(d.st.blocks).toHaveLength(2)
})

test('ten thousand bookmarks that begin in a deleted row: each begins at what is left, as fast', async () => {
  const ids = Array.from({ length: 10000 }, (_, i) => i + 1)
  const d = await load(await bareDocx(table(p(ids.map((i) => S(`m${i}`, i)).join('') + r('one')), p(r('two') + ids.map((i) => E(i)).join(''))) + p(r('x'))))
  const from = performance.now()
  op('delRow', '0.0.0.0')(d)
  const xml = await (await ZipArchive.open(new BlobSource(await d.file()))).text('word/document.xml')
  // (the text between the ends of each looked for on its own took 20 s)
  expect(performance.now() - from).toBeLessThan(4000)
  expect(xml.match(/<w:bookmarkStart /g)).toHaveLength(10000)
  expect(xml.lastIndexOf('<w:bookmarkStart ')).toBeLessThan(xml.indexOf('two'))
})
