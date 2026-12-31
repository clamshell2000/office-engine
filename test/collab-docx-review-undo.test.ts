/** Accept all / Reject all in a room, and Undo and Redo around it: each gives back what it took, letter by letter, and the copies stay the same */
import { expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { BlobSource } from '../src/core/source'
import type { Inline, TrackMark } from '../src/core/docx/types'
import { ZipArchive } from '../src/core/zip'
import { resolveRanges, resolveRuns, verdictOf } from '../src/react/docx/track'
import { opDelete, opEnter, opInsert } from '../src/react/edit/input'
import { normalize, plen, type RRun } from '../src/react/edit/rich'
import { bareDocx, para } from './docx-builder'
import { load } from './docx-table-harness'

const by = (id: number) => `w:id="${id}" w:author="Zed" w:date="2024-01-01T00:00:00Z"`
const T = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const ins = (id: number, t: string) => `<w:ins ${by(id)}>${T(t)}</w:ins>`
const del = (id: number, t: string) => `<w:del ${by(id)}><w:r><w:delText xml:space="preserve">${t}</w:delText></w:r></w:del>`
const P = (x: string, pPr = '') => `<w:p>${pPr && `<w:pPr>${pPr}</w:pPr>`}${x}</w:p>`

async function join(hub: CollabHub, name: string, f: Blob, ms = 1) {
  const x = await load(f)
  x.ed.input.sel = () => x.ed.input.lastSel
  x.ed.input.readSel = () => null
  registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
  const line = new MemoryTransport(hub, () => ms)
  x.ed.author = () => name
  return { ...x, line, collab: startCollab(x.client, { transport: line, room: 'd', user: { name }, base: 0, keepUnsent: false }) }
}
type Copy = Awaited<ReturnType<typeof join>>
async function settle(...cs: Copy[]) {
  for (let round = 0; round < 2; round++) {
    for (let i = 0; ; i++) {
      if (i > 1500) throw new Error(`did not settle: ${cs.map((c) => `${c.collab.status} ${c.collab.session.error ?? ''} pending ${c.collab.pending}`).join(', ')}`)
      await Bun.sleep(3)
      await Promise.all(cs.map((c) => c.collab.session.idle()))
      if (cs.every((c) => !c.collab.pending && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) break
    }
    await Bun.sleep(15)
  }
}
/** two in a room, `ms`: how long a message of the first is under way */
async function room(body: string, ms = 1) {
  const hub = new CollabHub()
  const f = await bareDocx(body)
  const cs = [await join(hub, 'Ann', f, ms), await join(hub, 'Bob', f)] as const
  await settle(...cs)
  return cs
}
const show = (b: any): string =>
  b.t === 'tbl'
    ? `{${b.rows.map((r: any) => r.cells.map((c: any) => c.blocks.map(show).join('¶')).join('|')).join(';')}}`
    : b.runs.map((r: any) => (r.tc ? `[${r.tc.k}${r.tc.mv ? ' mv' : ''}:${r.text ?? r.t}]` : (r.text ?? `<${r.t}>`))).join('') + (b.end ? `{${b.end.k}}` : '')
const text = (c: Copy) => c.st.blocks.map(show).join(' / ')
const at = (pa: string, from: number, to = from, end = pa) => ({ a: { pa, o: from }, f: { pa: end, o: to } })
const xml = async (c: Copy) => (await (await ZipArchive.open(new BlobSource((await c.client.call('save')) as Blob))).text('word/document.xml')).replace(/ w(16du)?:(date|dateUtc|id)="[^"]*"/g, '')

for (const accept of [true, false])
  test(`paragraphs with a bookmark deleted as a suggestion, then ${accept ? 'Accept' : 'Reject'} all: the same file in both copies`, async () => {
    const mark = '<w:bookmarkStart w:id="9" w:name="b"/><w:bookmarkEnd w:id="9"/>'
    const [ann, bob] = await room(P(T('one ') + ins(1, 'two')) + para('fox gap') + P(T('sep') + mark) + para('mid point') + para('end'))
    ann.ed.setTracking(true)
    opDelete(ann.ed, at('1', 1, 1, '3'))
    await ann.ed.reviewAll(accept)
    await settle(ann, bob)
    expect(text(bob)).toBe(text(ann))
    expect(await xml(bob)).toBe(await xml(ann))
    // (what the hub compares: a copy that is another is stopped)
    expect(await bob.client.direct('collab.digest')).toEqual(await ann.client.direct('collab.digest'))
  }, 30_000)

const moved = (dir: 'From' | 'To', id: number) => `<w:move${dir}RangeStart w:id="${id}" w:author="Zed" w:date="2024-01-01T00:00:00Z" w:name="m"/><w:move${dir} ${by(id + 1)}>${T('bit')}</w:move${dir}><w:move${dir}RangeEnd w:id="${id}"/>`
for (const accept of [true, false])
  for (const [half, from, to] of [['source', '0', '2'], ['target', '3', '5']] as const)
    test(`the ${half} of a tracked move deleted, ${accept ? 'Accept' : 'Reject'} all, Undo twice: the moved words are there, marked as they were`, async () => {
      const [ann, bob] = await room(para('one') + P(T('two ') + moved('From', 10) + T(' x')) + para('three') + para('mid') + P(T('four ') + moved('To', 20) + T(' y')) + para('end'))
      const first = text(ann)
      expect(first).toContain('two [del mv:bit] x')
      opDelete(ann.ed, at(from, 2, 2, to))
      await settle(ann, bob)
      const cut = text(ann)
      await ann.ed.reviewAll(accept)
      await settle(ann, bob)
      ann.ed.undo()
      await settle(ann, bob)
      expect(text(ann)).toBe(cut)
      ann.ed.undo()
      await settle(ann, bob)
      expect([text(ann), text(bob)]).toEqual([first, first])
    }, 30_000)

const pay = P(T('first') + ins(1, ' added')) + P(T('Pay ') + del(2, 'ten') + ins(3, 'twenty') + T(' euros')) + para('middle') + para('end')
const PAY = 'first[ins: added] / Pay [del:ten][ins:twenty] euros / middle / end'

for (const [accept, from, done] of [[false, 8, 'first / Pay ten euros'], [true, 5, 'first added / Pay twenty euros']] as const)
  for (const offline of [true, false])
    test(`${accept ? 'Accept' : 'Reject'} all, letters it decides deleted and that undone before the answer${offline ? ', offline' : ''}: the review stands, and the next Undo is of it`, async () => {
      const [ann, bob] = await room(pay, 30)
      opInsert(ann.ed, at('2', 3), 'QQ')
      await settle(ann, bob)
      if (offline) ann.line.drop()
      await Bun.sleep(5)
      void ann.ed.reviewAll(accept)
      await Bun.sleep(10)
      opDelete(ann.ed, at('1', from, from + 2))
      ann.ed.undo()
      expect(text(ann)).toBe(PAY.replace('middle', 'midQQdle'))
      if (offline) ann.line.connect()
      await settle(ann, bob)
      expect([text(ann), text(bob)]).toEqual([`${done} / midQQdle / end`, `${done} / midQQdle / end`])
      ann.ed.undo()
      await settle(ann, bob)
      expect([text(ann), text(bob)]).toEqual([PAY.replace('middle', 'midQQdle'), PAY.replace('middle', 'midQQdle')])
    }, 30_000)

test('an edit elsewhere, undone while the review waits: Redo makes it again, before the answer and after it', async () => {
  for (const late of [false, true]) {
    const [ann, bob] = await room(pay)
    ann.line.drop()
    await Bun.sleep(5)
    void ann.ed.reviewAll(true)
    await Bun.sleep(10)
    opInsert(ann.ed, at('2', 3), 'QQ')
    ann.ed.undo()
    expect(text(ann)).toBe(PAY)
    if (!late) ann.ed.redo()
    ann.line.connect()
    await settle(ann, bob)
    if (late) ann.ed.redo()
    await settle(ann, bob)
    const end = 'first added / Pay twenty euros / midQQdle / end'
    expect([text(ann), text(bob)]).toEqual([end, end])
    for (let i = 0; i < 2; i++) {
      ann.ed.undo()
      await settle(ann, bob)
    }
    expect([text(ann), text(bob)]).toEqual([PAY, PAY])
  }
}, 30_000)

for (const [what, first] of [
  ['typing', (c: Copy) => opInsert(c.ed, at('1', 4), 'XX')],
  ['Enter', (c: Copy) => opEnter(c.ed, at('1', 11))],
  ['a deletion', (c: Copy) => opDelete(c.ed, at('1', 4, 10))],
] as const)
  test(`Accept all, ${what} in its text, all of it undone, then Redo with the key held: every letter once`, async () => {
    const [ann, bob] = await room(pay, 40)
    await ann.ed.reviewAll(true)
    await settle(ann, bob)
    first(ann)
    await settle(ann, bob)
    const last = String(ann.st.blocks.findIndex((b: any) => /euros$/.test(show(b))))
    opInsert(ann.ed, at(last, show(ann.st.blocks[Number(last)]).length - 3), 'YY')
    await settle(ann, bob)
    const end = text(ann)
    while (ann.ed.canUndo) {
      ann.ed.undo()
      await settle(ann, bob)
    }
    expect(text(ann)).toBe(PAY)
    for (let i = 0; i < 6; i++) {
      ann.ed.redo()
      await Bun.sleep(25)
    }
    await settle(ann, bob)
    expect([text(ann), text(bob)]).toEqual([end, end])
  }, 30_000)

test('Redo asked for twice offline, then something typed and undone: only the review is made once the line is back', async () => {
  const [ann, bob] = await room(pay)
  await ann.ed.reviewAll(true)
  await settle(ann, bob)
  opInsert(ann.ed, at('1', 4), 'XX')
  await settle(ann, bob)
  while (ann.ed.canUndo) {
    ann.ed.undo()
    await settle(ann, bob)
  }
  ann.line.drop()
  await Bun.sleep(5)
  for (let i = 0; i < 3; i++) ann.ed.redo()
  opInsert(ann.ed, at('2', 3), 'QQ')
  ann.ed.undo()
  ann.line.connect()
  await settle(ann, bob)
  const end = 'first added / Pay twenty euros / middle / end'
  expect([text(ann), text(bob)]).toEqual([end, end])
}, 30_000)

const inTable = (x: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${x}</w:tc></w:tr></w:tbl>`
/** a paragraph put in as a suggestion, and a change in a table in a table, which is decided in the file */
const inFile = para('one') + P(ins(1, 'two'), `<w:rPr><w:ins ${by(3)}/></w:rPr>`) + inTable(inTable(P(T('in ') + ins(2, 'ner'))) + para('x')) + para('end')

test('Reject all and Undo at once, then typing in a paragraph it would have taken away: the letters are where they were typed, and Undo takes them out', async () => {
  const [ann, bob] = await room(inFile, 20)
  const first = text(ann)
  void ann.ed.reviewAll(false)
  await Bun.sleep(5)
  ann.ed.undo()
  opInsert(ann.ed, at('1', 0), 'QQ')
  expect(text(ann)).toBe(first.replace('[ins:two]', 'QQ[ins:two]'))
  await settle(ann, bob)
  expect([text(ann), text(bob)]).toEqual([first.replace('[ins:two]', 'QQ[ins:two]'), first.replace('[ins:two]', 'QQ[ins:two]')])
  ann.ed.undo()
  await settle(ann, bob)
  expect([text(ann), text(bob)]).toEqual([first, first])
}, 30_000)

// (it was asked for without end, and with it the page stood still: the test does not come to its own end then)
test('the document is closed while a review that was undone is made: it is given up', async () => {
  const [ann] = await room(inFile, 5)
  const { client, ed } = ann
  const direct = client.direct.bind(client) as (m: string, ...a: unknown[]) => Promise<unknown>
  let asked = 0
  const told = console.error
  console.error = () => {} // (each edit of the closed document says so)
  try {
    const closed = new Promise<void>((resolve) =>
      Object.assign(client, {
        direct: async (m: string, ...a: unknown[]) => {
          if (m === 'docx.settle') asked++
          const done = await direct(m, ...a)
          if (m === 'docx.settle') {
            ed.undo()
            client.destroy()
            resolve()
          }
          return done
        },
      }),
    )
    void ed.reviewAll(true).catch(() => {})
    await closed
    await Bun.sleep(100)
  } finally {
    console.error = told
  }
  expect(asked).toBeLessThan(4)
}, 10_000)

test('the changes in many ranges of a paragraph are reviewed as one range after the other is, and in a time that grows with their number', () => {
  let s = 7
  const int = (n: number) => (s = (s * 48271) % 2147483647) % n
  const mark = (): TrackMark | undefined => [undefined, { k: 'ins' as const, author: 'Zed' }, { k: 'del' as const, author: 'Zed' }][int(3)]
  const runs = (n: number) => normalize(Array.from({ length: n }, (_, i): RRun => (int(9) ? { t: 'text', text: `${i} `.repeat(1 + int(3)), s: {}, tc: mark() } : { t: 'br', tc: mark() }) as RRun)) as Inline[]
  for (let round = 0; round < 200; round++) {
    const list = runs(1 + int(12))
    const ranges: { a: number; b: number }[] = []
    for (let o = int(4); o < plen(list as RRun[]) + 3; o += int(5)) ranges.push({ a: o, b: (o += 1 + int(6)) })
    for (const accept of [true, false]) {
      let want = list
      for (const r of [...ranges].reverse()) want = resolveRuns(want, r.a, r.b, accept)
      expect(resolveRanges(list, ranges, accept, () => verdictOf(accept), () => {})).toEqual(want)
    }
  }
  const many = runs(60_000)
  const t = performance.now()
  let found = 0
  resolveRanges(many, Array.from({ length: 60_000 }, (_, i) => ({ a: 2 * i, b: 2 * i + 1 })), true, () => verdictOf(true), () => found++)
  expect(found).toBeGreaterThan(10_000)
  // (0.05 s; with the runs gone through for every range it was minutes)
  expect(performance.now() - t).toBeLessThan(5000)
})
