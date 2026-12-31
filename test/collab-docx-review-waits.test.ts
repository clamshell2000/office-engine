/** What is done while Accept all / Reject all waits for the room, or for the engine: nothing of it is lost, and the copies end the same. */
import { expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { docxToText } from '../src/react/file/text'
import { opBackspace, opEnter, opInsert } from '../src/react/edit/input'
import { bareDocx, para, table, wordPart } from './docx-builder'
import { caret, load as open } from './docx-table-harness'
import { Disk, type Page } from './unsent-disk'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const T = (t: string) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`
const ins = (t: string) => `<w:ins w:id="1" w:author="Zed" w:date="2024-01-01T00:00:00Z">${T(t)}</w:ins>`
const added = `<w:p>${T('first')}${ins(' added')}</w:p>${para('middle')}${para('end')}`
const header = { files: { 'word/header1.xml': wordPart('hdr', `<w:p>${ins('Head')}</w:p>`) }, rels: `<Relationship Id="rIdH" Type="${REL}/header" Target="header1.xml"/>`, types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>', sectPr: '<w:headerReference w:type="default" r:id="rIdH"/>' }

async function join(hub: CollabHub, name: string, f: Blob, keep: Page | false = false) {
  const x = await open(f)
  x.ed.input.sel = () => x.ed.input.lastSel
  x.ed.input.readSel = () => null
  registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
  // (the worker's answers take a moment, as they do for a long document: all, or only those the editor asks for)
  const asked = { n: 0, ms: 0, by: 'direct' as 'direct' | 'call' }
  for (const by of ['call', 'direct'] as const) {
    const ask = x.client[by].bind(x.client) as any
    ;(x.client as any)[by] = async (...a: any[]) => {
      const ms = asked.by === by ? asked.ms : 0
      const r = await ask(...a)
      if (ms && (a[0] === 'docx.changes' || a[0] === 'docx.settle')) {
        asked.n++
        await Bun.sleep(ms)
      }
      return r
    }
  }
  const line = new MemoryTransport(hub, () => 1)
  return { ...x, line, asked, collab: startCollab(x.client, { transport: line, room: 'd', user: { name }, base: 0, keepUnsent: keep }) }
}
type Copy = Awaited<ReturnType<typeof join>>
async function quiet(cs: Copy[]) {
  for (let i = 0; ; i++) {
    if (i > 700) throw new Error(`did not settle: ${cs.map((c) => `${c.collab.status} ${c.collab.session.error ?? ''} pending ${c.collab.pending}`).join(', ')}`)
    await Bun.sleep(3)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
}
async function settle(cs: Copy[]) {
  for (let round = 0; round < 2; round++) {
    await quiet(cs)
    await Bun.sleep(150)
  }
}
const text = (c: Copy) => c.st.blocks.map((b: any) => b.runs.map((r: any) => (r.tc ? `[${r.tc.k}:${r.text}]` : r.text)).join('')).join(' / ')
async function room(names = ['Ann', 'Bob'], parts?: object, keep: Page | false = false) {
  const hub = new CollabHub()
  const f = await bareDocx(added, parts as any)
  const cs: Copy[] = []
  for (const n of names) cs.push(await join(hub, n, f, n === 'Ann' && keep))
  await settle(cs)
  return cs
}
const next = async (c: Copy, n: number) => {
  for (let i = 0; i < 700 && c.asked.n < n; i++) await Bun.sleep(1)
  await Bun.sleep(10)
}

for (const [what, second, parts] of [
  ['Reject all', (c: Copy) => void c.ed.reviewAll(false), undefined],
  ['Undo', (c: Copy) => c.ed.undo(), header],
] as const)
  for (const by of ['call', 'direct'] as const)
    test(`1 Accept all, ${what}, and typing on while the answer arrives (${by})`, async () => {
      const cs = await room(['Ann'], parts)
      const [ann] = cs
      ann.asked.by = by
      ann.line.drop()
      await Bun.sleep(5)
      void ann.ed.reviewAll(true)
      await Bun.sleep(100)
      second(ann)
      await Bun.sleep(100)
      opInsert(ann.ed, caret('2', 3), 'abc')
      ann.ed.input.lastSel = caret('2', 6)
      ann.asked.ms = 60
      ann.line.connect()
      await next(ann, 1)
      opInsert(ann.ed, ann.ed.pendingSel ?? ann.ed.input.lastSel!, 'd')
      await settle(cs)
      expect(text(ann).split(' / ').at(-1)).toBe('endabcd')
    })

for (const by of ['call', 'direct'] as const)
  test(`2 typing while two presses are made: the copies are the same (${by})`, async () => {
    const cs = await room()
    const [ann, bob] = cs
    ann.asked.by = by
    ann.line.drop()
    await Bun.sleep(5)
    void ann.ed.reviewAll(true)
    await Bun.sleep(150)
    void ann.ed.reviewAll(true)
    await Bun.sleep(150)
    ann.asked.ms = 80
    ann.line.connect()
    await next(ann, 1)
    void ann.ed.reviewAll(true)
    opInsert(ann.ed, caret('1', 0), 'abc')
    await next(ann, 2)
    opInsert(ann.ed, caret('1', 0), 'XY')
    await settle(cs)
    expect(text(bob)).toBe(text(ann))
  })

test('3 a press made while Undo asks the engine, or while a review is being made, is made', async () => {
  const cs = await room(['Ann', 'Bob'], header)
  const [ann, bob] = cs
  await ann.ed.reviewAll(true)
  await settle(cs)
  expect(text(ann)).toBe('first added / middle / end')
  ann.asked.ms = 40
  ann.ed.undo()
  const second = ann.ed.reviewAll(false)
  // (typing while Undo still asks would be what comes last, and the Undo be given up)
  await next(ann, 3)
  opInsert(ann.ed, caret('1', 0), 'abc')
  expect((await second).done).toBe(2)
  await settle(cs)
  expect(text(ann)).toBe('first / abcmiddle / end')
  expect(text(bob)).toBe(text(ann))
  // (one asked for while the one before is made)
  ann.asked.ms = 0
  ann.ed.undo()
  ann.ed.undo()
  await settle(cs)
  expect(text(ann)).toBe('first[ins: added] / middle / end')
  ann.line.drop()
  await Bun.sleep(5)
  ann.asked.ms = 40
  void ann.ed.reviewAll(true)
  await next(ann, 1)
  ann.asked.n = 0
  ann.line.connect()
  await next(ann, 1)
  const third = ann.ed.reviewAll(false)
  await settle(cs)
  await third
  expect(text(ann)).toBe('first added / middle / end')
  expect(text(bob)).toBe(text(ann))
})

for (const [what, third] of [
  ['Undo', (c: Copy) => c.ed.undo()],
  ['Accept all', (c: Copy) => void c.ed.reviewAll(true)],
] as const)
  test(`4 without a connection: Accept all, type, Reject all, ${what}, type; with keepUnsent, as it is by default`, async () => {
    const cs = await room(['Ann', 'Bob'], undefined, new Disk().page())
    const [ann, bob] = cs
    const wait = () => Bun.sleep(100)
    ann.line.drop()
    await wait()
    void ann.ed.reviewAll(true)
    await wait()
    ann.ed.setTracking(true)
    opInsert(ann.ed, caret('1', 0), 'ONE ')
    await wait()
    ann.ed.setTracking(false)
    void ann.ed.reviewAll(false)
    await wait()
    third(ann)
    await wait()
    opInsert(ann.ed, caret('2', 0), 'TWO ')
    await wait()
    ann.line.connect()
    await settle(cs)
    expect(text(bob)).toContain('TWO end')
    expect(text(bob)).toBe(text(ann))
  })

test('5 Accept all, Undo, type, Redo, without a connection: the Undo stands', async () => {
  const cs = await room(['Ann'])
  const [ann] = cs
  ann.line.drop()
  await Bun.sleep(5)
  void ann.ed.reviewAll(true)
  await Bun.sleep(30)
  ann.ed.undo()
  await Bun.sleep(30)
  opInsert(ann.ed, caret('1', 3), 'QQ')
  await Bun.sleep(30)
  ann.ed.redo()
  await Bun.sleep(30)
  ann.line.connect()
  await settle(cs)
  expect(text(ann)).toBe('first[ins: added] / midQQdle / end')
})

for (const [what, third, first] of [
  ['Undo', (c: Copy) => c.ed.undo(), 'first added'],
  ['Accept all', (c: Copy) => void c.ed.reviewAll(true), 'first added'],
  ['Undo, Undo, Undo', (c: Copy) => [1, 2, 3].forEach(() => c.ed.undo()), 'first[ins: added]'],
] as const)
  test(`4b … and the page is opened again before any of it is sent (${what})`, async () => {
    const hub = new CollabHub()
    const f = await bareDocx(added, header)
    const disk = new Disk()
    const page = disk.page()
    const ann = await join(hub, 'Ann', f, page)
    const bob = await join(hub, 'Bob', f)
    await settle([ann, bob])
    const wait = () => Bun.sleep(100)
    ann.line.drop()
    await wait()
    void ann.ed.reviewAll(true)
    await wait()
    opInsert(ann.ed, caret('1', 0), 'ONE ')
    await wait()
    void ann.ed.reviewAll(false)
    await wait()
    third(ann)
    await wait()
    opInsert(ann.ed, caret('2', 0), 'TWO ')
    await Bun.sleep(400)
    page.die()
    ann.collab.close()
    const again = await join(hub, 'Ann', f, disk.page())
    await settle([again, bob])
    expect(text(again)).toBe(`${first} / ${what === 'Undo, Undo, Undo' ? '' : 'ONE '}middle / TWO end`)
    expect(text(bob)).toBe(text(again))
    expect(await digest(bob)).toBe(await digest(again))
  })

/** what copies are compared by */
const digest = async (c: Copy) => (await c.client.direct('collab.digest' as any)) as unknown

/** the text of the header in what `c` saves, with its tags */
const head = async (c: Copy) => {
  const zip = await ZipArchive.open(new BlobSource((await c.client.call('save')) as Blob))
  return (await zip.text('word/header1.xml'))!.includes('<w:ins ') ? '[Head]' : 'Head'
}

for (const online of [false, true])
  test(`6 ${online ? 'on its way' : 'not sent yet'}: Undo takes a review back, Redo asks for it again`, async () => {
    const cs = await room(['Ann', 'Bob'], header)
    const [ann, bob] = cs
    if (!online) {
      ann.line.drop()
      await Bun.sleep(5)
    } else ann.asked.ms = 30
    const told = ann.ed.reviewAll(true)
    if (online) await next(ann, 1)
    while (!ann.ed.canUndo) await Bun.sleep(1)
    ann.ed.undo()
    expect([ann.ed.canUndo, ann.ed.canRedo]).toEqual([false, true])
    if (!online) ann.line.connect()
    await settle(cs)
    expect(await told).toEqual({ done: 0, left: 0, undone: true })
    for (const c of cs) expect([text(c), await head(c)]).toEqual(['first[ins: added] / middle / end', '[Head]'])
    ann.ed.redo()
    await settle(cs)
    for (const c of cs) expect([text(c), await head(c)]).toEqual(['first added / middle / end', 'Head'])
    ann.ed.undo()
    await settle(cs)
    for (const c of cs) expect([text(c), await head(c)]).toEqual(['first[ins: added] / middle / end', '[Head]'])
    expect(await digest(ann)).toBe(await digest(bob))
  })

test('what another types while a review is made on their copy stays where it was typed', async () => {
  const cs = await room(['Ann', 'Bob'], header)
  const [ann, bob] = cs
  bob.asked.ms = 40
  await ann.ed.reviewAll(true)
  await next(bob, 1)
  opInsert(bob.ed, caret('1', 3), 'MID')
  await settle(cs)
  for (const c of cs) expect(text(c)).toBe('first added / midMIDdle / end')
})

const SEEDS = Number(process.env.FUZZ_SEEDS ?? 4)
const FROM = Number(process.env.FUZZ_FROM ?? 1)
for (const all of [true, false])
  for (let seed = FROM; seed < FROM + SEEDS; seed++)
    test(`7 at random: two who type and press, on and off line${all ? ', undo, redo and delete' : ': nothing typed is lost'} (${seed})`, async () => {
      let x = seed * 2654435761
      const rnd = (n: number) => ((x = (Math.imul(x ^ (x >>> 15), 2246822519) + 0x9e3779b9) | 0) >>> 8) % n
      const cs = await room(['Ann', 'Bob'], header)
      for (const c of cs) c.asked.ms = rnd(3) * 8
      let typed = ''
      for (let i = 0; i < 40; i++) {
        const c = cs[rnd(2)]
        const at = rnd(c.st.blocks.length)
        const len = (c.st.blocks[at] as any).runs.reduce((n: number, r: any) => n + (r.text?.length ?? 1), 0)
        const act = rnd(all ? 14 : 11)
        if (act < 5) {
          const letter = String.fromCharCode(0x4e00 + i)
          const suggested = !rnd(3)
          c.ed.setTracking(suggested)
          opInsert(c.ed, caret(String(at), rnd(len + 1)), letter)
          c.ed.setTracking(false)
          if (!suggested) typed += letter
        } else if (act < 8) void c.ed.reviewAll(!!rnd(2))
        else if (act === 8) opEnter(c.ed, caret(String(at), rnd(len + 1)))
        else if (act === 9) c.line.drop()
        // (a line is lost once it is open)
        else if (act === 10) (c.line.connect(), await Bun.sleep(0))
        else if (act === 11) c.ed.undo()
        else if (act === 12) c.ed.redo()
        else if (len) opBackspace(c.ed, caret(String(at), 1 + rnd(len)))
        if (rnd(2)) await Bun.sleep(rnd(20))
      }
      for (const c of cs) c.line.connect()
      await settle(cs)
      expect(text(cs[1])).toBe(text(cs[0]))
      expect(await head(cs[1])).toBe(await head(cs[0]))
      expect(await digest(cs[1])).toBe(await digest(cs[0]))
      if (!all) for (const letter of typed) expect([letter, text(cs[0]).split(letter).length - 1]).toEqual([letter, 1])
    }, 30_000)

for (let seed = FROM; seed < FROM + SEEDS; seed++)
  test(`8 at random: what was done while reviews waited is undone to the start, and redone (${seed})`, async () => {
    let x = seed * 2654435761
    const rnd = (n: number) => ((x = (Math.imul(x ^ (x >>> 15), 2246822519) + 0x9e3779b9) | 0) >>> 8) % n
    const cs = await room(['Ann', 'Bob'], header)
    const [ann, bob] = cs
    const shown = async () => [text(ann), await head(ann)]
    const start = await shown()
    ann.asked.ms = rnd(2) * 8
    for (let i = 0; i < 20; i++) {
      const act = rnd(10)
      const at = rnd(ann.st.blocks.length)
      const len = (ann.st.blocks[at] as any).runs.reduce((n: number, r: any) => n + (r.text?.length ?? 1), 0)
      if (act < 3) opInsert(ann.ed, caret(String(at), rnd(len + 1)), String.fromCharCode(0x4e00 + i))
      else if (act < 5) void ann.ed.reviewAll(!!rnd(2))
      else if (act < 7) ann.ed.undo()
      else if (act === 7) ann.ed.redo()
      else if (act === 8) ann.line.drop()
      else (ann.line.connect(), await Bun.sleep(0))
      if (rnd(2)) await Bun.sleep(rnd(20))
    }
    ann.line.connect()
    await settle(cs)
    while (ann.ed.canRedo) ann.ed.redo(), await quiet(cs)
    const end = await shown()
    while (ann.ed.canUndo) ann.ed.undo(), await quiet(cs)
    expect(await shown()).toEqual(start)
    while (ann.ed.canRedo) ann.ed.redo(), await quiet(cs)
    expect(await shown()).toEqual(end)
    expect(text(bob)).toBe(end[0])
    expect(await digest(bob)).toBe(await digest(ann))
  }, 30_000)

test('a word typed over a selection with a table in it while Accept all waits is one step still: Undo gives all of it back', async () => {
  const f = await bareDocx(`<w:p>${T('first')}${ins(' added')}</w:p>${para('before it')}${table([['one', 'two']])}${para('after it')}`)
  const ann = await join(new CollabHub(), 'Ann', f)
  await settle([ann])
  const all = () => docxToText(ann.st.blocks)
  const first = all()
  ann.line.drop()
  await Bun.sleep(5)
  void ann.ed.reviewAll(true)
  await Bun.sleep(30)
  let at = { a: { pa: '1', o: 3 }, f: { pa: '3', o: 5 } }
  for (const c of 'word') {
    ann.ed.input.lastSel = at
    opInsert(ann.ed, at, c)
    const caretAt = ann.ed.pendingSel!.f
    at = { a: caretAt, f: caretAt }
    await Bun.sleep(5)
  }
  const typed = all()
  expect(typed).toContain('word')
  ann.line.connect()
  await settle([ann])
  expect(all()).toBe(typed)
  expect(ann.ed.changeCount()).toBe(0)
  ann.ed.undo()
  await settle([ann])
  expect(all()).toBe(first)
  expect(ann.ed.changeCount()).toBe(0)
  ann.ed.redo()
  await settle([ann])
  expect(all()).toBe(typed)
})
