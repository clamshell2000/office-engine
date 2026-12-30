/** Excel reads at most 32,767 characters in a comment, and reports a file with more as damaged (#1374) */
import { describe, expect, test } from 'bun:test'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import type { DocComment } from '../src/core/comments'
import { DocumentClient } from '../src/core/worker/client'
import type { Engine } from '../src/core/worker/engine'
import { parseXml, kid, kids, textOf } from '../src/core/xml'
import { wordDocx } from './comments-builder'
import { book, openBook, rows, unzip } from './xlsx-builder'

const MAX = 32_767
const REFUSED = 'A comment in a workbook holds at most 32,767 characters: nothing was saved'
const id = (n: number) => `{00000000-0000-4000-8000-${String(n).padStart(12, '0')}}`
const root = (n: number, text: string, r = n): DocComment => ({ id: id(n), author: { name: 'Ann' }, time: '2026-12-30T10:00:00Z', text, at: { sheet: 'xl/worksheets/sheet1.xml', r, c: 1 } })
const reply = (n: number, to: number, text: string): DocComment => ({ id: id(n), parent: id(to), author: { name: 'Ben' }, time: '2026-12-30T11:00:00Z', text })
const plain = () => book({ sheets: [{ name: 'My stock', rows: rows([['a', 1]]) }] })
const told = (events: { event: string; data: any }[]) => events.filter((e) => e.event === 'warning').map((e) => e.data.text as string)
const list = async (e: Engine) => ((await e.call('comments.list', [])) as DocComment[]).map((c) => `${c.id} ${c.parent ?? ''} ${c.text}`).sort()
const saved = async (e: Engine) => {
  const blob = (await e.call('save', [])) as Blob
  const zip = await unzip(blob)
  const xml = await zip.text('xl/comments1.xml')
  const texts = kids(kid(parseXml(xml), 'commentList'), 'comment').map((c) => kids(kid(c, 'text'), 't').map(textOf).join('') || kids(kid(c, 'text'), 'r').map((r) => textOf(kid(r, 't'))).join(''))
  return { blob, xml, texts, threads: await zip.text('xl/threadedComments/threadedComment1.xml').catch(() => '') }
}
/** a file with a note (a comment without a thread) of `n` characters at B2 */
const noted = (n: number) =>
  book({
    sheets: [{ name: 'S', rows: rows([['a', 1]]) }],
    types: '<Override PartName="/xl/comments1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"/>',
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="../comments1.xml"/></Relationships>',
      'xl/comments1.xml': `<comments xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><authors><author>Cy</author></authors><commentList><comment ref="B2" authorId="0"><text><t>${'n'.repeat(n)}</t></text></comment></commentList></comments>`,
    },
  })

/** both ways to set one: by a host, and as a step of Undo, as the panel does */
const WAYS = ['comments.set', 'xlsx.comment'] as const

describe('a comment longer than Excel reads', () => {
  for (const by of WAYS) test(`is refused, new or changed, and a reply too; 32,767 characters are taken (${by})`, async () => {
    const { engine, events } = await openBook(await plain())
    const set = (c: DocComment) => engine.call(by, [c.id, c])
    await set(root(1, 'x'.repeat(MAX)))
    await expect(set(root(2, 'x'.repeat(MAX + 1)))).rejects.toThrow(REFUSED)
    await expect(set(root(1, 'y'.repeat(33_600)))).rejects.toThrow(REFUSED)
    await expect(set(reply(3, 1, 'z'.repeat(200_000)))).rejects.toThrow(REFUSED)
    await set(reply(4, 1, 'z'.repeat(MAX)))
    expect(((await engine.call('comments.list', [])) as DocComment[]).map((c) => [c.id, c.text.length])).toEqual([[id(1), MAX], [id(4), MAX]])
    // (characters a file has no place for do not count)
    await set(root(5, 'x'.repeat(MAX) + '\u0001'))
    expect(told(events)).toEqual([])
  })

  test('of a document is no matter of this limit', async () => {
    const client = await DocumentClient.open(await wordDocx(), { worker: false, name: 'a.docx' })
    await client.call('comments.set', '1A2B3C04', { id: '1A2B3C04', author: { name: 'Ann' }, time: '2026-12-30T10:00:00Z', text: 'x'.repeat(40_000) })
    expect((await client.call('comments.list')).map((c) => c.text.length)).toContain(40_000)
    client.destroy()
  })

  test('that a file came with can be resolved, answered, shortened and deleted; the save says where it is, once', async () => {
    const { engine, events } = await openBook(await noted(33_600))
    const [note] = (await engine.call('comments.list', [])) as DocComment[]
    expect(note.text).toHaveLength(33_600)
    await saved(engine)
    await saved(engine)
    const text = "The comments at S!B2 are longer than the 32,767 characters Excel reads in one: it may report the saved file as damaged. Shorten them, and save again."
    expect(told(events)).toEqual([text])
    await engine.call('comments.set', [note.id, { ...note, done: true }])
    await expect(engine.call('comments.set', [note.id, { ...note, text: note.text + '!' }])).rejects.toThrow(REFUSED)
    const { blob, texts } = await saved(engine)
    expect(texts[0].length).toBe(MAX)
    const again = await openBook(blob)
    expect(((await again.engine.call('comments.list', [])) as DocComment[]).map((c) => [c.text === note.text, c.done])).toEqual([[true, true]])
    await engine.call('comments.set', [note.id, { ...note, text: 'short' }])
    await saved(engine)
    expect(told(events)).toEqual([text])
  })
})

describe('the copy of a thread for programs that do not read threads', () => {
  test('is no longer than Excel reads, says that it is cut, and the thread is whole', async () => {
    const { engine, events } = await openBook(await plain())
    for (const c of [root(1, 'a'.repeat(32_700)), root(2, 'b'.repeat(20_000)), reply(3, 2, 'c'.repeat(20_000)), reply(4, 2, 'last'), root(5, 'short')]) await engine.call('comments.set', [c.id, c])
    const before = await list(engine)
    const { blob, texts, threads } = await saved(engine)
    expect(texts.map((t) => t.length)).toEqual([MAX, MAX, texts[2].length])
    for (const t of texts.slice(0, 2)) expect(t.endsWith('…\n\n[This copy of the comments ends here: the threaded comment has the rest]')).toBe(true)
    expect(texts[1]).toContain('Reply:\n    ccc')
    expect(texts[2].endsWith('Comment:\n    short')).toBe(true)
    expect(threads).toContain('a'.repeat(32_700))
    expect(await list((await openBook(blob)).engine)).toEqual(before)
    expect(told(events)).toEqual([])
  })

  test('that a file has longer already is cut by a save with a change, whatever was changed; untouched the file stays as it is', async () => {
    const { engine } = await openBook(await plain())
    for (const c of [root(2, 'b'.repeat(20_000)), reply(3, 2, 'c'.repeat(20_000))]) await engine.call('comments.set', [c.id, c])
    // (as 0.24.0 saved it: the whole thread in the copy)
    const now = await saved(engine)
    const { zipSync, unzipSync, strToU8 } = await import('fflate')
    const parts = unzipSync(new Uint8Array(await now.blob.arrayBuffer()))
    const whole = `Comment:\n    ${'b'.repeat(20_000)}\nReply:\n    ${'c'.repeat(20_000)}`
    parts['xl/comments1.xml'] = strToU8(now.xml.replace(/Comment:[\s\S]*?(?=<\/t>)/, whole))
    const old = new Blob([zipSync(parts) as Uint8Array<ArrayBuffer>])
    const file = await openBook(old)
    const same = await saved(file.engine)
    expect(same.texts[0].length).toBeGreaterThan(40_000)
    await file.engine.call('xlsx.load', [0])
    await file.engine.call('xlsx.set', [0, [{ r: 3, c: 0, input: 'x' }]])
    const cut = await saved(file.engine)
    expect(cut.texts.map((t) => t.length)).toEqual([MAX])
    expect(cut.threads).toBe(now.threads)
    expect(told(file.events)).toEqual([])
    expect(await list((await openBook(cut.blob)).engine)).toEqual(await list(engine))
  })

  test('random threads of letters, line breaks and emoji: never longer, no character cut in two, every comment read again', async () => {
    let a = 7
    const rnd = (n: number) => {
      a = (a + 0x6d2b79f5) | 0
      let t = Math.imul(a ^ (a >>> 15), 1 | a)
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
      return Math.floor((((t ^ (t >>> 14)) >>> 0) / 4294967296) * n)
    }
    let cut = 0
    for (let k = 0; k < 40; k++) {
      const { engine } = await openBook(await plain())
      const text = () => {
        const part = ['x', '😀', 'é\n', '<&>', '漢', 'a 😀b'][rnd(6)]
        return ('x'.repeat(rnd(3)) + part.repeat(Math.floor(rnd(MAX) / part.length))).trim() || '.'
      }
      for (let i = 0; i < 3; i++) {
        await engine.call('comments.set', [id(i), root(i, text())])
        for (let j = 0; j < rnd(3); j++) await engine.call('comments.set', [id(10 + i * 10 + j), reply(10 + i * 10 + j, i, text())])
      }
      const { blob, texts } = await saved(engine)
      for (const t of texts) {
        expect(t.length).toBeLessThanOrEqual(MAX)
        expect(/[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/.test(t)).toBe(false)
        if (t.includes('the threaded comment has the rest')) cut++
      }
      expect(await list((await openBook(blob)).engine)).toEqual(await list(engine))
    }
    expect(cut).toBeGreaterThan(20)
  })
})

for (const by of WAYS) test(`in a room it is refused before it is shared; one that another version sends is taken by every copy, and Undo brings it back (${by})`, async () => {
  const hub = new CollabHub()
  const src = await plain()
  const join = async (name: string) => {
    const client = await DocumentClient.open(src, { worker: false, name: 'a.xlsx' })
    const collab = startCollab(client, { transport: new MemoryTransport(hub), room: 'r', user: { name }, base: 0 })
    for (let i = 0; i < 300 && collab.status !== 'live'; i++) await new Promise((r) => setTimeout(r, 10))
    return { client, collab }
  }
  const [a, b] = [await join('A'), await join('B')]
  const settle = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      if ([a, b].every((x) => x.collab.pending === 0) && a.collab.session.rev === b.collab.session.rev) return
    }
    throw new Error('did not settle')
  }
  const sizes = async (x: typeof a) => (await x.client.call('comments.list')).map((c) => c.text.length)
  await expect(a.client.call(by, id(1), root(1, 'x'.repeat(MAX + 1)))).rejects.toThrow(REFUSED)
  await a.client.call(by, id(1), root(1, 'x'.repeat(MAX)))
  await settle()
  expect([await sizes(a), await sizes(b)]).toEqual([[MAX], [MAX]])
  // (as a version without the limit sends it)
  await (a.collab.session as unknown as { submit(op: unknown): Promise<unknown> }).submit({ t: 'comment', id: 'old-1', cid: id(1), c: root(1, 'x'.repeat(33_600)) })
  await settle()
  expect([await sizes(a), await sizes(b)]).toEqual([[33_600], [33_600]])
  await b.client.call(by, id(1), { ...root(1, 'x'.repeat(33_600)), done: true })
  await settle()
  expect((await a.client.call('comments.list'))[0].done).toBe(true)
  if (by === 'xlsx.comment') {
    await b.client.call(by, id(1), null)
    await settle()
    expect([await sizes(a), await sizes(b)]).toEqual([[], []])
    await b.client.call('xlsx.undo')
    await settle()
    expect([await sizes(a), await sizes(b)]).toEqual([[33_600], [33_600]])
  }
  expect(await a.client.direct('collab.digest')).toBe(await b.client.direct('collab.digest'))
  for (const x of [a, b]) {
    x.collab.close()
    x.client.destroy()
  }
})
