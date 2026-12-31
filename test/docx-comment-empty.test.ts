/**
 * A comment on a paragraph mark, or on empty lines: its range begins in one paragraph and ends in a later one, with no
 * text of it between. Typing there keeps the comment, as it keeps one on an empty place in a line (#600).
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { opBackspace, opDelete, opInsert } from '../src/react/edit/input'
import { bareDocx } from './docx-builder'
import { clients, commentParts, open, openBlob, p, rangeEnd, rangeStart, run } from './docx-holds'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const CASES: [name: string, body: string, paras: number][] = [
  ['a paragraph mark, the end before the text of the next', p(run('One'), rangeStart()) + p(rangeEnd(), run('Two')) + p(run('z')), 2],
  ['a paragraph mark, the end in an empty line', p(run('One'), rangeStart()) + p(rangeEnd()) + p(run('z')), 2],
  ['two empty lines', p(rangeStart()) + p(rangeEnd()) + p(run('z')), 2],
  ['three empty lines', p(rangeStart()) + p() + p(rangeEnd()) + p(run('z')), 3],
]
type Doc = Awaited<ReturnType<typeof open>>
const count = (xml: string, what: string) => xml.match(new RegExp(`<w:${what}\\b`, 'g'))?.length ?? 0
/** the comment is there, with one range (its start before its end) and one reference */
const whole = async (x: Doc) => {
  const s = await x.save()
  expect([count(s.comments, 'comment'), count(s.body, 'commentRangeStart'), count(s.body, 'commentRangeEnd'), count(s.body, 'commentReference')]).toEqual([1, 1, 1, 1])
  expect(s.body.indexOf('commentRangeStart')).toBeLessThan(s.body.indexOf('commentRangeEnd'))
  return s.body
}

for (const [name, body, n] of CASES)
  describe(`a comment on ${name}`, () => {
    test('stays when a letter is typed in any of its paragraphs, or in all; undo gives the file back', async () => {
      for (let which = 1; which < 1 << n; which++) {
        const x = await open(body, commentParts())
        const on = Array.from({ length: n }, (_, i) => i).filter((i) => which & (1 << i))
        for (const i of on) await x.type('x', 0, 0, i)
        const now = await whole(x)
        for (const i of on) expect(x.text(i)).toStartWith('x')
        // (also saved again, and opened and edited again)
        expect(await whole(x)).toBe(now)
        const again = await openBlob((await x.client.call('save')) as Blob)
        await again.type('y', 0, 0, on[0])
        await whole(again)
        for (const _ of on) {
          x.ed.undo()
          await x.settle()
        }
        expect(await whole(x)).toBe(body)
      }
    })

    test('stays when its paragraphs are split and joined; deleted with them, it goes', async () => {
      for (let i = 0; i < n; i++) {
        const x = await open(body, commentParts())
        await x.enter(x.end(i), i)
        await whole(x)
        opBackspace(x.ed, x.sel(0, 0, i + 1))
        await x.settle()
        await whole(x)
      }
      const x = await open(body, commentParts())
      for (let i = 1; i < n; i++) {
        opBackspace(x.ed, x.sel(0, 0, 1))
        await x.settle()
        await whole(x)
      }
      // (one of them deleted, with the end of the range or its start)
      for (const [a, b] of [[0, 1], [n - 1, n]]) {
        const z = await open(p(run('a')) + body, commentParts())
        opDelete(z.ed, { a: z.sel(z.end(a), 0, a).a, f: z.sel(0, z.end(b), b).f })
        await z.settle()
        await whole(z)
      }
      const y = await open(p(run('a')) + body, commentParts())
      opDelete(y.ed, { a: y.sel(1).a, f: y.sel(1, 1, n + 1).f })
      await y.settle()
      const { body: left, comments } = await y.save()
      expect(y.text(0)).toBe('a')
      expect([count(comments, 'comment'), count(left, 'commentRangeStart'), count(left, 'commentReference')]).toEqual([0, 0, 0])
    })

    test('two copies of a room write the same', async () => {
      const src = await bareDocx(body, commentParts())
      const hub = new CollabHub()
      const copies = await Promise.all(
        ['a', 'b'].map(async (name) => {
          const e = await openBlob(src)
          registerHost(e.client, 'docx', { editor: e.ed, st: e.st })
          return { ...e, collab: startCollab(e.client, { transport: new MemoryTransport(hub, () => 1), room: 'd', user: { name } }) }
        }),
      )
      const settle = async () => {
        for (let i = 0; i < 2000; i++) {
          await Bun.sleep(2)
          await Promise.all(copies.map((c) => c.collab.session.idle()))
          if (copies.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
        }
        throw new Error('did not settle')
      }
      await settle()
      const [a, b] = copies
      opInsert(a.ed, a.sel(0), 'x')
      opInsert(b.ed, b.sel(0, 0, n - 1), 'y')
      await settle()
      expect(await whole(a)).toBe(await whole(b))
      for (const c of copies) c.collab.close()
    })
  })

/** a run with nothing in it but its look, as Google Docs writes one for an empty line */
const NOTHING = '<w:r><w:rPr><w:rtl w:val="0"/></w:rPr></w:r>'
for (const [name, body, i] of [
  ['an empty line', p(rangeStart(), NOTHING, rangeEnd()) + p(run('z')), 0],
  ['a place in a line', p(run('One '), rangeStart(), NOTHING, rangeEnd(), run('two')) + p(run('z')), 0],
  ['two empty lines', p(run('a')) + p(rangeStart(), NOTHING) + p(NOTHING, rangeEnd()) + p(run('z')), 1],
] as const)
  test(`a comment on ${name} with a run of nothing stays when something is typed there`, async () => {
    for (const at of ['start', 'end'] as const) {
      const x = await open(body, commentParts())
      await x.type('x', at === 'end' ? x.end(i) : 0, undefined, i)
      await whole(x)
      const again = await openBlob((await x.client.call('save')) as Blob)
      await again.type('y', 0, 0, i)
      await whole(again)
    }
  })
