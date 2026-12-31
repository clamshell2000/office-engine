/**
 * What was not sent yet when a session was closed and started again on the open document is put again by the next one.
 * All it asks the engine for is asked before the document is changed: a key pressed in the middle of a merge was placed
 * in a document nobody else had, and the copies stayed different (#1173).
 */
import { expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { opInsert } from '../src/react/edit/input'
import type { Block } from '../src/core/docx/types'
import type { Sel } from '../src/react/edit/rich'
import { bareDocx, para, wordPart } from './docx-builder'
import { caret, load, textOf } from './docx-table-harness'

const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
const ins = (id: number, text: string) => `<w:ins w:id="${id}" w:author="Zed" w:date="2024-01-01T00:00:00Z"><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:ins>`
/** (a header with a change: accepting all is asked of the engine too) */
const file = () =>
  bareDocx(`${para('alpha beta')}<w:p><w:r><w:t>second</w:t></w:r>${ins(1, ' added')}</w:p>`, {
    files: { 'word/header1.xml': wordPart('hdr', `<w:p>${ins(1, 'Head')}</w:p>`) },
    rels: '<Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>',
    types: '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>',
    sectPr: '<w:headerReference w:type="default" r:id="rIdH"/><w:pgSz w:w="12240" w:h="15840"/>',
  })

async function join(hub: CollabHub, name: string) {
  const x = await load(await file())
  x.ed.input.sel = () => x.ed.input.lastSel
  x.ed.input.readSel = () => null
  registerHost(x.client, 'docx', { editor: x.ed, st: x.st })
  const start = () => {
    const line = new MemoryTransport(hub, () => 1)
    return { line, collab: startCollab(x.client, { transport: line, room: 'd', user: { name }, base: 0, keepUnsent: false }) }
  }
  return { ...x, start, ...start() }
}
type Copy = Awaited<ReturnType<typeof join>>
async function settle(cs: Copy[]) {
  for (let i = 0; i < 700; i++) {
    await Bun.sleep(3)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live' && !c.ed.busy) && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

const first: Sel = { a: { pa: '0', o: 0 }, f: { pa: '0', o: 5 } }
const UNSENT: Record<string, { before?: (cs: Copy[]) => unknown; make: (c: Copy) => unknown }> = {
  'a link': { make: (c) => c.ed.setLink('https://example.org/', first) },
  'a picture': { make: (c) => c.ed.insertImages([new Blob([Uint8Array.from(atob(PNG), (x) => x.charCodeAt(0))], { type: 'image/png' })], caret('0', 5)) },
  // reviewAll is hub-ordered (pessimistic), so an unsent docx.settle taken over across sessions comes from undoing it offline
  'all changes accepted, then undone': {
    before: async (cs) => {
      await cs[0].ed.reviewAll(true)
      await settle(cs)
    },
    make: (c) => c.ed.undo(),
  },
}
for (const [what, { before, make }] of Object.entries(UNSENT))
  test(`${what}, not sent when the session is started again, and keys pressed while the engine answers`, async () => {
    const hub = new CollabHub()
    const [ann, bob] = [await join(hub, 'Ann'), await join(hub, 'Bob')]
    await settle([ann, bob])
    if (before) await before([ann, bob])
    ann.line.drop()
    await Bun.sleep(3)
    await make(ann)
    await Bun.sleep(20)
    ann.collab.close()
    opInsert(bob.ed, caret('0', 0), 'theirs ')
    opInsert(bob.ed, caret('1', 0), 'their ')
    await settle([bob])
    // (an engine that takes its time; a key while each of its answers is waited for)
    const direct = ann.client.direct.bind(ann.client) as (...x: unknown[]) => Promise<unknown>
    let asked = 0
    ann.client.direct = (async (...x: unknown[]) => {
      const answer = direct(...x)
      if (asked++ < 14) setTimeout(() => (opInsert(ann.ed, caret('0', 2), 'z'), opInsert(ann.ed, caret('1', 2), 'y')), 4)
      await Bun.sleep(8)
      return answer
    }) as never
    Object.assign(ann, ann.start())
    await settle([ann, bob])
    await Bun.sleep(30)
    await settle([ann, bob])
    const shown = (c: Copy) => JSON.stringify((c.st.blocks as Block[]).map((b) => [textOf(b), b.t === 'p' && b.runs.map((r) => [r.t, 'href' in r && r.href, 'tc' in r && r.tc?.k])]))
    expect(shown(ann)).toBe(shown(bob))
    expect(await ann.client.direct('collab.digest')).toEqual(await bob.client.direct('collab.digest'))
    for (const c of [ann, bob]) c.collab.close()
  })
