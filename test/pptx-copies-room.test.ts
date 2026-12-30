/** what the animations of a list say after a rollback or an Undo among others stays inside its text */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { encode } from '../src/collab/codec'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { openSource } from '../src/core/source'
import { after, bld, buildDeck, click, effect, group, mainSeq, para, root, sp } from './pptx-delete-deck'
import { assertPresentationValid } from './pptx-valid'

const lines = (id: number) => sp(id).replace(/<a:p>[\s\S]*<\/a:p>/, ['one', 'two'].map((l) => `<a:p><a:r><a:t>${l}</a:t></a:r></a:p>`).join(''))
const list = (id: number) => [0, 1].map((i) => click(after(0, effect(id, 'clickEffect', para(i)))))
const deck = () => ({
  els: [[2, lines(2)], [5, group(5, lines(6))], [3, sp(3)]] as [number, string][],
  timing: root(mainSeq(...list(2), ...list(6))) + bld([2, 'p'], [6, 'p']),
  rels: [], parts: {}, types: {},
})

async function room() {
  const file = await buildDeck(deck())
  const hub = new CollabHub()
  const sizes: number[] = []
  const settle = async (cs: Collab[]) => {
    for (let i = 0; i < 800; i++) {
      await new Promise((r) => setTimeout(r, 4))
      await Promise.all(cs.map((c) => c.session.idle()))
      if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  const join = async (name: string) => {
    const client = await DocumentClient.open(file, { worker: false })
    const transport = new MemoryTransport(hub, () => 1)
    const send = transport.send.bind(transport)
    transport.send = (m) => (sizes.push((encode(m) as { length: number }).length), send(m))
    const collab = startCollab(client, { transport, room: 'r', user: { name } })
    await settle([collab])
    return { client, collab, transport }
  }
  const all = [await join('Ann'), await join('Bob')]
  type Who = (typeof all)[number]
  const type = async (who: Who, sid: number, edit: (l: { k: number; runs: { text: string; src?: [number, number] }[] }[]) => void) => {
    const model = (await who.client.call('pptx.slide', 0)) as any
    const found = [...model.els, ...model.els.flatMap((e: any) => e.els ?? e.children ?? [])].find((e: any) => e.sid === sid && e.text)
    const paras = found.text.paras.map((p: any, i: number) => ({ k: p.k ?? i, runs: p.runs.map((r: any) => ({ text: r.text ?? '', src: r.src })) }))
    edit(paras)
    await who.client.call('pptx.setText', 0, sid, paras)
  }
  const valid = async () => {
    await settle(all.map((x) => x.collab))
    const out = (await all[0].client.call('save')) as Blob
    await assertPresentationValid(out, file)
    const slide = new TextDecoder().decode(await (await ZipArchive.open(await openSource(out))).bytes('ppt/slides/slide1.xml'))
    return (sid: number) => [...slide.matchAll(new RegExp(`spid="${sid}"><p:txEl><p:pRg st="(\\d+)"`, 'g'))].map((m) => m[1]).join('')
  }
  const close = () => all.forEach((x) => (x.collab.close(), x.client.destroy()))
  return { ann: all[0], bob: all[1], type, valid, settle, close, sizes }
}

describe('animations of a list, taken back among others', () => {
  test('a shape deleted and brought back offline, while another adds lines', async () => {
    const r = await room()
    r.ann.transport.drop()
    await r.ann.client.call('pptx.shapes', 0, [{ op: 'delete', top: 2 }])
    await r.ann.client.call('pptx.undo', false)
    await r.type(r.bob, 2, (l) => l.push({ k: 1, runs: [{ text: 'three' }] }))
    await r.settle([r.bob.collab])
    r.ann.transport.connect()
    await r.valid()
    r.close()
  }, 60_000)

  test('a list in a group: Undo after another changed the animations', async () => {
    const r = await room()
    await r.type(r.ann, 6, (l) => l.push({ k: 1, runs: [{ text: 'three' }] }))
    await r.settle([r.ann.collab, r.bob.collab])
    await r.type(r.bob, 2, (l) => l.splice(0, 1))
    await r.settle([r.ann.collab, r.bob.collab])
    await r.ann.client.call('pptx.undo', false)
    expect((await r.valid())(6).length).toBe(2 * 2)
    r.close()
  }, 60_000)

  test('a deleted group comes back with the animations of what it holds', async () => {
    const r = await room()
    await r.ann.client.call('pptx.shapes', 0, [{ op: 'delete', top: 5 }])
    await r.settle([r.ann.collab, r.bob.collab])
    await r.type(r.bob, 2, (l) => l.splice(0, 1))
    await r.settle([r.ann.collab, r.bob.collab])
    await r.ann.client.call('pptx.undo', false)
    expect((await r.valid())(6).length).toBeGreaterThan(0)
    r.close()
  }, 60_000)

  test('typing in a shape that is not animated does not send the animations with its Undo', async () => {
    const r = await room()
    await r.type(r.ann, 3, (l) => (l[0].runs[0].text += 'x'))
    await r.settle([r.ann.collab, r.bob.collab])
    r.sizes.length = 0
    await r.ann.client.call('pptx.undo', false)
    await r.valid()
    expect(Math.max(...r.sizes)).toBeLessThan(2000)
    r.close()
  }, 60_000)
})
