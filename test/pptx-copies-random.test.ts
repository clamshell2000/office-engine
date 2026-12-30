/**
 * Copies, cuts, pastes, duplicates, deletes, typing, Undo and Redo in any order, alone and in a room: what is saved is
 * always a file PowerPoint opens (its animations too, see `pptx-valid.ts`), the same in every copy.
 *
 * `SEEDS=300 bun test test/pptx-copies-random` tries more of them.
 */
import { describe, expect, test } from 'bun:test'
import { decode, encode } from '../src/collab/codec'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { PParaSpec, ShapeClip, ShapeOp, SlideModel } from '../src/core/pptx/types'
import { openSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { after, bld, buildDeck, click, effect, group, mainSeq, onClickOf, para, root, sp, type Deck } from './pptx-delete-deck'
import { assertPresentationValid } from './pptx-valid'

const SEEDS = Number(process.env.SEEDS) || 3

/** a list that comes line by line, a button that starts things, two more shapes and a group */
function deck(): Deck {
  const list = sp(2).replace(/<a:p>[\s\S]*<\/a:p>/, ['one', 'same', 'same', 'four'].map((l) => `<a:p><a:r><a:rPr lang="en-US"/><a:t>${l}</a:t></a:r></a:p>`).join(''))
  const line = (i: number) => click(after(0, effect(2, 'clickEffect', para(i)), effect(2, 'withEffect', para(i))), after(500, effect(2, 'afterEffect', para(i))))
  return {
    els: [[2, list], [3, sp(3)], [4, sp(4)], [5, group(5, sp(6))]],
    timing:
      root(
        mainSeq(line(0), line(2), line(3), click(after(0, effect(4, 'clickEffect'), effect(6, 'withEffect')))),
        onClickOf(3, click(after(0, effect(4, 'clickEffect', '', 1))), click(after(0, effect(2, 'clickEffect', para(1))))),
      ) + bld([2, 'p'], [4], [6]),
    rels: [],
    parts: {},
    types: {},
  }
}

type Random = (n: number) => number
const random = (seed: number): Random => {
  let s = seed * 2654435761 + 1
  return (n) => {
    s = (Math.imul(s, 1103515245) + 12345) | 0
    return ((s >>> 16) & 0x7fff) % n
  }
}

type Call = (method: string, ...args: unknown[]) => Promise<unknown>

/** slide 0 as a copy holds it, before a save leaves anything out */
const live = (client: DocumentClient) => (client as unknown as { engine: { pptx: { pkg: { text(p: string): Promise<string> } } } }).engine.pptx.pkg.text('ppt/slides/slide1.xml')

/** one thing someone does to slide 0; what was done, in words */
async function act(call: Call, r: Random, held: { clip?: ShapeClip }): Promise<string> {
  const model = (await call('pptx.slide', 0)) as SlideModel
  const tops = model.els.map((e) => e.top!).filter((t) => t !== undefined)
  const texts = model.els.filter((e): e is Extract<SlideModel['els'][number], { t: 'shape' }> => e.t === 'shape' && !!e.text)
  const shapes = (op: ShapeOp) => call('pptx.shapes', 0, [op])
  const top = tops[r(tops.length || 1)]
  switch (r(9)) {
    case 0:
    case 1: {
      const shape = texts[r(texts.length || 1)]
      if (!shape) return 'nothing'
      const paras = shape.text!.paras.map((p, i): PParaSpec => ({ k: p.k ?? i, runs: p.runs.map((x) => ({ text: x.text ?? '', src: x.src })) }))
      for (let n = 1 + r(2); n > 0; n--) {
        const at = r(paras.length + 1)
        if (r(2) && paras.length > 1) paras.splice(Math.min(at, paras.length - 1), 1)
        else paras.splice(at, 0, { k: paras[Math.max(0, at - 1)]?.k ?? 0, runs: [{ text: ['', 'same', 'new'][r(3)], src: [0, 0] }] })
      }
      await call('pptx.setText', 0, shape.sid, paras)
      return `type ${shape.sid}: ${paras.map((p) => p.runs.map((x) => x.text).join('')).join('|')}`
    }
    case 2:
      if (tops.length) held.clip = decode<ShapeClip>(encode(await call('pptx.copy', 0, [top])))
      return `copy ${top}`
    case 3:
      if (!tops.length) return 'nothing'
      held.clip = decode<ShapeClip>(encode(await call('pptx.copy', 0, [top])))
      await shapes({ op: 'delete', top })
      return `cut ${top}`
    case 4:
      if (held.clip) await shapes({ op: 'paste', clip: held.clip })
      return 'paste'
    case 5:
      if (tops.length && tops.length < 9) await shapes({ op: 'duplicate', top })
      return `duplicate ${top}`
    case 6:
      if (tops.length > 1) await shapes({ op: 'delete', top })
      return `delete ${top}`
    case 7:
      await call('pptx.undo', false)
      return 'undo'
    default:
      await call('pptx.undo', true)
      return 'redo'
  }
}

async function valid(client: DocumentClient, file: Blob, done: string[]): Promise<string> {
  const out = (await client.call('save')) as Blob
  try {
    await assertPresentationValid(out, file)
  } catch (e) {
    throw new Error(`${(e as Error).message}\nafter:\n  ${done.join('\n  ')}`)
  }
  return new TextDecoder().decode(await (await ZipArchive.open(await openSource(out))).bytes('ppt/slides/slide1.xml'))
}

describe('whatever is done with shapes and lines, the file is sound', () => {
  test('alone', async () => {
    const file = await buildDeck(deck())
    for (let seed = 1; seed <= SEEDS; seed++) {
      const r = random(seed)
      const client = await DocumentClient.open(file, { worker: false })
      const held: { clip?: ShapeClip } = {}
      const done = [`seed ${seed}`]
      for (let i = 0; i < 25; i++) {
        done.push(await act((m, ...a) => client.call(m as 'pptx.undo', ...(a as [boolean])), r, held))
        await valid(client, file, done)
      }
      client.destroy()
    }
  }, 600_000)

  test('in a room, the same in every copy', async () => {
    const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
    async function settle(cs: Collab[]) {
      for (let i = 0; i < 500; i++) {
        await sleep(4)
        await Promise.all(cs.map((c) => c.session.idle()))
        if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    const file = await buildDeck(deck())
    // (261: two type at once, one giving lines of the list other words: what is taken back to make the other's edit
    // first has to be taken back exactly)
    for (const seed of [...Array.from({ length: SEEDS }, (_, i) => i + 1), 261]) {
      const r = random(seed + 100_000)
      const hub = new CollabHub()
      const join = async (name: string) => {
        const client = await DocumentClient.open(file, { worker: false })
        const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } })
        await settle([collab])
        return { client, collab, held: {} as { clip?: ShapeClip } }
      }
      const all = [await join('Ann'), await join('Bob')]
      const done = [`seed ${seed}`]
      for (let i = 0; i < 12; i++) {
        // (sometimes both at once, sometimes one alone)
        const who = r(3)
        const turn = all.filter((_, k) => who === 2 || who === k)
        const said = await Promise.all(turn.map((x) => act((m, ...a) => x.client.call(m as 'pptx.undo', ...(a as [boolean])), r, x.held)))
        done.push(said.map((s, k) => `${who === 2 ? ['Ann', 'Bob'][k] : ['Ann', 'Bob'][who]}: ${s}`).join(' + '))
        await settle(all.map((x) => x.collab))
        expect({ done, xml: await live(all[1].client) }).toEqual({ done, xml: await live(all[0].client) })
        const xml = await valid(all[0].client, file, done)
        expect({ done, xml: await valid(all[1].client, file, done) }).toEqual({ done, xml })
      }
      for (const x of all) (x.collab.close(), x.client.destroy())
    }
  }, 600_000)
})
