/**
 * The animations of shapes that are copied, cut, duplicated and typed in (#1395, #1349).
 */
import { describe, expect, test } from 'bun:test'
import { decode, encode } from '../src/collab/codec'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { PParaSpec, PresentationMeta, ShapeClip, ShapeOp, SlideModel, SlideOp } from '../src/core/pptx/types'
import { openSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'
import { unzipBlob } from './package-closed'
import { after, bld, buildDeck, click, effect, group, mainSeq, mediaNode, onClickOf, para, pic, root, sp, type Deck } from './pptx-delete-deck'
import { assertPresentationValid } from './pptx-valid'

async function open(file: Blob | Deck) {
  if (!(file instanceof Blob)) file = await buildDeck(file)
  const engine = new Engine(() => {})
  const info = await engine.open(file, { name: 'a.pptx' })
  const meta = info.pptx!
  const d = {
    engine,
    meta,
    model: async (i = 0) => (await engine.call('pptx.slide', [i])) as SlideModel,
    slides: async (op: SlideOp) => Object.assign(meta, (await engine.call('pptx.slides', [op])) as PresentationMeta),
    shapes: (i: number, ...ops: ShapeOp[]) => engine.call('pptx.shapes', [i, ops]) as Promise<SlideModel & { pasteLeft?: boolean }>,
    copy: async (i: number, tops: number[]) => decode<ShapeClip>(encode(await engine.call('pptx.copy', [i, tops]))),
    paste: (i: number, clip: ShapeClip) => d.shapes(i, { op: 'paste', clip }),
    cut: async (i: number, tops: number[]) => {
      const clip = await d.copy(i, tops)
      await d.shapes(i, ...tops.map((top): ShapeOp => ({ op: 'delete', top })))
      return clip
    },
    type: async (i: number, sid: number, lines: (string | number)[]) => {
      // (a number: the paragraph that was there, a text: one written now, with the properties of the first)
      const was = (await d.model(i)).els.find((e) => e.t === 'shape' && e.sid === sid) as Extract<SlideModel['els'][number], { t: 'shape' }>
      const paras: PParaSpec[] = lines.map((l) => (typeof l === 'number' ? { k: was.text!.paras[l].k ?? l, runs: was.text!.paras[l].runs.map((r) => ({ text: r.text ?? '', src: r.src })) } : { k: 0, runs: [{ text: l, src: [0, 0] }] }))
      await engine.call('pptx.setText', [i, sid, paras, undefined, true])
    },
    undo: (redo = false) => engine.call('pptx.undo', [redo]),
    part: async (path = 'ppt/slides/slide1.xml') => {
      const out = (await engine.call('save', [])) as Blob
      await assertPresentationValid(out, file as Blob)
      return new TextDecoder().decode((await unzipBlob(out))[path])
    },
  }
  return d
}

/** the effects of a slide in order: the shape, how it starts, and its paragraph */
const effects = (xml: string) =>
  [...xml.matchAll(/nodeType="(clickEffect|withEffect|afterEffect)"[\s\S]*?<p:spTgt spid="(\d+)"(?:\/>|>(?:<p:txEl><p:pRg st="(\d+)" end="(\d+)"\/>)?)/g)].map(
    (m) => `${m[2]}${m[3] === undefined ? '' : `:${m[3]}`} ${m[1].replace('Effect', '')}`,
  )
/** how often something is clicked through the main sequence */
const clicks = (xml: string) => (xml.match(/<p:cond delay="indefinite"\/>/g) ?? []).length
const built = (xml: string) => [...xml.matchAll(/<p:bldP spid="(\d+)"/g)].map((m) => Number(m[1]))
const byName = (xml: string, name: string) => Number(new RegExp(`<p:cNvPr id="(\\d+)" name="${name}"`).exec(xml)![1])

const deck = (timing: string, ...els: [number, string][]): Deck => ({ els, timing, rels: [], parts: {}, types: {} })
/** block 2 comes on a click and goes with the next one, block 3 comes between */
const blocks = () =>
  deck(
    root(mainSeq(click(after(0, effect(2, 'clickEffect'), effect(3, 'withEffect'))), click(after(0, effect(3, 'clickEffect'))), click(after(0, effect(2, 'clickEffect', '', 1))))) + bld([2], [3]),
    [2, sp(2)],
    [3, sp(3)],
  )

describe('#1395: cut and paste bring the animations along', () => {
  test('a cut pasted back on the slide has them where they were', async () => {
    const d = await open(blocks())
    const had = effects(await d.part())
    const pasted = await d.paste(0, await d.cut(0, [2]))
    expect(pasted.pasteLeft).toBeUndefined()
    const xml = await d.part()
    const id = byName(xml, 's2')
    expect(id).not.toBe(2)
    expect(effects(xml)).toEqual(had.map((e) => e.replace(/^2 /, `${id} `)))
    await d.undo()
    await d.undo()
    expect(effects(await d.part())).toEqual(had)
  })

  test('a copy pasted beside it comes on clicks of its own after them', async () => {
    const d = await open(blocks())
    const had = effects(await d.part())
    await d.paste(0, await d.copy(0, [2]))
    const xml = await d.part()
    const id = Math.max(...[...xml.matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => Number(m[1])))
    expect(effects(xml)).toEqual([...had, `${id} click`, `${id} click`])
    expect(built(xml).sort((a, b) => a - b)).toEqual([2, 3, id])
    await d.undo()
    expect(effects(await d.part())).toEqual(had)
  })

  test('pasted on a slide with none they come with it, into another deck too', async () => {
    const d = await open(blocks())
    const clip = await d.cut(0, [2, 3])
    const other = await open(deck('', [2, sp(2, 'there')]))
    await other.paste(0, clip)
    const xml = await other.part()
    expect(effects(xml).map((e) => e.split(' ')[1])).toEqual(['click', 'with', 'click', 'click'])
    expect(new Set(effects(xml).map((e) => e.split(' ')[0])).size).toBe(2)
    expect(effects(xml).some((e) => e.startsWith('2 '))).toBe(false)
    expect(clicks(xml)).toBe(3)
    expect(built(xml)).toHaveLength(2)
  })

  test('what starts on a click of another shape does not come, and it is said', async () => {
    const d = await open(deck(root(mainSeq(click(after(0, effect(2, 'clickEffect')))), onClickOf(3, click(after(0, effect(2, 'clickEffect', '', 1))))) + bld([2]), [2, sp(2)], [3, sp(3)]))
    const clip = await d.copy(0, [2])
    const other = await open(deck('', [9, sp(9)]))
    const m = await other.paste(0, clip)
    expect(m.pasteLeft).toBe(true)
    const xml = await other.part()
    expect(effects(xml)).toHaveLength(1)
    expect(xml).not.toContain('interactiveSeq')
    // (with its trigger it comes)
    const both = await other.paste(0, await d.copy(0, [2, 3]))
    expect(both.pasteLeft).toBeUndefined()
    expect(await other.part()).toContain('interactiveSeq')
  })

  test('a cut pasted back has those too', async () => {
    const d = await open(deck(root(onClickOf(3, click(after(0, effect(2, 'clickEffect'))))) + bld([2]), [2, sp(2)], [3, sp(3)]))
    const m = await d.paste(0, await d.cut(0, [2]))
    expect(m.pasteLeft).toBeUndefined()
    const xml = await d.part()
    expect(effects(xml)).toEqual([`${byName(xml, 's2')} click`])
  })

  test('the playing of a film comes with it', async () => {
    const film: Deck = { ...deck(root(mediaNode(2, 'video')), [2, pic(2, 'rIdP')]), rels: [['rIdP', 'image', '../media/p.png']], parts: { 'ppt/media/p.png': 'png' } }
    const d = await open(film)
    const clip = await d.copy(0, [2])
    const other = await open(deck('', [9, sp(9)]))
    await other.paste(0, clip)
    expect(await other.part()).toMatch(/<p:video><p:cMediaNode[\s\S]*?<p:spTgt spid="\d+"/)
  })

  test('a duplicated shape and a duplicated group have them too', async () => {
    const d = await open(blocks())
    await d.shapes(0, { op: 'duplicate', top: 2 }, { op: 'duplicate', top: 3 })
    const xml = await d.part()
    expect(effects(xml)).toHaveLength(8)
    expect(built(xml)).toHaveLength(4)
    const g = await open(deck(root(mainSeq(click(after(0, effect(5, 'clickEffect'), effect(2, 'withEffect'))))), [5, group(5, sp(2))]))
    await g.shapes(0, { op: 'duplicate', top: 5 })
    const two = effects(await g.part())
    expect(two).toHaveLength(4)
    expect(new Set(two.map((e) => e.split(' ')[0])).size).toBe(4)
  })
})

/** a list of three lines, each on a click of its own */
const list = () => {
  const lines = ['First line', 'Second line', 'Third line']
  const xml = sp(2).replace(/<a:p>[\s\S]*<\/a:p>/, lines.map((l) => `<a:p><a:r><a:rPr lang="en-US"/><a:t>${l}</a:t></a:r></a:p>`).join(''))
  return deck(root(mainSeq(...[0, 1, 2].map((i) => click(after(0, effect(2, 'clickEffect', para(i))))))) + bld([2, 'p']), [2, xml])
}
const paras = (xml: string) => effects(xml).map((e) => Number(e.split(/[: ]/)[1]))

describe('#1349: the animations follow the paragraphs', () => {
  const cases: [string, (string | number)[], number[]][] = [
    ['a line put first', ['New line', 0, 1, 2], [0, 1, 2, 3]],
    ['a line put between', [0, 'New line', 1, 2], [0, 1, 2, 3]],
    ['a line put last', [0, 1, 2, 'New line'], [0, 1, 2, 3]],
    ['two lines pasted', [0, 'New', 'Newer', 1, 2], [0, 1, 2, 3, 4]],
    ['a line split', ['First', 'line', 1, 2], [0, 1, 2, 3]],
    ['the first line taken out', [1, 2], [0, 1]],
    ['the second line taken out', [0, 2], [0, 1]],
    ['two lines joined', ['First lineSecond line', 2], [0, 1]],
    ['all but one taken out', [2], [0]],
  ]
  for (const [what, lines, want] of cases) {
    test(what, async () => {
      const d = await open(list())
      await d.type(0, 2, lines)
      const xml = await d.part()
      expect(paras(xml)).toEqual(want)
      expect(clicks(xml)).toBe(want.length)
      expect(built(xml)).toEqual([2])
      await d.undo()
      expect(paras(await d.part())).toEqual([0, 1, 2])
      await d.undo(true)
      expect(paras(await d.part())).toEqual(want)
    })
  }

  test('typed in step by step', async () => {
    const d = await open(list())
    await d.type(0, 2, ['', 0, 1, 2])
    await d.type(0, 2, ['New', 1, 2, 3])
    await d.type(0, 2, ['New line', 1, 2, 3])
    expect(paras(await d.part())).toEqual([0, 1, 2, 3])
  })

  test('a text whose lines come together keeps its one effect', async () => {
    const d = await open(deck(root(mainSeq(click(after(0, effect(2, 'clickEffect'))))) + bld([2]), [2, sp(2)]))
    await d.type(0, 2, ['more', 0, 1])
    expect(effects(await d.part())).toEqual(['2 click'])
  })
})

describe('in a room the animations are the same in every copy', () => {
  const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
  async function settle(cs: Collab[]) {
    for (let i = 0; i < 300; i++) {
      await sleep(10)
      await Promise.all(cs.map((c) => c.session.idle()))
      if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  const slide = async (client: DocumentClient) =>
    new TextDecoder().decode(await (await ZipArchive.open(await openSource(await client.call('save')))).bytes('ppt/slides/slide1.xml'))
  const room = async (of: Deck = list()) => {
    const hub = new CollabHub()
    const file = await buildDeck(of)
    const join = async (name: string) => {
      const client = await DocumentClient.open(file, { worker: false })
      const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 3), room: 'r', user: { name } })
      await settle([collab])
      return { client, collab }
    }
    return { a: await join('Ann'), b: await join('Bob'), join }
  }
  const lines = async (client: DocumentClient, sid = 2) => ((await client.call('pptx.slide', 0)).els.find((e) => e.t === 'shape' && e.sid === sid) as any).text.paras as { k?: number; runs: { text?: string; src?: [number, number] }[] }[]

  /** the slide as a copy holds it, before a save leaves anything out */
  const live = (client: DocumentClient) => (client as unknown as { engine: { pptx: { pkg: { text(p: string): Promise<string> } } } }).engine.pptx.pkg.text('ppt/slides/slide1.xml')
  const end = (...xs: { client: DocumentClient; collab: Collab }[]) => xs.forEach((x) => (x.collab.close(), x.client.destroy()))
  const spec = async (client: DocumentClient) => (await lines(client)).map((p, k): PParaSpec => ({ k: p.k ?? k, runs: p.runs.map((r) => ({ text: r.text ?? '', src: r.src })) }))
  const same = async (a: DocumentClient, b: DocumentClient) => {
    const xml = await slide(a)
    expect(await slide(b)).toBe(xml)
    return xml
  }

  test('of two lines that say the same, one taken out, the same in every copy', async () => {
    const { a, b } = await room(pairs(['same', 'same', 'last'], [1, 2]))
    const was = await spec(a.client)
    await a.client.call('pptx.setText', 0, 2, was.slice(1))
    await settle([a.collab, b.collab])
    expect(effects(await same(a.client, b.client))).toEqual(['2:0 click', '2:0 with', '2:1 click', '2:1 with'])
    end(a, b)
  }, 30_000)

  for (const gone of [0, 1, 2]) {
    test(`line ${gone} taken out, then given back after another changed the animations: its own effect or none`, async () => {
      const { a, b } = await room(list())
      const was = await spec(a.client)
      await a.client.call('pptx.setText', 0, 2, was.filter((_, i) => i !== gone))
      await settle([a.collab, b.collab])
      await b.client.call('pptx.shapes', 0, [{ op: 'duplicate', top: 2 }])
      await settle([a.collab, b.collab])
      await a.client.call('pptx.undo', false)
      await settle([a.collab, b.collab])
      const xml = await same(a.client, b.client)
      expect(await lines(a.client)).toHaveLength(3)
      expect(effects(xml).filter((e) => e.startsWith('2:')).map((e) => Number(e.split(/[: ]/)[1]))).toEqual([0, 1, 2].filter((i) => i !== gone))
      end(a, b)
    }, 30_000)
  }

  test('a paste taken back after another changed the animations leaves nothing of it, and comes back with them', async () => {
    const { a, b } = await room(list())
    const clip = decode<ShapeClip>(encode(await a.client.call('pptx.copy', 0, [2])))
    await a.client.call('pptx.shapes', 0, [{ op: 'paste', clip }])
    await settle([a.collab, b.collab])
    const id = Math.max(...[...(await live(a.client)).matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => Number(m[1])))
    const was = await spec(b.client)
    await b.client.call('pptx.setText', 0, 2, [...was, { k: 0, runs: [{ text: 'New', src: [0, 0] }] }])
    await settle([a.collab, b.collab])
    await a.client.call('pptx.undo', false)
    await settle([a.collab, b.collab])
    for (const x of [a, b]) expect(await live(x.client)).not.toContain(`spid="${id}"`)
    expect(effects(await same(a.client, b.client))).toHaveLength(4)
    await a.client.call('pptx.undo', true)
    await settle([a.collab, b.collab])
    const xml = await same(a.client, b.client)
    expect(effects(xml).filter((e) => e.startsWith(`${id}:`))).toHaveLength(3)
    expect(built(xml).sort((x, y) => x - y)).toEqual([2, id])
    end(a, b)
  }, 30_000)

  test('a line typed by one while the other pastes the list, then both taken back', async () => {
    const { a, b, join } = await room()
    const had = await slide(a.client)
    const spec = (await lines(a.client)).map((p, k): PParaSpec => ({ k: p.k ?? k, runs: p.runs.map((r) => ({ text: r.text ?? '', src: r.src })) }))
    const clip = decode<ShapeClip>(encode(await b.client.call('pptx.copy', 0, [2])))
    await Promise.all([
      a.client.call('pptx.setText', 0, 2, [{ k: 0, runs: [{ text: 'New line', src: [0, 0] }] }, ...spec]),
      b.client.call('pptx.shapes', 0, [{ op: 'paste', clip }]),
    ])
    await settle([a.collab, b.collab])
    const xml = await slide(a.client)
    expect(await slide(b.client)).toBe(xml)
    expect(effects(xml)).toHaveLength(7)
    const c = await join('Cid')
    await settle([a.collab, b.collab, c.collab])
    expect(await slide(c.client)).toBe(xml)
    await b.client.call('pptx.undo', false)
    await a.client.call('pptx.undo', false)
    await settle([a.collab, b.collab, c.collab])
    const back = await slide(a.client)
    expect(await slide(b.client)).toBe(back)
    expect(await slide(c.client)).toBe(back)
    expect(effects(back)).toEqual(effects(had))
    for (const x of [a, b, c]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 30_000)
})

/** a list of `lines`, each on a click of its own, with an effect on the click and one with it */
const pairs = (lines: string[], only?: number[]) => {
  const xml = sp(2).replace(/<a:p>[\s\S]*<\/a:p>/, lines.map((l) => `<a:p><a:r><a:rPr lang="en-US"/><a:t>${l}</a:t></a:r></a:p>`).join(''))
  const which = only ?? lines.map((_, i) => i)
  return deck(root(mainSeq(...which.map((i) => click(after(0, effect(2, 'clickEffect', para(i)), effect(2, 'withEffect', para(i))))))) + bld([2, 'p']), [2, xml])
}
/** the effects of each click of the main sequence, by paragraph */
const steps = (xml: string) => xml.split('<p:cond delay="indefinite"/>').slice(1).map((c) => effects(c).map((e) => `${e.split(/[: ]/)[1]} ${e.split(' ')[1]}`))

describe('#1349: what is left when lines go, and where the effects of new ones are', () => {
  test('the only animated line taken out leaves no empty list and no build entry', async () => {
    const d = await open(pairs(['A', 'B', 'C'], [1]))
    await d.type(0, 2, [0, 2])
    const xml = await d.part()
    expect(xml).not.toContain('<p:timing')
    await d.undo()
    expect(effects(await d.part())).toEqual(['2:1 click', '2:1 with'])
  })

  test('nor when a click on a shape started it', async () => {
    const lines = pairs(['A', 'B'], [0]).els[0]
    const d = await open(deck(root(mainSeq(click(after(0, effect(3, 'clickEffect')))), onClickOf(3, click(after(0, effect(2, 'clickEffect', para(1)))))) + bld([2, 'p'], [3]), lines, [3, sp(3)]))
    await d.type(0, 2, [0])
    const xml = await d.part()
    expect(xml).not.toContain('interactiveSeq')
    expect(built(xml)).toEqual([3])
  })

  test('a new line has its own click, with all that comes with it', async () => {
    for (const [lines, order] of [[[0, 'New', 1], [0, 1, 2]], [['New', 0, 1], [0, 1, 2]], [[0, 1, 'New'], [0, 1, 2]]] as [(number | string)[], number[]][]) {
      const d = await open(pairs(['A', 'B']))
      await d.type(0, 2, lines)
      expect(steps(await d.part())).toEqual(order.map((i) => [`${i} click`, `${i} with`]))
    }
  })

  test('and what follows its click in a group of its own', async () => {
    const two = (i: number) => click(after(0, effect(2, 'clickEffect', para(i))), after(500, effect(2, 'afterEffect', para(i))))
    const d = await open(deck(root(mainSeq(two(0), two(1))) + bld([2, 'p']), pairs(['A', 'B']).els[0]))
    await d.type(0, 2, [0, 'New', 1])
    expect(steps(await d.part())).toEqual([0, 1, 2].map((i) => [`${i} click`, `${i} after`]))
  })

  test('of two lines that say the same, each keeps what is its own', async () => {
    const d = await open(pairs(['same', 'same', 'last'], [1, 2]))
    await d.type(0, 2, [1, 2])
    expect(effects(await d.part())).toEqual(['2:0 click', '2:0 with', '2:1 click', '2:1 with'])
    const e = await open(pairs(['same', 'same', 'last'], [0, 2]))
    await e.type(0, 2, [1, 2])
    expect(effects(await e.part())).toEqual(['2:1 click', '2:1 with'])
  })
})

describe('#1395: what a click on a shape starts, where the shape is there', () => {
  const button = () => deck(root(mainSeq(click(after(0, effect(3, 'clickEffect')))), onClickOf(3, click(after(0, effect(2, 'clickEffect'))))) + bld([2], [3]), [2, sp(2)], [3, sp(3)])
  const onButton = (xml: string) => effects(xml.slice(xml.indexOf('interactiveSeq'))).map((e) => e.split(' ')[0])

  test('a duplicate has it, on further clicks of the same shape', async () => {
    const d = await open(button())
    const m = await d.shapes(0, { op: 'duplicate', top: 2 })
    expect(m.pasteLeft).toBeUndefined()
    const xml = await d.part()
    expect(xml.match(/interactiveSeq/g)).toHaveLength(1)
    const id = Math.max(...[...xml.matchAll(/<p:cNvPr id="(\d+)"/g)].map((x) => Number(x[1])))
    expect(onButton(xml)).toEqual(['2', `${id}`])
  })

  test('a copy pasted on the slide has it, one pasted elsewhere says that it has not', async () => {
    const d = await open(button())
    const clip = await d.copy(0, [2])
    expect((await d.paste(0, clip)).pasteLeft).toBeUndefined()
    expect((await d.paste(0, clip)).pasteLeft).toBeUndefined()
    expect(onButton(await d.part())).toHaveLength(3)
    // (another shape with that number)
    const other = await open(deck('', [3, sp(3, 'not the button')]))
    expect((await other.paste(0, clip)).pasteLeft).toBe(true)
    expect(await other.part()).not.toContain('interactiveSeq')
  })

  test('a cut pasted back and pasted once more has it both times', async () => {
    const d = await open(button())
    const clip = await d.cut(0, [2])
    expect((await d.paste(0, clip)).pasteLeft).toBeUndefined()
    expect((await d.paste(0, clip)).pasteLeft).toBeUndefined()
    expect(onButton(await d.part())).toHaveLength(2)
  })

  test('a duplicate that cannot have an effect says so', async () => {
    const both = effect(2, 'clickEffect').replace('</p:childTnLst></p:cTn></p:par>', '<p:set><p:cBhvr><p:cTn id="90" dur="1"/><p:tgtEl><p:spTgt spid="3"/></p:tgtEl></p:cBhvr></p:set></p:childTnLst></p:cTn></p:par>')
    const d = await open(deck(root(mainSeq(click(after(0, both)))) + bld([2]), [2, sp(2)], [3, sp(3)]))
    expect((await d.shapes(0, { op: 'duplicate', top: 2 })).pasteLeft).toBe(true)
  })
})
