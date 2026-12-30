/**
 * What is copied, duplicated, moved or deleted is whole, and keeps what belongs to it.
 */
import { describe, expect, test } from 'bun:test'
import { decode, encode } from '../src/collab/codec'
import type { PresentationMeta, ShapeClip, ShapeOp, SlideModel, SlideOp } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'
import { writeZip, type PartData } from '../src/core/zipwrite'
import { unzipBlob } from './package-closed'
import { buildDeck, chart, cxn, group, relsXml, slideXml, sp, type Deck } from './pptx-delete-deck'
import { assertPresentationValid } from './pptx-valid'

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const CT = 'application/vnd.openxmlformats-officedocument.'

async function open(file: Blob | Deck) {
  if (!(file instanceof Blob)) file = await buildDeck(file)
  const engine = new Engine(() => {})
  const info = await engine.open(file, { name: 'a.pptx' })
  const meta = info.pptx!
  const d = {
    engine,
    file,
    meta,
    model: async (i = 0) => (await engine.call('pptx.slide', [i])) as SlideModel,
    slides: async (op: SlideOp) => Object.assign(meta, (await engine.call('pptx.slides', [op])) as PresentationMeta),
    shapes: (i: number, ...ops: ShapeOp[]) => engine.call('pptx.shapes', [i, ops]) as Promise<SlideModel>,
    copy: async (i: number, tops: number[]) => decode<ShapeClip>(encode(await engine.call('pptx.copy', [i, tops]))),
    paste: (i: number, clip: ShapeClip, dx = 0, dy = 0) => d.shapes(i, { op: 'paste', clip, dx, dy }),
    undo: (redo = false) => engine.call('pptx.undo', [redo]),
    /** the file as saved, which is one PowerPoint opens */
    save: async () => {
      const out = (await engine.call('save', [])) as Blob
      await assertPresentationValid(out, file as Blob)
      return out
    },
    part: async (path = 'ppt/slides/slide1.xml') => new TextDecoder().decode((await unzipBlob(await d.save()))[path]),
  }
  return d
}

/** the file with parts written over */
async function withParts(file: Blob, parts: Record<string, string>): Promise<Blob> {
  const out = new Map<string, PartData>(Object.entries(await unzipBlob(file)))
  for (const [path, xml] of Object.entries(parts)) out.set(path, xml)
  return writeZip(out)
}

const titled = (title: string, value: number) =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="${C}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${R}"><c:chart><c:title><c:tx><c:rich><a:bodyPr/><a:p><a:r><a:t>${title}</a:t></a:r></a:p></c:rich></c:tx></c:title><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>${value}</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart><c:catAx><c:axId val="1"/><c:crossAx val="2"/></c:catAx><c:valAx><c:axId val="2"/><c:crossAx val="1"/></c:valAx></c:plotArea></c:chart></c:chartSpace>`

describe('#1264: nothing kept of a part by its name outlives it', () => {
  const deck = (): Deck => ({
    els: [[2, chart(2, 'rIdC')]],
    rels: [['rIdC', 'chart', '../charts/chart1.xml']],
    parts: { 'ppt/charts/chart1.xml': titled('Revenue', 5) },
    types: { 'ppt/charts/chart1.xml': CT + 'drawingml.chart+xml' },
  })
  const chartOf = async (d: Awaited<ReturnType<typeof open>>, i: number) => {
    const found = (await d.model(i)).els.flatMap((e) => (e.t === 'chart' ? [e.model] : []))
    return { keys: found.map((m) => m.key), text: JSON.stringify(found.map((m) => m.title)) }
  }

  /** slide 1 with the revenue chart, slide 2 with the costs chart */
  const two = async () => {
    const d = deck()
    d.parts['ppt/charts/chart2.xml'] = titled('Costs', 90)
    d.types['ppt/charts/chart2.xml'] = CT + 'drawingml.chart+xml'
    const file = await buildDeck(d)
    const rels = new TextDecoder().decode((await unzipBlob(file))['ppt/slides/_rels/slide2.xml.rels'])
    const layout = /Target="([^"]*slideLayout[^"]*)"/.exec(rels)![1]
    return open(await withParts(file, {
      'ppt/slides/slide2.xml': slideXml(chart(2, 'rIdC')),
      'ppt/slides/_rels/slide2.xml.rels': relsXml([['rIdL', 'slideLayout', layout], ['rIdC', 'chart', '../charts/chart2.xml']]),
    }))
  }

  test('a duplicated slide under the freed names of a deleted one shows its own chart', async () => {
    const d = await two()
    const costs = await chartOf(d, 1)
    expect(costs.text).toContain('Costs')
    await d.slides({ op: 'delete', index: 1 })
    await d.slides({ op: 'duplicate', index: 0 })
    const now = await chartOf(d, 1)
    expect(now.text).toContain('Revenue')
    // (a view draws one picture for one key)
    expect(now.keys).not.toEqual(costs.keys)
  })

  test('the same for a chart duplicated alone', async () => {
    const d = await two()
    await chartOf(d, 1)
    await d.slides({ op: 'delete', index: 1 })
    await d.shapes(0, { op: 'duplicate', top: 2 })
    expect((await chartOf(d, 0)).text).not.toContain('Costs')
  })

  test('the same after Undo and Redo of the steps', async () => {
    const d = await open(deck())
    await d.slides({ op: 'duplicate', index: 0 })
    const first = await chartOf(d, 1)
    await d.undo()
    await d.undo(true)
    expect((await chartOf(d, 1)).text).toContain('Revenue')
    await d.undo()
    await d.shapes(0, { op: 'duplicate', top: 2 })
    expect((await chartOf(d, 0)).text).toBe(JSON.stringify(Array(2).fill(JSON.parse(first.text)[0])))
  })
})

describe('#1347: the id of a new slide', () => {
  test('stays below the limit when the file holds the highest one', async () => {
    const file = await buildDeck({ els: [], rels: [], parts: {}, types: {} })
    const xml = new TextDecoder().decode((await unzipBlob(file))['ppt/presentation.xml'])
    const d = await open(await withParts(file, { 'ppt/presentation.xml': xml.replace(/(<p:sldId id=")\d+/, '$12147483647') }))
    await d.slides({ op: 'duplicate', index: 0 })
    await d.slides({ op: 'add', after: 0 })
    const ids = [...(await d.part('ppt/presentation.xml')).matchAll(/<p:sldId id="(\d+)"/g)].map((m) => Number(m[1]))
    expect(ids).toHaveLength(new Set(ids).size)
    expect(Math.max(...ids)).toBe(2147483647)
    expect(Math.min(...ids)).toBeGreaterThanOrEqual(256)
  })
})

describe('#1269: a deck without slides', () => {
  const none = async () => {
    const file = await buildDeck({ els: [], rels: [], parts: {}, types: {} })
    const xml = new TextDecoder().decode((await unzipBlob(file))['ppt/presentation.xml'])
    return open(await withParts(file, { 'ppt/presentation.xml': xml.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, '') }))
  }

  test('gets a title slide as its first, which Undo takes back and Redo puts there again', async () => {
    const d = await none()
    expect(d.meta.count).toBe(0)
    await d.slides({ op: 'add', after: -1 })
    expect(d.meta.count).toBe(1)
    expect(await d.part(d.meta.slides[0].path)).toContain('type="ctrTitle"')
    const back = (await d.undo()) as { meta: PresentationMeta; model?: SlideModel }
    expect([back.meta.count, back.model]).toEqual([0, undefined])
    await d.undo(true)
    expect(await d.part(d.meta.slides[0]?.path ?? '')).toContain('type="ctrTitle"')
    // (the list of slides is after the lists of the masters)
    expect(await d.part('ppt/presentation.xml')).toMatch(/<\/p:sldMasterIdLst>(<p:(notes|handout)MasterIdLst>.*?<\/p:\w+>)*<p:sldIdLst>/s)
  })

  test('says that there is no PDF of nothing, and has no titles', async () => {
    const d = await none()
    expect(await d.engine.call('pptx.titles', [])).toEqual([])
    await expect(d.engine.call('pdf', [{}])).rejects.toThrow('no slides')
  })
})

/** the ids of a slide's shapes by name, and the ends of its connectors, as the saved file has them */
const shapesOf = (xml: string) => ({
  ids: [...xml.matchAll(/<p:cNvPr id="(\d+)" name="([^"]*)"/g)].filter((m) => m[1] !== '1').map((m) => Number(m[1])),
  joins: [...xml.matchAll(/<p:cxnSp>[\s\S]*?<\/p:cxnSp>/g)].map((m) => [...m[0].matchAll(/<a:(?:st|end)Cxn id="(\d+)"/g)].map((e) => Number(e[1]))),
})
/** two boxes and the connector between them, alone or in a group */
const joined = (grouped: boolean): Deck => {
  const els = sp(2, 'Order') + sp(3, 'Invoice') + cxn(4, 2, 3)
  return { els: grouped ? [[5, group(5, els)]] : [[2, sp(2, 'Order')], [3, sp(3, 'Invoice')], [4, cxn(4, 2, 3)]], rels: [], parts: {}, types: {} }
}

describe('#1350: a connector copied with its shapes is joined to the copies', () => {
  for (const grouped of [true, false]) {
    test(`duplicated ${grouped ? 'as a group' : 'as three shapes selected together'}`, async () => {
      const d = await open(joined(grouped))
      await d.shapes(0, ...(grouped ? [5] : [2, 3, 4]).map((top): ShapeOp => ({ op: 'duplicate', top, dx: 40, dy: 40 })))
      const { ids, joins } = shapesOf(await d.part())
      expect(new Set(ids).size).toBe(ids.length)
      expect(joins).toHaveLength(2)
      expect(joins).toContainEqual([2, 3])
      const copy = joins.find((j) => j[0] !== 2)!
      expect(copy.every((id) => ids.includes(id) && id > (grouped ? 5 : 4))).toBe(true)
      expect(copy[0]).not.toBe(copy[1])
    })
  }

  test('duplicated or pasted alone it lets go', async () => {
    const d = await open(joined(false))
    await d.shapes(0, { op: 'duplicate', top: 4 })
    await d.paste(0, await d.copy(0, [4, 2]))
    const { joins } = shapesOf(await d.part())
    expect(joins[0]).toEqual([2, 3])
    expect(joins.map((j) => j.length).sort()).toEqual([0, 1, 2])
  })
})

describe('#1396: a connector moved or resized away lets go', () => {
  const at = (x: number, y = 400): ShapeOp => ({ op: 'xfrm', top: 4, box: { x, y, w: 90, h: 60 } })
  const box = (top: number, x: number): ShapeOp => ({ op: 'xfrm', top, box: { x, y: 500, w: 90, h: 60 } })
  const cases: [string, ShapeOp[], number[]][] = [
    ['moved alone', [at(50)], []],
    ['moved with one of its boxes', [at(50), box(2, 10)], [2]],
    ['moved with both', [at(50), box(2, 10), box(3, 200)], [2, 3]],
    ['not moved, one of its boxes is', [box(2, 10)], [2, 3]],
  ]
  for (const [what, ops, joins] of cases) {
    test(what, async () => {
      const d = await open(joined(false))
      await d.shapes(0, ...ops)
      expect(shapesOf(await d.part()).joins).toEqual([joins])
      await d.undo()
      expect(shapesOf(await d.part()).joins).toEqual([[2, 3]])
    })
  }

  test('named where it stands already it stays joined, and a group moved keeps its own joined', async () => {
    const d = await open(joined(false))
    const px = (emu: number) => emu / 9525
    await d.shapes(0, { op: 'xfrm', top: 4, box: { x: px(400000), y: px(360000), w: px(900000), h: px(600000) } })
    expect(shapesOf(await d.part()).joins).toEqual([[2, 3]])
    const g = await open(joined(true))
    await g.shapes(0, { op: 'xfrm', top: 5, box: { x: 300, y: 300, w: 200, h: 100 } })
    expect(shapesOf(await g.part()).joins).toEqual([[2, 3]])
  })
})
