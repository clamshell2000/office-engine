/** A shape in `mc:AlternateContent` has one id, the Choice's, whatever its Fallback says (#1164) */
import { expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { DocComment } from '../src/core/comments'
import { BlobSource } from '../src/core/source'
import type { ShapeClip, ShapeOp, SlideModel } from '../src/core/pptx/types'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { ZipArchive } from '../src/core/zip'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const EMU = 9525
const xfrm = (x: number, y: number, tag = 'a:xfrm') => `<${tag}><a:off x="${x * EMU}" y="${y * EMU}"/><a:ext cx="${100 * EMU}" cy="${50 * EMU}"/></${tag}>`
const sp = (cNvPr: string, x: number) => `<p:sp><p:nvSpPr>${cNvPr}<p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>${xfrm(x, 100)}<a:prstGeom prst="rect"/><a:solidFill><a:srgbClr val="00FF00"/></a:solidFill></p:spPr></p:sp>`
const chart = `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="7" name="Newer chart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>${xfrm(300, 100, 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/drawing/2014/chartex"/></a:graphic></p:graphicFrame>`
const wrapped = (fallback: string) =>
  `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">${chart}</mc:Choice><mc:Fallback>${sp(fallback, 300)}</mc:Fallback></mc:AlternateContent>`
/** what a Fallback may say of the shape's id */
const FALLBACKS = { 'no id': '<p:cNvPr name="F"/>', 'the id 0': '<p:cNvPr id="0" name=""/>', 'the id of another shape': '<p:cNvPr id="2" name="F"/>', 'its own id': '<p:cNvPr id="7" name="F"/>' }

const S = sp('<p:cNvPr id="2" name="S"/>', 0)
const T = sp('<p:cNvPr id="3" name="T"/>', 500)

function deck(tree: string, more: Record<string, string> = {}) {
  const z = { ...SAMPLE }
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + tree + xml.slice(xml.indexOf('</p:spTree>')))
  for (const [path, text] of Object.entries(more)) z[path] = strToU8(text)
  return new Blob([zipSync(z) as BlobPart])
}

async function open(fallback: string) {
  const engine = new Engine(() => undefined)
  await engine.open(deck(S + wrapped(fallback) + T), { name: 'a.pptx' })
  return {
    engine,
    model: async () => (await engine.call('pptx.slide', [0])) as SlideModel,
    run: async (...ops: ShapeOp[]) => (await engine.call('pptx.shapes', [0, ops])) as SlideModel,
    saved: async () => (await ZipArchive.open(new BlobSource((await engine.call('save', [])) as Blob))).text('ppt/slides/slide1.xml'),
  }
}
const tops = (m: SlideModel) => m.els.map((e) => e.top)

for (const [what, fallback] of Object.entries(FALLBACKS)) {
  test(`the view names the element as the editor does, with a Fallback of ${what} (#1164)`, async () => {
    const d = await open(fallback)
    expect(tops(await d.model())).toEqual([2, 7, 3])

    const moved = await d.run({ op: 'xfrm', top: 7, box: { x: 40, y: 300, w: 120, h: 60 } })
    expect(await d.saved()).toContain(`<a:off x="${40 * EMU}" y="${300 * EMU}"/>`)
    // (the Fallback, which this reader shows, is where the frame now is)
    expect(tops(moved)).toEqual([2, 7, 3])
    expect(moved.els[1].box).toMatchObject({ x: 40, y: 300, w: 120, h: 60 })
    expect([moved.els[0].box.x, moved.els[2].box.x]).toEqual([0, 500])

    expect(tops(await d.run({ op: 'order', top: 7, to: 'front' }))).toEqual([2, 3, 7])

    const two = await d.run({ op: 'duplicate', top: 7, dx: 10, dy: 10 })
    expect(two.els.length).toBe(4)
    const copy = tops(two)[3]!
    expect([2, 3, 7, 0, undefined]).not.toContain(copy)

    const clip = (await d.engine.call('pptx.copy', [0, [7]])) as ShapeClip
    const three = await d.run({ op: 'paste', clip })
    expect(new Set(tops(three)).size).toBe(5)

    const grouped = await d.run({ op: 'group', tops: [7, copy] })
    expect(grouped.els.length).toBe(5)

    const gone = await d.run({ op: 'delete', top: tops(three)[4]! })
    expect(gone.els.length).toBe(4)
  })

  test(`the element is deleted, with a Fallback of ${what} (#1164)`, async () => {
    const d = await open(fallback)
    expect(tops(await d.run({ op: 'delete', top: 7 }))).toEqual([2, 3])
    expect(await d.saved()).not.toContain('AlternateContent')
    await d.engine.call('pptx.undo', [false])
    expect(tops(await d.model())).toEqual([2, 7, 3])
  })
}

test('two people in a room name it by the same id (#1164)', async () => {
  const hub = new CollabHub()
  const join = async (name: string) => {
    const client = await DocumentClient.open(deck(S + wrapped(FALLBACKS['the id of another shape']) + T), { worker: false, name: 'a.pptx' })
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub), room: 'r', user: { name } }) }
  }
  const [a, b] = [await join('Ann'), await join('Bob')]
  const settle = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      await Promise.all([a, b].map((c) => c.collab.session.idle()))
      if ([a, b].every((c) => c.collab.pending === 0 && c.collab.status === 'live') && a.collab.session.rev === b.collab.session.rev) return
    }
    throw new Error('did not settle')
  }
  await settle()
  await a.client.call('pptx.shapes', 0, [{ op: 'xfrm', top: 7, box: { x: 40, y: 300, w: 120, h: 60 } }])
  await settle()
  await b.client.call('pptx.shapes', 0, [{ op: 'delete', top: 7 }])
  await settle()
  for (const c of [a, b]) expect(tops((await c.client.call('pptx.slide', 0)) as SlideModel)).toEqual([2, 3])
})

test("a comment is at its shape, not at a Fallback that says the shape's id (#1164)", async () => {
  const ns = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main"'
  const comment = `<p188:cmLst ${ns}><p188:cm id="{CCCCCCCC-0000-4000-8000-000000000001}" authorId="{AAAAAAAA-0000-4000-8000-000000000001}" created="2026-01-02T03:04:05.000"><ac:deMkLst xmlns:ac="http://schemas.microsoft.com/office/drawing/2013/main/command" xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"><pc:docMk/><pc:sldMk cId="1" sldId="256"/><ac:spMk id="2" creationId="{DDDDDDDD-0000-4000-8000-000000000001}"/></ac:deMkLst><p188:pos x="0" y="0"/><p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>here</a:t></a:r></a:p></p188:txBody></p188:cm></p188:cmLst>`
  const rels = strFromU8(SAMPLE['ppt/slides/_rels/slide1.xml.rels']).replace('</Relationships>', '<Relationship Id="rIdCm" Type="http://schemas.microsoft.com/office/2018/10/relationships/comments" Target="../comments/modernComment_1_1.xml"/></Relationships>')
  const engine = new Engine(() => undefined)
  await engine.open(deck(wrapped(FALLBACKS['the id of another shape']) + S, { 'ppt/slides/_rels/slide1.xml.rels': rels, 'ppt/comments/modernComment_1_1.xml': comment }), { name: 'a.pptx' })
  const [c] = (await engine.call('comments.list', [])) as DocComment[]
  expect(c.at).toMatchObject({ x: 0, y: 100 })
})

test('an empty Fallback before a shape does not hide it from its comment (#1164)', async () => {
  const ns = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main"'
  const comment = `<p188:cmLst ${ns}><p188:cm id="{CCCCCCCC-0000-4000-8000-000000000001}" authorId="{AAAAAAAA-0000-4000-8000-000000000001}" created="2026-01-02T03:04:05.000"><ac:deMkLst xmlns:ac="http://schemas.microsoft.com/office/drawing/2013/main/command" xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"><pc:docMk/><pc:sldMk cId="1" sldId="256"/><ac:spMk id="2" creationId="{DDDDDDDD-0000-4000-8000-000000000001}"/></ac:deMkLst><p188:pos x="0" y="0"/><p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>here</a:t></a:r></a:p></p188:txBody></p188:cm></p188:cmLst>`
  const rels = strFromU8(SAMPLE['ppt/slides/_rels/slide1.xml.rels']).replace('</Relationships>', '<Relationship Id="rIdCm" Type="http://schemas.microsoft.com/office/2018/10/relationships/comments" Target="../comments/modernComment_1_1.xml"/></Relationships>')
  const empty = wrapped(FALLBACKS['its own id']).replace(/<mc:Fallback>.*<\/mc:Fallback>/, '<mc:Fallback/>')
  const engine = new Engine(() => undefined)
  await engine.open(deck(empty + sp('<p:cNvPr id="2" name="S"/>', 200) + wrapped(FALLBACKS['its own id']), { 'ppt/slides/_rels/slide1.xml.rels': rels, 'ppt/comments/modernComment_1_1.xml': comment }), { name: 'a.pptx' })
  const [c] = (await engine.call('comments.list', [])) as DocComment[]
  expect(c.at).toMatchObject({ x: 200, y: 100 })
})
