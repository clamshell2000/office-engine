/**
 * What a pasted shape names outside of its slide comes along or is left out whole: a table style (#1338), a custom
 * show (#1348), a 3D model (#1270).
 */
import { describe, expect, test } from 'bun:test'
import { decode, encode } from '../src/collab/codec'
import type { ShapeClip, SlideModel } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'
import { writeZip, type PartData } from '../src/core/zipwrite'
import { unzipBlob } from './package-closed'
import { buildDeck, frame, sp, type Deck } from './pptx-delete-deck'
import { assertPresentationValid } from './pptx-valid'

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const text = (b: Uint8Array) => new TextDecoder().decode(b)

async function open(deck: Deck, patch: (parts: Map<string, PartData>) => unknown = () => {}) {
  const parts = new Map<string, PartData>(Object.entries(await unzipBlob(await buildDeck(deck))))
  patch(parts)
  const file = await writeZip(parts)
  const engine = new Engine(() => {})
  await engine.open(file, { name: 'a.pptx' })
  const d = {
    model: async () => (await engine.call('pptx.slide', [0])) as SlideModel,
    copy: async (tops: number[]) => decode<ShapeClip>(encode(await engine.call('pptx.copy', [0, tops]))),
    paste: async (clip: ShapeClip) => (await engine.call('pptx.shapes', [0, [{ op: 'paste', clip }]])) as SlideModel & { pasteLeft?: boolean },
    saved: async () => {
      const out = (await engine.call('save', [])) as Blob
      await assertPresentationValid(out, file)
      return Object.fromEntries(Object.entries(await unzipBlob(out)).map(([k, v]) => [k, text(v)]))
    },
  }
  return d
}
const empty = (): Deck => ({ els: [[9, sp(9)]], rels: [], parts: {}, types: {} })
const change = (parts: Map<string, PartData>, path: string, f: (xml: string) => string) => parts.set(path, f(text(parts.get(path) as Uint8Array)))

describe('#1338: a table brings its style', () => {
  const GUID = '{11111111-2222-3333-4444-555555555555}'
  const style = `<a:tblStyle styleId="${GUID}" styleName="House style"><a:wholeTbl><a:tcStyle><a:tcBdr/><a:fill><a:solidFill><a:srgbClr val="1F5C4D"/></a:solidFill></a:fill></a:tcStyle></a:wholeTbl></a:tblStyle>`
  const table = frame(2, `${A.replace('/main', '')}/table`, `<a:tbl><a:tblPr firstRow="1"><a:tableStyleId>${GUID}</a:tableStyleId></a:tblPr><a:tblGrid><a:gridCol w="900000"/></a:tblGrid><a:tr h="600000"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>cell</a:t></a:r></a:p></a:txBody><a:tcPr/></a:tc></a:tr></a:tbl>`)
  const styled = () =>
    open({ els: [[2, table]], rels: [], parts: {}, types: {} }, (parts) =>
      change(parts, 'ppt/tableStyles.xml', (x) => x.replace(/<a:tblStyleLst([^>]*?)\/?>(<\/a:tblStyleLst>)?/, `<a:tblStyleLst$1>${style}</a:tblStyleLst>`)),
    )
  const fill = async (d: Awaited<ReturnType<typeof open>>) => JSON.stringify((await d.model()).els.find((e) => e.t === 'table'))

  for (const had of [true, false]) {
    test(`into a deck ${had ? 'with' : 'without'} a list of styles`, async () => {
      const from = await styled()
      expect((await fill(from)).toLowerCase()).toContain('1f5c4d')
      const to = await open(empty(), (parts) => {
        if (had) return
        parts.delete('ppt/tableStyles.xml')
        change(parts, 'ppt/_rels/presentation.xml.rels', (x) => x.replace(/<Relationship [^>]*tableStyles[^>]*\/>/, ''))
        change(parts, '[Content_Types].xml', (x) => x.replace(/<Override [^>]*tableStyles[^>]*\/>/, ''))
      })
      await to.model()
      const m = await to.paste(await from.copy([2]))
      expect(m.pasteLeft).toBeUndefined()
      expect((await fill(to)).toLowerCase()).toContain('1f5c4d')
      await to.paste(await from.copy([2]))
      const saved = await to.saved()
      expect(saved['ppt/tableStyles.xml'].match(/House style/g)).toHaveLength(1)
    })
  }
})

describe('#1348: a button that opens a custom show', () => {
  const button = sp(2, 'Short show', '<a:hlinkClick r:id="" action="ppaction://customshow?id=0&amp;return=true"/>')
  const withShow = (name: string) =>
    open({ els: [[2, button]], rels: [], parts: {}, types: {} }, (parts) => {
      const rid = /Id="([^"]+)"[^>]*Target="slides\/slide1.xml"|Target="slides\/slide1.xml"[^>]*Id="([^"]+)"/.exec(text(parts.get('ppt/_rels/presentation.xml.rels') as Uint8Array))!
      change(parts, 'ppt/presentation.xml', (x) => x.replace(/(<p:defaultTextStyle|<p:extLst>|<\/p:presentation>)/, `<p:custShowLst><p:custShow name="${name}" id="0"><p:sldLst><p:sld r:id="${rid[1] ?? rid[2]}"/></p:sldLst></p:custShow></p:custShowLst>$1`))
    })

  test('keeps its action where that show is, and loses it, with a message, where it is not', async () => {
    const from = await withShow('Short')
    const clip = await from.copy([2])
    expect((await from.paste(clip)).pasteLeft).toBeUndefined()
    expect((await from.saved())['ppt/slides/slide1.xml'].match(/customshow/g)).toHaveLength(2)
    for (const to of [await open(empty()), await withShow('Another')]) {
      const had = (await to.saved())['ppt/slides/slide1.xml'].match(/customshow/g)?.length ?? 0
      expect((await to.paste(clip)).pasteLeft).toBe(true)
      const xml = (await to.saved())['ppt/slides/slide1.xml']
      expect(xml.match(/customshow/g)?.length ?? 0).toBe(had)
      expect(xml).toContain('Short show')
    }
  })
})

describe('#1270: a 3D model', () => {
  const AM3D = 'http://schemas.microsoft.com/office/drawing/2017/model3d'
  const MODEL_REL = 'http://schemas.microsoft.com/office/2017/06/relationships/model3d'
  const xfrm = '<a:off x="0" y="0"/><a:ext cx="900000" cy="900000"/>'
  const model3d =
    `<mc:AlternateContent xmlns:am3d="${AM3D}"><mc:Choice Requires="am3d"><p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="2" name="3D Model"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>${xfrm}</p:xfrm>` +
    `<a:graphic><a:graphicData uri="${AM3D}"><am3d:model3d r:embed="rIdM"><am3d:raster rName="x" rVer="1"><am3d:blip r:embed="rIdP"/></am3d:raster></am3d:model3d></a:graphicData></a:graphic></p:graphicFrame></mc:Choice>` +
    `<mc:Fallback><p:pic><p:nvPicPr><p:cNvPr id="2" name="3D Model"/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdP"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr><a:xfrm>${xfrm}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></mc:Fallback></mc:AlternateContent>`
  const modelDeck = (type: string): Deck => ({
    els: [[2, model3d]],
    rels: [['rIdM', MODEL_REL, '../media/model3d1.glb'], ['rIdP', 'image', '../media/m.png']],
    parts: { 'ppt/media/model3d1.glb': 'glTF model', 'ppt/media/m.png': 'png' },
    types: { 'ppt/media/model3d1.glb': type },
  })

  test('is pasted with its model and its picture', async () => {
    const from = await open(modelDeck('model/gltf.binary'))
    const to = await open(empty())
    const m = await to.paste(await from.copy([2]))
    expect(m.pasteLeft).toBeUndefined()
    const saved = await to.saved()
    expect(saved['ppt/slides/slide1.xml']).toContain('am3d:model3d r:embed=')
    expect(Object.entries(saved).some(([k, v]) => k.endsWith('.glb') && v === 'glTF model')).toBe(true)
  })

  test('that cannot be brought is pasted as its picture, with a message', async () => {
    const from = await open(modelDeck('application/x-something'))
    const to = await open(empty())
    const m = await to.paste(await from.copy([2]))
    expect(m.pasteLeft).toBe(true)
    const xml = (await to.saved())['ppt/slides/slide1.xml']
    expect(xml).not.toContain('graphicData')
    expect(xml).not.toContain('AlternateContent')
    expect(xml).toContain('<p:pic')
  })

  test('within its deck it stays what it was', async () => {
    const d = await open(modelDeck('model/gltf.binary'))
    const m = await d.paste(await d.copy([2]))
    expect(m.pasteLeft).toBeUndefined()
    expect((await d.saved())['ppt/slides/slide1.xml'].match(/am3d:model3d r:embed/g)).toHaveLength(2)
  })
})
