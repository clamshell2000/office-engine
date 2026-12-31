/**
 * Delete on a placeholder, by what it holds, by who says its place, and by where it is from (this deck, or pasted from
 * another one): the empty one that stays is at the right place, and the slide saved is XML whose every prefix means
 * something (#1741)
 */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { ShapeClip, SlideModel } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'
import { assertPresentationValid } from './pptx-valid'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const SLIDE = 'ppt/slides/slide1.xml', RELS = 'ppt/slides/_rels/slide1.xml.rels', TYPES = '[Content_Types].xml'
const A14 = 'http://schemas.microsoft.com/office/drawing/2010/main', M = 'http://schemas.openxmlformats.org/officeDocument/2006/math'
const MAIN = 'http://schemas.openxmlformats.org/drawingml/2006/main', C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/'

/** a place of its own, in px */
const OWN = { x: 100, y: 200, w: 300, h: 120 }
const at = (own: boolean, p = 'a:') => (own ? `<${p}xfrm><a:off x="${OWN.x * 9525}" y="${OWN.y * 9525}"/><a:ext cx="${OWN.w * 9525}" cy="${OWN.h * 9525}"/></${p}xfrm>` : '')
const box = '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
const nv = (tag: string, id = 3, ph = '<p:ph idx="1"/>', c = `<p:cNv${tag}Pr/>`) => `<p:nv${tag}Pr><p:cNvPr id="${id}" name="Content 2"/>${c}<p:nvPr>${ph}</p:nvPr></p:nv${tag}Pr>`
const text = (t: string, body = '<a:bodyPr/>', list = '<a:lstStyle/>') => `${body}${list}<a:p><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p>`
/** an extension that names a prefix nothing but the shape (or a part of it) declares */
const hidden = '<a:extLst><a:ext uri="{909E8E84-426E-40DD-AFC4-6F175D3DCCD1}"><a14:hiddenFill><a:noFill/></a14:hiddenFill></a:ext></a:extLst>'
const NS14 = ` xmlns:a14="${A14}"`
const frame = (own: boolean, uri: string, data: string) => `<p:graphicFrame>${nv('GraphicFrame')}${at(own, 'p:') || '<p:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></p:xfrm>'}<a:graphic><a:graphicData uri="${uri}">${data}</a:graphicData></a:graphic></p:graphicFrame>`
const ole = (own: boolean) => frame(own, 'http://schemas.openxmlformats.org/presentationml/2006/ole', `<p:oleObj name="Document" r:id="rIdOle" imgW="1" imgH="1" progId="Word.Document.12"><p:embed/><p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdPic"/><a:stretch/></p:blipFill><p:spPr>${box}</p:spPr></p:pic></p:oleObj>`)
const picture = (own: boolean) => `<p:pic>${nv('Pic')}<p:blipFill><a:blip r:embed="rIdPic"/><a:stretch/></p:blipFill><p:spPr>${at(own)}${box}</p:spPr></p:pic>`
/** written in two versions, as PowerPoint does for what older ones cannot read */
const twice = (choice: string, fallback: string, ns = NS14, needs = 'a14') => `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice${ns} Requires="${needs}">${choice}</mc:Choice><mc:Fallback>${fallback}</mc:Fallback></mc:AlternateContent>`
const equation = `<a:bodyPr/><a:lstStyle/><a:p><a14:m><m:oMathPara xmlns:m="${M}"><m:oMath><m:r><m:t>E=mc</m:t></m:r></m:oMath></m:oMathPara></a14:m></a:p>`
const sp = (own: boolean, o: { ns?: string; ph?: string; pr?: string; style?: string; body?: string; bodyNs?: string } = {}) =>
  `<p:sp${o.ns ?? ''}>${nv('Sp', 3, o.ph)}<p:spPr>${at(own)}${o.pr ?? ''}</p:spPr>${o.style ?? ''}<p:txBody${o.bodyNs ?? ''}>${o.body ?? text('Revenue')}</p:txBody></p:sp>`

/**
 * `text`: the empty one has the place of what it held (else that of the layout); `embeds`: it names a picture itself;
 * `stays`: what cannot be copied
 */
const KINDS: Record<string, { xml: (own: boolean) => string; text?: true; embeds?: true; stays?: true }> = {
  text: { xml: (own) => sp(own), text: true },
  'text, a prefix of its own in the look': { xml: (own) => sp(own, { ns: NS14, pr: hidden }), text: true },
  'text, a prefix of its own in the settings': { xml: (own) => sp(own, { ns: NS14, body: text('Revenue', `<a:bodyPr>${hidden}</a:bodyPr>`, `<a:lstStyle><a:lvl1pPr><a:defRPr>${hidden}</a:defRPr></a:lvl1pPr></a:lstStyle>`) }), text: true },
  'text, a prefix its text declares': { xml: (own) => sp(own, { bodyNs: NS14, body: text('Revenue', `<a:bodyPr>${hidden}</a:bodyPr>`) }), text: true },
  'text, a prefix of its own in the placeholder': { xml: (own) => sp(own, { ns: NS14, ph: `<p:ph idx="1"><p:extLst><p:ext uri="{X}"><a14:x/></p:ext></p:extLst></p:ph>` }), text: true },
  'text, DrawingML by another name': { xml: (own) => sp(own, { ns: ` xmlns:d="${MAIN}"`, style: '<p:style><d:lnRef idx="0"><d:schemeClr val="accent1"/></d:lnRef><d:fillRef idx="0"><d:schemeClr val="accent1"/></d:fillRef><d:effectRef idx="0"><d:schemeClr val="accent1"/></d:effectRef><d:fontRef idx="minor"/></p:style>' }), text: true },
  'text on a picture': { xml: (own) => sp(own, { pr: `${box}<a:blipFill><a:blip r:embed="rIdPic"/><a:stretch/></a:blipFill><a:ln w="12700"/>` }), text: true },
  'text, a picture as its bullet': { xml: (own) => sp(own, { body: text('Revenue', '<a:bodyPr/>', '<a:lstStyle><a:lvl1pPr><a:buBlip><a:blip r:embed="rIdPic"/></a:buBlip></a:lvl1pPr></a:lstStyle>') }), text: true, embeds: true },
  'no text, a picture as its fill': { xml: (own) => sp(own, { pr: `${box}<a:blipFill><a:blip r:embed="rIdPic"/><a:stretch/></a:blipFill>`, body: '<a:bodyPr/><a:lstStyle/><a:p/>' }) },
  'an equation': { xml: (own) => twice(`<p:sp>${nv('Sp')}<p:spPr>${at(own)}</p:spPr><p:txBody>${equation}</p:txBody></p:sp>`, sp(own)), text: true },
  'an equation, a prefix in the placeholder': { xml: (own) => twice(`<p:sp>${nv('Sp', 3, `<p:ph idx="1"><p:extLst><p:ext uri="{X}"><a14:x/></p:ext></p:extLst></p:ph>`)}<p:spPr>${at(own)}</p:spPr><p:txBody>${equation}</p:txBody></p:sp>`, sp(own)), text: true },
  'a picture': { xml: picture },
  'a picture, in two versions': { xml: (own) => twice(picture(own), picture(own)) },
  'a table': { xml: (own) => frame(own, 'http://schemas.openxmlformats.org/drawingml/2006/table', `<a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="1905000"/></a:tblGrid><a:tr h="952500"><a:tc><a:txBody>${text('cell')}</a:txBody><a:tcPr/></a:tc></a:tr></a:tbl>`) },
  'a chart': { xml: (own) => frame(own, C, `<c:chart xmlns:c="${C}" r:id="rIdChart"/>`) },
  'a chart, in two versions': { xml: (own) => twice(frame(own, C, `<c:chart xmlns:c="${C}" r:id="rIdChart"/>`), picture(own)) },
  'a diagram': { xml: (own) => frame(own, 'http://schemas.openxmlformats.org/drawingml/2006/diagram', '<dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" r:dm="rIdDm" r:lo="rIdLo" r:qs="rIdQs" r:cs="rIdCs"/>') },
  'an embedded document': { xml: ole, stays: true },
  'an embedded document, in two versions': { xml: (own) => twice(ole(own), ole(own)), stays: true },
  'a group': { xml: (own) => `<p:grpSp>${nv('GrpSp')}<p:grpSpPr>${own ? at(true).replace('</a:xfrm>', '<a:chOff x="0" y="0"/><a:chExt cx="100" cy="100"/></a:xfrm>') : ''}</p:grpSpPr>${picture(true).replace('id="3"', 'id="30"').replace('<p:ph idx="1"/>', '')}</p:grpSp>` },
}

function deck(tree: string, root = (x: string) => x): Blob {
  const z = { ...SAMPLE }
  const put = (part: string, f: (x: string) => string) => (z[part] = strToU8(f(strFromU8(z[part]))))
  put(SLIDE, (x) => root(`${x.slice(0, x.indexOf('<p:grpSpPr'))}<p:grpSpPr/>${tree}${x.slice(x.indexOf('</p:spTree>'))}`.replace(/<p:timing>[\s\S]*<\/p:timing>/, '')))
  const parts: [string, string, string, string][] = [
    ['rIdPic', 'image', 'media/own.png', ''],
    ['rIdOle', 'package', 'embeddings/own.docx', ''],
    ['rIdChart', 'chart', 'charts/own.xml', `<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea/></c:chart></c:chartSpace>`],
    ...(['Data', 'Layout', 'QuickStyle', 'Colors'] as const).map((k, i): [string, string, string, string] => [['rIdDm', 'rIdLo', 'rIdQs', 'rIdCs'][i], `diagram${k}`, `diagrams/own${k}.xml`, '<x/>']),
  ].filter(([id]) => tree.includes(`"${id}"`)) as [string, string, string, string][]
  put(RELS, (x) => x.replace(/slideLayout\d+\.xml/, 'slideLayout2.xml').replace('</Relationships>', parts.map(([id, type, to]) => `<Relationship Id="${id}" Type="${REL}${type}" Target="../${to}"/>`).join('') + '</Relationships>'))
  const ct = (to: string) => (to.startsWith('charts/') ? 'drawingml.chart' : `drawingml.diagram${/own(\w+)/.exec(to)![1].replace('QuickStyle', 'Style')}`)
  put(TYPES, (x) => x.replace('</Types>', `${x.includes('"docx"') ? '' : '<Default Extension="docx" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document"/>'}${x.includes('"png"') ? '' : '<Default Extension="png" ContentType="image/png"/>'}${parts.filter((p) => p[3]).map(([, , to]) => `<Override PartName="/ppt/${to}" ContentType="application/vnd.openxmlformats-officedocument.${ct(to)}+xml"/>`).join('')}</Types>`))
  for (const [, , to, body] of parts) z[`ppt/${to}`] = strToU8(body || 'x')
  return new Blob([zipSync(z) as BlobPart])
}

async function open(file: Blob) {
  const engine = new Engine(() => {})
  await engine.open(file, { name: 'a.pptx' })
  return {
    copy: async () => (await engine.call('pptx.copy', [0, [3]])) as ShapeClip,
    ops: async (...ops: object[]) => (await engine.call('pptx.shapes', [0, ops])) as SlideModel,
    /** the slide as saved: a deck PowerPoint opens (every prefix declared, among others), and what it shows opened again */
    saved: async () => {
      const blob = (await engine.call('save', [])) as Blob
      const xml = strFromU8(unzipSync(new Uint8Array(await blob.arrayBuffer()))[SLIDE])
      await assertPresentationValid(blob, file)
      const again = new Engine(() => {})
      await again.open(blob, { name: 'a.pptx' })
      return { xml, model: (await again.call('pptx.slide', [0])) as SlideModel }
    },
  }
}
const place = (m: SlideModel, top: number) => {
  const { x, y, w, h } = m.els.find((e) => e.top === top)!.box
  return { x: Math.round(x), y: Math.round(y), w: Math.round(w), h: Math.round(h) }
}
const EMPTY = '<p:sp><p:nvSpPr><p:cNvPr id="3" name="C"/><p:cNvSpPr/><p:nvPr><p:ph idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>'

describe('Delete on a placeholder that holds', async () => {
  const LAYOUT = place((await (await open(deck(EMPTY))).ops()) as SlideModel, 3)
  /** a deck that names what the shapes are written in otherwise than the sample does */
  const other = (x: string) => x.replace(/<p:sld\b/, `<p:sld${NS14}`)
  for (const [name, kind] of Object.entries(KINDS)) {
    test(name, async () => {
      for (const own of [false, true]) {
        const want = own && kind.text ? OWN : LAYOUT
        const here = await open(deck(kind.xml(own)))
        const m = await here.ops({ op: 'delete', top: 3 })
        expect([own, m.left?.length, place(m, m.left![0])]).toEqual([own, 1, want])
        const { xml, model } = await here.saved()
        expect(model.els.map((e) => [e.t, e.t === 'shape' && e.text?.empty, place(model, e.top!)])).toEqual([['shape', true, want]])
        expect(xml.includes('r:embed')).toBe(!!kind.embeds)
        if (kind.stays) continue
        // copied (which says the place it has), pasted into another deck, deleted there; and cut and pasted back here
        const from = await open(deck(kind.xml(own).replaceAll(NS14, ''), other))
        const clip = await from.copy()
        await from.ops({ op: 'delete', top: 3 })
        for (const to of [await open(deck('')), from]) {
          const pasted = await to.ops({ op: 'paste', clip })
          const top = pasted.els[pasted.els.length - 1].top!
          const was = place(pasted, top)
          const gone = await to.ops({ op: 'delete', top })
          expect([own, gone.left?.length, place(gone, gone.left![0])]).toEqual([own, 1, kind.text ? was : LAYOUT])
          expect((await to.saved()).model.els.length).toBe(1)
        }
      }
    }, 60_000)
  }

  test('text in a place for pictures, a title on a picture, a turned equation: the place and how it stands', async () => {
    const turned = (x: string) => x.replaceAll('<a:xfrm>', '<a:xfrm rot="5400000" flipH="1">')
    for (const [xml, rot] of [
      [sp(true, { ph: '<p:ph type="pic" idx="1"/>' }), undefined],
      [sp(true, { ph: '<p:ph type="title"/>', pr: `${box}<a:blipFill><a:blip r:embed="rIdPic"/><a:stretch/></a:blipFill><a:ln w="12700"/>` }), undefined],
      [turned(KINDS['an equation'].xml(true)), 90],
    ] as const) {
      const d = await open(deck(xml))
      const m = await d.ops({ op: 'delete', top: 3 })
      expect(m.left?.length).toBe(1)
      const b = (await d.saved()).model.els[0].box
      expect([b.x, b.y, b.w, b.h, b.rot || undefined, b.flipH || undefined]).toEqual([100, 200, 300, 120, rot, rot && true])
      expect((await d.ops({ op: 'delete', top: m.left![0] })).els).toEqual([])
    }
  })
})
