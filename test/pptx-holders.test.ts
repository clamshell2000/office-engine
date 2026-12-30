/** Another layout for a slide: which place each shape takes (#1337 #1346), and what that does to a picture */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { deflateSync, strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { cropFor, matchHolders, type Holds } from '../src/core/pptx/holders'
import type { LayoutInfo, SlideModel } from '../src/core/pptx/types'
import { DocumentClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { openSource } from '../src/core/source'
import { crc32 } from '../src/core/zipwrite'

/** `type:idx` of a placeholder, `-` for none */
const ph = (s: string) => {
  const [type, idx] = s.split(':')
  return { ...(type && type !== '-' ? { type } : {}), ...(idx ? { idx } : {}) }
}
const LAYOUTS: Record<string, string[]> = {
  obj: ['title', '-:1'],
  secHead: ['title', 'body:1'],
  twoObj: ['title', '-:1', '-:2'],
  twoTxTwoObj: ['title', 'body:1', '-:2', 'body:3', '-:4'],
  titleOnly: ['title'],
  objTx: ['title', '-:1', 'body:2'],
  picTx: ['title', 'pic:1', 'body:2'],
  title: ['ctrTitle', 'subTitle:1'],
}

describe('which place each shape takes', () => {
  // the shapes as `placeholder/what it holds`, and for each the place it takes in the layout
  const cases: [string, string, string[], (string | undefined)[]][] = [
    ['a picture of a picture place, to two contents', 'twoObj', ['title/text', 'pic:1/picture', 'body:2/text'], ['title', '-:1', '-:2']],
    ['the same, to a comparison: no place for text', 'twoTxTwoObj', ['title/text', 'pic:1/picture', 'body:2/text'], ['title', '-:4', '-:2']],
    ['the same, to content with a caption', 'objTx', ['title/text', 'pic:1/picture', 'body:2/text'], ['title', '-:1', 'body:2']],
    ['a picture back from a content place', 'picTx', ['title/text', '-:1/picture', '-:2/text'], ['title', 'pic:1', 'body:2']],
    ['a picture where only text goes', 'secHead', ['title/text', 'pic:1/picture'], ['title', undefined]],
    ['a picture and no content place', 'titleOnly', ['title/text', 'pic:1/picture'], ['title', undefined]],
    ['two columns to a picture place: one has none', 'picTx', ['title/text', '-:1/text', '-:2/text'], ['title', undefined, 'body:2']],
    ['a table to two contents', 'twoObj', ['title/text', '-:1/object', '-:2/text'], ['title', '-:1', '-:2']],
    ['a table takes no place for text', 'secHead', ['title/text', '-:1/object'], ['title', undefined]],
    ['text of two columns to a title slide', 'title', ['title/text', '-:1/text', '-:2/text'], ['ctrTitle', 'subTitle:1', undefined]],
    ['one with no number yet goes back to a place', 'twoObj', ['title/text', '-:4294967295/text', '-:1/text'], ['title', '-:2', '-:1']],
  ]
  for (const [name, layout, shapes, want] of cases)
    test(name, () => {
      const got = matchHolders(
        shapes.map((s) => ({ ph: ph(s.split('/')[0]), holds: s.split('/')[1] as Holds })),
        LAYOUTS[layout].map(ph),
      )
      expect(got).toEqual(want.map((w) => (w === undefined ? undefined : ph(w))))
    })
})

describe('a picture cropped for another frame', () => {
  const shown = (crop: number[], picture: number) => (picture * (1 - crop[0] - crop[2])) / (1 - crop[1] - crop[3])
  test('the frame is filled, and back in the frame of before it is as before', () => {
    const first = cropFor([0, 0, 0, 0], 1, 2)
    expect(first).toEqual([0, 0.25, 0, 0.25])
    expect(shown(first, 1)).toBeCloseTo(2)
    const then = cropFor(first, 1, 0.5)
    expect(then).toEqual([0.25, 0, 0.25, 0])
    expect(cropFor(then, 1, 2)).toEqual(first)
  })
  test('a crop by hand stays cut off: more is cut off what it left', () => {
    const crop = cropFor([0.2, 0, 0, 0], 1, 2)
    expect(crop[0]).toBeCloseTo(0.2)
    expect(crop[2]).toBeCloseTo(0)
    expect(shown(crop, 1)).toBeCloseTo(2)
  })
})

// ---- in a deck ------------------------------------------------------------------

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))

/** a gray picture of `w` by `h` */
function png(w: number, h: number): Uint8Array<ArrayBuffer> {
  const chunk = (type: string, data: Uint8Array) => {
    const out = new Uint8Array(12 + data.length)
    const view = new DataView(out.buffer)
    view.setUint32(0, data.length)
    out.set(strToU8(type), 4)
    out.set(data, 8)
    view.setUint32(8 + data.length, crc32(out.subarray(4, 8 + data.length)))
    return out
  }
  const head = new Uint8Array(13)
  new DataView(head.buffer).setUint32(0, w)
  new DataView(head.buffer).setUint32(4, h)
  head.set([8, 0, 0, 0, 0], 8)
  const raw = new Uint8Array((w + 1) * h).fill(128)
  for (let y = 0; y < h; y++) raw[y * (w + 1)] = 0
  return new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, ...chunk('IHDR', head), ...chunk('IDAT', deflateSync(raw)), ...chunk('IEND', new Uint8Array())])
}

const sp = (id: number, holder: string, paras: string[]) =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr><p:ph ${holder}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${paras.map((t) => `<a:p><a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r></a:p>`).join('')}</p:txBody></p:sp>`
const pic = `<p:pic><p:nvPicPr><p:cNvPr id="4" name="P"/><p:cNvPicPr/><p:nvPr><p:ph type="pic" idx="1"/></p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr/></p:pic>`

/** the sample's first slide with the layout `n` and these shapes */
function deck(n: number, shapes: string): Blob {
  const z = { ...SAMPLE }
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(xml.slice(0, xml.indexOf('<p:grpSpPr')) + '<p:grpSpPr/>' + shapes + xml.slice(xml.indexOf('</p:spTree>')))
  z['ppt/media/image9.png'] = png(100, 100)
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace('slideLayout1.xml', `slideLayout${n}.xml`).replace('</Relationships>', '<Relationship Id="rId9" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/image9.png"/></Relationships>'))
  if (!strFromU8(z['[Content_Types].xml']).includes('Extension="png"')) z['[Content_Types].xml'] = strToU8(strFromU8(z['[Content_Types].xml']).replace('<Default', '<Default Extension="png" ContentType="image/png"/><Default'))
  return new Blob([zipSync(z) as BlobPart])
}

async function open(src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  const to = async (type: string) => {
    const layouts = (await client.call('pptx.layouts', 0)) as { layouts: LayoutInfo[] }
    return (await client.call('pptx.shapes', 0, [{ op: 'layout', layout: layouts.layouts.find((l) => l.type === type)!.path }])) as SlideModel
  }
  return { client, to }
}
async function slideXml(client: DocumentClient) {
  const zip = await ZipArchive.open(await openSource(await client.call('save')))
  return new TextDecoder().decode(await zip.bytes('ppt/slides/slide1.xml'))
}
/** the picture's width over its height as it is seen, per width over height of what it shows: 1 is not squeezed */
function squeeze(m: SlideModel, xml: string) {
  const el = m.els.find((e) => e.top === 4)!
  const rect = /<a:srcRect([^>]*)\/>/.exec(xml)?.[1] ?? ''
  const side = (k: string) => Number(new RegExp(`\\b${k}="(\\d+)"`).exec(rect)?.[1] ?? 0) / 100000
  return el.box.w / el.box.h / ((1 - side('l') - side('r')) / (1 - side('t') - side('b')))
}

const pictureDeck = () => deck(9, sp(2, 'type="title"', ['Title']) + pic + sp(3, 'type="body" sz="half" idx="2"', ['Caption']))

describe('another layout for a slide with a picture (#1337)', () => {
  for (const type of ['twoObj', 'twoTxTwoObj', 'objTx'])
    test(`${type}: the picture is not squeezed; Undo; and back in the picture frame`, async () => {
      const { client, to } = await open(pictureDeck())
      const was = await slideXml(client)
      const at = await to('picTx').then(() => client.call('pptx.slide', 0) as Promise<SlideModel>)
      const m = await to(type)
      const xml = await slideXml(client)
      expect(xml).toContain('<a:srcRect')
      expect(squeeze(m, xml)).toBeCloseTo(1, 2)
      const back = await to('picTx')
      expect(back.els.find((e) => e.top === 4)!.box).toEqual(at.els.find((e) => e.top === 4)!.box)
      expect(squeeze(back, await slideXml(client))).toBeCloseTo(1, 2)
      // (one picture frame: the picture is in it, and no empty one beside it)
      expect((await slideXml(client)).match(/type="pic"/g)).toHaveLength(1)
      await client.call('pptx.undo', false)
      await client.call('pptx.undo', false)
      expect(await slideXml(client)).toBe(was)
      client.destroy()
    })
})

describe('what has no place in another layout (#1346)', () => {
  const columns = () => deck(4, sp(2, 'type="title"', ['Title']) + sp(3, 'sz="half" idx="1"', ['Left one', 'Left two']) + sp(4, 'sz="half" idx="2"', ['Right']))

  test('keeps its bullets and its place, with a number no place has; back again it takes a place', async () => {
    const { client, to } = await open(columns())
    const bullets = (m: SlideModel, sid: number) => {
      const el = m.els.find((e) => e.top === sid)
      return el?.t === 'shape' ? el.text!.paras.map((p) => [!!p.bullet, p.marL > 0]) : []
    }
    const was = await client.call('pptx.slide', 0) as SlideModel
    expect(bullets(was, 3)).toEqual([[true, true], [true, true]])
    const m = await to('picTx')
    expect(bullets(m, 3)).toEqual(bullets(was, 3))
    expect(m.els.find((e) => e.top === 3)!.box).toEqual(was.els.find((e) => e.top === 3)!.box)
    const xml = await slideXml(client)
    expect(xml).toContain('idx="4294967295"')
    expect(xml.match(/idx="1"/g)).toHaveLength(1)
    await to('twoObj')
    expect(await slideXml(client)).not.toContain('4294967295')
    client.destroy()
  })

  test('in a room both copies have the same slide, and Undo takes it back in both', async () => {
    const hub = new CollabHub()
    const src = pictureDeck()
    const join = async (name: string) => {
      const x = await open(src)
      const collab: Collab = startCollab(x.client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name } })
      return { ...x, collab }
    }
    const [a, b] = [await join('Ann'), await join('Bob')]
    const settle = async () => {
      for (let i = 0; i < 300; i++) {
        await new Promise((r) => setTimeout(r, 10))
        await Promise.all([a, b].map((x) => x.collab.session.idle()))
        if ([a, b].every((x) => x.collab.pending === 0) && a.collab.session.rev === b.collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    await settle()
    const was = await slideXml(a.client)
    await a.to('twoObj')
    await settle()
    const now = await slideXml(a.client)
    expect(now).toContain('<a:srcRect')
    expect(await slideXml(b.client)).toBe(now)
    await a.client.call('pptx.undo', false)
    await settle()
    expect(await slideXml(a.client)).toBe(was)
    expect(await slideXml(b.client)).toBe(was)
    for (const x of [a, b]) {
      x.collab.close()
      x.client.destroy()
    }
  }, 20_000)
})

test('a title with a picture as its fill stays the title', async () => {
  const fill = '<p:spPr><a:blipFill><a:blip r:embed="rId9"/><a:stretch><a:fillRect/></a:stretch></a:blipFill></p:spPr>'
  const { client, to } = await open(deck(2, sp(2, 'type="title"', ['Head']).replace('<p:spPr/>', fill) + sp(3, 'idx="1"', ['Body'])))
  await to('twoObj')
  const zip = await ZipArchive.open(await openSource(await client.call('save')))
  const xml = new TextDecoder().decode(await zip.bytes('ppt/slides/slide1.xml'))
  expect(xml.match(/type="title"/g)?.length).toBe(1)
  expect(/<p:sp>(?:(?!<\/p:sp>).)*type="title"(?:(?!<\/p:sp>).)*<a:t>Head</s.test(xml)).toBe(true)
  expect(xml).not.toContain('srcRect')
  client.destroy()
})
