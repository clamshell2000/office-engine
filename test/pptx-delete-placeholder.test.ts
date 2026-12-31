/** Delete on a placeholder that holds something: that goes, and the empty placeholder stays for the next Delete (#1741) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import type { ShapeClip, ShapeOp, SlideModel } from '../src/core/pptx/types'
import { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { after, bld, click, cxn, effect, mainSeq, para as line, root } from './pptx-delete-deck'
import { assertPresentationValid } from './pptx-valid'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))
const SLIDE = 'ppt/slides/slide1.xml'
/** layouts of the sample */
const CONTENT = 2, COMPARISON = 5, TITLE_ONLY = 6, PICTURE = 9

const xfrm = (x: number, y: number, w = 200, h = 100) => `<a:xfrm><a:off x="${x * 9525}" y="${y * 9525}"/><a:ext cx="${w * 9525}" cy="${h * 9525}"/></a:xfrm>`
const p = (t: string) => `<a:p>${t && `<a:r><a:rPr lang="en-US"/><a:t>${t}</a:t></a:r>`}</a:p>`
const sp = (id: number, ph: string, text: string, spPr = '', body = '<a:bodyPr/><a:lstStyle/>') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="S${id}"/><p:cNvSpPr/><p:nvPr>${ph && `<p:ph${ph}/>`}</p:nvPr></p:nvSpPr><p:spPr>${spPr}</p:spPr><p:txBody>${body}${p(text)}</p:txBody></p:sp>`
const pic = (id: number, ph: string) =>
  `<p:pic><p:nvPicPr><p:cNvPr id="${id}" name="P${id}" descr="d"/><p:cNvPicPr/><p:nvPr><p:ph${ph}/></p:nvPr></p:nvPicPr><p:blipFill><a:blip/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>${xfrm(300, 300, 50, 50)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>`
const table = (id: number, ph: string) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="T${id}"/><p:cNvGraphicFramePr/><p:nvPr><p:ph${ph}/></p:nvPr></p:nvGraphicFramePr>${xfrm(300, 300).replaceAll('a:xfrm', 'p:xfrm')}<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr/><a:tblGrid><a:gridCol w="1905000"/></a:tblGrid><a:tr h="952500"><a:tc><a:txBody><a:bodyPr/><a:lstStyle/>${p('cell')}</a:txBody><a:tcPr/></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

function deck(tree: string, layout = CONTENT, timing = '', more: (z: Record<string, Uint8Array>) => void = () => {}) {
  const z = { ...SAMPLE }
  const xml = strFromU8(z[SLIDE])
  z[SLIDE] = strToU8(`${xml.slice(0, xml.indexOf('<p:grpSpPr'))}<p:grpSpPr/>${tree}${xml.slice(xml.indexOf('</p:spTree>'))}`.replace(/<p:timing>[\s\S]*<\/p:timing>/, '').replace('</p:sld>', `${timing && `<p:timing>${timing}</p:timing>`}</p:sld>`))
  const rels = 'ppt/slides/_rels/slide1.xml.rels'
  z[rels] = strToU8(strFromU8(z[rels]).replace(/slideLayout\d+\.xml/, `slideLayout${layout}.xml`))
  more(z)
  return new Blob([zipSync(z) as BlobPart])
}

/** the shapes of a slide, back to front: what each is and the text it holds, `…` for the prompt of an empty placeholder */
const seen = (m: SlideModel) =>
  m.els.filter((e) => e.top !== undefined).map((e) => (e.t === 'shape' ? (e.text?.empty ? (e.text.ph ? `…${e.text.ph}` : '-') : (e.text?.paras.map((q) => q.runs.map((r) => r.text).join('')).join('|') ?? '')) : e.t))

async function open(tree: string | Blob, layout?: number) {
  const file = typeof tree === 'string' ? deck(tree, layout) : tree
  const engine = new Engine(() => {})
  await engine.open(file, { name: 'a.pptx' })
  const model = async () => (await engine.call('pptx.slide', [0])) as SlideModel
  const run = async (...ops: ShapeOp[]) => (await engine.call('pptx.shapes', [0, ops])) as SlideModel
  /** the slide of the file saved now, one PowerPoint opens */
  const xml = async () => {
    const blob = (await engine.call('save', [])) as Blob
    await assertPresentationValid(blob, file)
    return strFromU8(unzipSync(new Uint8Array(await blob.arrayBuffer()))[SLIDE])
  }
  return { engine, model, run, xml, del: (...tops: number[]) => run(...tops.map((top) => ({ op: 'delete' as const, top }))), undo: (redo = false) => engine.call('pptx.undo', [redo]) }
}
const TITLE = sp(2, ' type="title"', 'Quarter results'), BODY = sp(3, ' idx="1"', 'Revenue')

describe('Delete on a placeholder', () => {
  test('with text: the text goes, the empty one stays at its place in the order; a second Delete takes it', async () => {
    const d = await open(BODY + TITLE)
    const box = (await d.model()).els.find((e) => e.t === 'shape' && e.sid === 3)!.box
    const m = await d.del(3)
    expect(seen(m)).toEqual(['…text', 'Quarter results'])
    expect(m.left).toHaveLength(1)
    const e = m.els.find((x) => x.top === m.left![0])!
    expect(e.box).toEqual(box)
    expect(e.top).not.toBe(3)
    expect(await d.xml()).toContain(`<p:cNvPr id="${e.top}" name="S3"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph idx="1"/></p:nvPr>`)
    const after = await d.del(e.top!)
    expect(seen(after)).toEqual(['Quarter results'])
    expect(after.left).toBeUndefined()
    await d.undo()
    await d.undo()
    expect(seen(await d.model())).toEqual(['Revenue', 'Quarter results'])
    await d.undo(true)
    expect(seen(await d.model())).toEqual(['…text', 'Quarter results'])
  })

  test('the title and the content together, in one step', async () => {
    const d = await open(TITLE + BODY + sp(4, '', 'box', xfrm(0, 0)))
    const m = await d.del(2, 3, 4)
    expect(seen(m)).toEqual(['…title', '…text'])
    expect(m.left).toHaveLength(2)
    expect(((await d.engine.call('pptx.history', [])) as { undo: number }).undo).toBe(1)
  })

  test('one moved and colored keeps its place and look; what its text was shrunk by and its lines go', async () => {
    const own = `${xfrm(10, 20, 300, 200)}<a:solidFill><a:srgbClr val="DDEEFF"/></a:solidFill>`
    const d = await open(sp(3, ' idx="1"', 'long', own, '<a:bodyPr anchor="b"><a:normAutofit fontScale="62500" lnSpcReduction="20000"/></a:bodyPr><a:lstStyle/>'))
    const m = await d.del(3)
    expect(m.els.find((e) => e.top === m.left![0])!.box).toMatchObject({ x: 10, y: 20, w: 300, h: 200 })
    const xml = await d.xml()
    expect(xml).toContain('<a:srgbClr val="DDEEFF"/>')
    expect(xml).toContain('<a:bodyPr anchor="b"><a:normAutofit/></a:bodyPr>')
    expect(xml).not.toContain('long')
  })

  test('a picture and a table in a place for content, a picture in one for pictures: the place of the layout, empty', async () => {
    for (const [shape, layout, ph] of [[pic(3, ' idx="1"'), CONTENT, ' idx="1"'], [table(3, ' idx="1"'), CONTENT, ' idx="1"'], [pic(3, ' type="pic" idx="1"'), PICTURE, ' type="pic" idx="1"']] as const) {
      const d = await open(shape, layout)
      const m = await d.del(3)
      expect(seen(m)).toEqual(['…text'])
      expect(m.els.find((e) => e.top === m.left![0])!.box.w).toBeGreaterThan(300)
      const xml = await d.xml()
      expect(xml).toContain(`<p:nvPr><p:ph${ph}/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody>`)
      expect(xml).not.toContain('descr=')
      expect(seen(await d.del(m.left![0]))).toEqual([])
    }
  })

  test('just gone: an empty one, a footer, date and number, one the layout has no place for, a copy, what is in none', async () => {
    const d = await open(sp(2, ' type="title"', '') + sp(3, ' type="ftr" sz="quarter" idx="11"', 'foot') + sp(4, ' type="sldNum" sz="quarter" idx="12"', '1') + sp(5, ' type="dt" sz="half" idx="10"', 'day') + sp(6, '', 'box', xfrm(0, 0)), TITLE_ONLY)
    const m = await d.del(2, 3, 4, 5, 6)
    expect(seen(m)).toEqual([])
    expect(m.left).toBeUndefined()
    const none = await open(sp(3, ' idx="1"', 'content', xfrm(0, 0)) + sp(4, ' idx="4294967295"', 'left over', xfrm(0, 0)), TITLE_ONLY)
    expect(seen(await none.del(3, 4))).toEqual([])
    // (of a text and its copy the first Delete takes one, whichever, and the last leaves the empty one)
    for (const order of [[0, 1], [1, 0]]) {
      const two = await open(BODY)
      const tops = [...new Set((await two.run({ op: 'duplicate', top: 3 })).els.map((e) => e.top!))]
      expect(seen(await two.del(tops[order[0]]))).toEqual(['Revenue'])
      expect(seen(await two.del(tops[order[1]]))).toEqual(['…text'])
    }
  })

  test('a layout with several places: only its own comes back', async () => {
    const d = await open([[1, ' type="body" idx="1"'], [2, ' sz="half" idx="2"'], [3, ' type="body" sz="quarter" idx="3"'], [4, ' sz="quarter" idx="4"']].map(([i, ph]) => sp(2 + Number(i), String(ph), `t${i}`)).join(''), COMPARISON)
    const was = (await d.model()).els.map((e) => e.box)
    const m = await d.del(4, 5)
    expect(seen(m)).toEqual(['t1', '…text', '…text', 't4'])
    expect(m.els.map((e) => e.box)).toEqual(was)
  })

  test('a connector, animations and a comment on it: nothing in the saved file names what was deleted, Undo has it all again', async () => {
    const PART = 'ppt/comments/modernComment_1_1.xml'
    const ns = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p188="http://schemas.microsoft.com/office/powerpoint/2018/8/main"'
    const timing = root(mainSeq(click(after(0, effect(3, 'clickEffect', line(0)))), click(after(0, effect(2, 'clickEffect'))))) + bld([3, 'p'], [2])
    const d = await open(deck(TITLE + BODY + cxn(4, 2, 3), CONTENT, timing, (z) => {
      const put = (at: string, f: (x: string) => string) => (z[at] = strToU8(f(strFromU8(z[at]))))
      put('ppt/slides/_rels/slide1.xml.rels', (x) => x.replace('</Relationships>', '<Relationship Id="rIdCm" Type="http://schemas.microsoft.com/office/2018/10/relationships/comments" Target="../comments/modernComment_1_1.xml"/></Relationships>'))
      put('[Content_Types].xml', (x) => x.replace('</Types>', `<Override PartName="/${PART}" ContentType="application/vnd.ms-powerpoint.comments+xml"/><Override PartName="/ppt/authors.xml" ContentType="application/vnd.ms-powerpoint.authors+xml"/></Types>`))
      put('ppt/_rels/presentation.xml.rels', (x) => x.replace('</Relationships>', '<Relationship Id="rIdAuthors" Type="http://schemas.microsoft.com/office/2018/10/relationships/authors" Target="authors.xml"/></Relationships>'))
      z['ppt/authors.xml'] = strToU8(`<p188:authorLst ${ns}><p188:author id="{AAAAAAAA-0000-4000-8000-000000000001}" name="Ann" initials="A" userId="Ann" providerId="None"/></p188:authorLst>`)
      z[PART] = strToU8(`<p188:cmLst ${ns}><p188:cm id="{CCCCCCCC-0000-4000-8000-000000000003}" authorId="{AAAAAAAA-0000-4000-8000-000000000001}" created="2026-01-02T03:04:05.000"><ac:deMkLst xmlns:ac="http://schemas.microsoft.com/office/drawing/2013/main/command" xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"><pc:docMk/><pc:sldMk cId="1" sldId="256"/><ac:spMk id="3" creationId="{DDDDDDDD-0000-4000-8000-000000000001}"/></ac:deMkLst><p188:pos x="95250" y="190500"/><p188:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>On it</a:t></a:r></a:p></p188:txBody></p188:cm></p188:cmLst>`)
    }))
    const parts = async () => {
      const z = unzipSync(new Uint8Array(await ((await d.engine.call('save', [])) as Blob).arrayBuffer()))
      return { slide: strFromU8(z[SLIDE]), comment: strFromU8(z[PART]) }
    }
    const NAMES = /<a:(?:st|end)Cxn id="3"|spid="3"|<p:cNvPr id="3"/g
    const comments = async () => ((await d.engine.call('comments.list', [])) as { at: { x: number; y: number } }[]).map((c) => [Math.round(c.at.x), Math.round(c.at.y)])
    const [before, at] = [await parts(), await comments()]
    expect(before.slide.match(NAMES)!.length).toBeGreaterThan(3)
    await d.del(3)
    const after1 = await parts()
    expect(after1.slide.match(NAMES)).toBeNull()
    // (what is of the title stays)
    expect(after1.slide).toContain('<a:stCxn id="2"')
    expect(after1.slide).toContain('spid="2"')
    expect(after1.comment).toContain('On it')
    expect(after1.comment).not.toContain('spMk')
    expect(await comments()).toEqual(at)
    await d.undo()
    const back = await parts()
    expect(back.slide).toBe(before.slide)
    expect(back.comment).toBe(before.comment)
  })

  test('cut and pasted back, it is where it was and the empty one is gone; an empty one pasted takes no other’s place', async () => {
    const d = await open(TITLE + BODY)
    const clip = (await d.engine.call('pptx.copy', [0, [3]])) as ShapeClip
    await d.del(3)
    const m = await d.run({ op: 'paste', clip })
    expect(seen(m)).toEqual(['Quarter results', 'Revenue'])
    await d.undo()
    expect(seen(await d.model())).toEqual(['Quarter results', '…text'])
    const empty = (await d.engine.call('pptx.copy', [0, (await d.model()).els.filter((e) => e.t === 'shape' && e.text?.empty).map((e) => e.top!)])) as ShapeClip
    expect(seen(await d.run({ op: 'paste', clip: empty }))).toEqual(['Quarter results', '…text', '…text'])
    await d.xml()
  })
})

// ---------------------------------------------------------------- in a room

async function room(file: Blob) {
  const hub = new CollabHub()
  const all: { client: DocumentClient; collab: Collab; transport: MemoryTransport }[] = []
  const settle = async () => {
    for (let i = 0; i < 1500; i++) {
      await new Promise((r) => setTimeout(r, 2))
      await Promise.all(all.map((c) => c.collab.session.idle()))
      if (all.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(all.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  for (const name of ['Ann', 'Bob']) {
    const client = await DocumentClient.open(file, { worker: false })
    const transport = new MemoryTransport(hub, () => 1)
    all.push({ client, transport, collab: startCollab(client, { transport, room: 'r', user: { name } }) })
  }
  await settle()
  const model = async (who: number) => (await all[who].client.call('pptx.slide', 0)) as SlideModel
  /** both have the same presentation, and it saves as one that opens */
  const same = async () => {
    await settle()
    const [a, b] = await Promise.all(all.map((x) => x.client.direct('collab.digest')))
    expect(a).toEqual(b)
    await assertPresentationValid((await all[0].client.call('save')) as Blob, file)
    return seen(await model(0))
  }
  const del = (who: number, ...tops: number[]) => all[who].client.call('pptx.shapes', 0, tops.map((top) => ({ op: 'delete' as const, top }))) as Promise<SlideModel>
  const type = async (who: number, sid: number, text: string) => {
    const e = (await model(who)).els.find((x) => x.t === 'shape' && x.sid === sid)
    if (e?.t === 'shape' && e.text) await all[who].client.call('pptx.setText', 0, sid, [{ k: 0, runs: [{ text }] }])
  }
  return { all, model, same, settle, del, type, undo: (who: number, redo = false) => all[who].client.call('pptx.undo', redo), close: () => all.forEach((x) => (x.collab.close(), x.client.destroy())) }
}

describe('in a room', () => {
  test('both delete the same placeholder at once: the empty one stays, and who deleted hears which it is', async () => {
    const r = await room(deck(TITLE + BODY))
    for (const x of r.all) x.transport.drop()
    const [a, b] = [await r.del(0, 3), await r.del(1, 3)]
    expect([a.left?.length, b.left?.length]).toEqual([1, 1])
    for (const x of r.all) x.transport.connect()
    expect(await r.same()).toEqual(['Quarter results', '…text'])
    r.close()
  }, 30_000)

  test('at random: deleting, typing and Undo by two, on and off line: the copies are equal, and no place is there twice', async () => {
    let seed = 1741
    const rnd = (n: number) => {
      seed = (seed + 0x6d2b79f5) | 0
      let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
      return Math.floor((((t ^ (t >>> 14)) >>> 0) / 4294967296) * n)
    }
    let empties = 0
    const rounds = Number(process.env.OE_ROUNDS) || 12
    for (let n = 0; n < rounds; n++) {
      const r = await room(deck(TITLE + BODY + sp(4, '', 'box', xfrm(0, 0))))
      for (let i = 0; i < 8; i++) {
        const who = rnd(2)
        const tops = [...new Set((await r.model(who)).els.map((e) => e.top!))]
        const top = tops[rnd(tops.length)]
        const what = rnd(6)
        if (what < 3 && top !== undefined) await r.del(who, top)
        else if (what === 3 && top !== undefined) await r.type(who, top, `t${i}`)
        else if (what === 4) await r.undo(who, rnd(3) === 0)
        else if (rnd(2)) r.all[who].transport.drop()
        else r.all[who].transport.connect()
        if (rnd(3) === 0 && r.all.every((x) => x.collab.status === 'live')) await r.settle()
      }
      for (const x of r.all) if (x.collab.status !== 'live') x.transport.connect()
      const now = await r.same()
      empties += now.filter((t) => t.startsWith('…')).length
      for (const ph of ['title', 'text']) expect(now.filter((t) => t === `…${ph}`).length).toBeLessThan(2)
      r.close()
    }
    expect(empties).toBeGreaterThan(rounds / 4)
  }, 120_000)
})
