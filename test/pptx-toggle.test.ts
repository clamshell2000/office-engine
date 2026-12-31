/** Bold, italic, underline, strike, super- and subscript on slides: on for all that is selected, unless all of it has it (#1784) */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import { textsIn } from '../src/core/pptx/targets'
import type { ShapeOp, SlideModel, TextBody } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import { plen } from '../src/react/edit/rich'
import { formatOf, PptxEditor, shapeText, type TextCommands } from '../src/react/pptx/PptxEditor'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))

const run = (text: string, rPr = '') => `<a:r><a:rPr lang="en-US"${rPr}/><a:t>${text}</a:t></a:r>`
const br = '<a:br><a:rPr lang="en-US"/></a:br>'
const field = (rPr = '') => `<a:fld id="{B6F15528-21DE-4FAA-801E-634DDDAF4B2B}" type="slidenum"><a:rPr lang="en-US"${rPr}/><a:t>1</a:t></a:fld>`
const math = '<a14:m xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main"><m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath></a14:m>'
const para = (runs = '', end = '') => `<a:p>${runs}${end && `<a:endParaRPr lang="en-US"${end}/>`}</a:p>`
const body = (paras: string, tag: string) => `<${tag}><a:bodyPr/><a:lstStyle/>${paras}</${tag}>`
const at = '<a:off x="0" y="0"/><a:ext cx="5000000" cy="1000000"/>'
const box = (id: number, paras: string, ph = '') =>
  `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="B${id}"/><p:cNvSpPr/><p:nvPr>${ph}</p:nvPr></p:nvSpPr><p:spPr><a:xfrm>${at}</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>${body(paras, 'p:txBody')}</p:sp>`
const group = (id: number, kids: string) =>
  `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="${id}" name="G"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>${at}<a:chOff x="0" y="0"/><a:chExt cx="5000000" cy="1000000"/></a:xfrm></p:grpSpPr>${kids}</p:grpSp>`
/** a table in the built-in style of PowerPoint, whose header row is bold by the style alone */
const table = (id: number, rows: string[][]) =>
  `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="${id}" name="T"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr><p:xfrm>${at}</p:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table"><a:tbl><a:tblPr firstRow="1" bandRow="1"><a:tableStyleId>{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}</a:tableStyleId></a:tblPr><a:tblGrid>${rows[0].map(() => '<a:gridCol w="1000000"/>').join('')}</a:tblGrid>${rows
    .map((r) => `<a:tr h="400000">${r.map((c) => `<a:tc>${body(c, 'a:txBody')}<a:tcPr/></a:tc>`).join('')}</a:tr>`)
    .join('')}</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`

async function slide(tree: string) {
  const z = { ...SAMPLE }
  const xml = strFromU8(z['ppt/slides/slide1.xml'])
  z['ppt/slides/slide1.xml'] = strToU8(`${xml.slice(0, xml.indexOf('<p:grpSpPr'))}<p:grpSpPr/>${tree}${xml.slice(xml.indexOf('</p:spTree>'))}`)
  const engine = new Engine(() => {})
  await engine.open(new Blob([zipSync(z) as BlobPart]), { name: 'a.pptx' })
  const model = async () => (await engine.call('pptx.slide', [0])) as SlideModel
  const texts = async (tops: number[]) => {
    const m = await model()
    return tops.flatMap((t) => textsIn(m, t))
  }
  /** a command of the toolbar on whole shapes, as the viewer gives it */
  const whole = async (tops: number[], does: (c: TextCommands) => void) => {
    const ops: ShapeOp[] = []
    does(shapeText(formatOf(await texts(tops)), (o) => ops.push(...tops.map((top) => ({ op: 'format' as const, top, ...o })))))
    await engine.call('pptx.shapes', [0, ops])
  }
  /** what the buttons say of whole shapes */
  const state = async (tops: number[]) => formatOf(await texts(tops))
  /** the text of whole shapes, bold in brackets */
  const bold = async (tops: number[]) => (await texts(tops)).map(marked)
  /** the text of box `id` open for editing */
  const edit = async (id: number) => {
    const el = (await model()).els.find((e) => e.t === 'shape' && e.sid === id)
    if (el?.t !== 'shape' || !el.text) throw new Error('no box')
    const editor = new PptxEditor({ call: (m: string, ...a: unknown[]) => engine.call(m as 'save', a) } as unknown as DocumentClient)
    editor.begin(0, id, el.text)
    const select = (pa: number, o: number, pa2 = pa, o2 = o) => {
      editor.input.lastSel = { a: { pa: String(pa), o }, f: { pa: String(pa2), o: o2 } }
      return editor.state()!
    }
    const all = () => select(0, 0, editor.paras.length - 1, plen(editor.paras[editor.paras.length - 1].runs))
    return { editor, select, all, shown: () => marked(editor.text()!) }
  }
  return { engine, whole, state, bold, edit, history: () => engine.call('pptx.history', []) as Promise<{ undo: number; redo: number }> }
}
const marked = (t: TextBody) => t.paras.map((p) => p.runs.map((r) => (r.br ? '/' : r.b ? `[${r.text}]` : r.text)).join('').replaceAll('][', '').replaceAll('\n', '/')).join('|')

const MIXED = para(run('Bold', ' b="1"') + run(' then plain'))

describe('whole shapes', () => {
  test('a box that begins bold gets bold whole, then loses it', async () => {
    const s = await slide(box(2, MIXED))
    expect((await s.state([2])).b).toBe(false)
    await s.whole([2], (c) => c.toggle('b'))
    expect(await s.bold([2])).toEqual(['[Bold then plain]'])
    expect((await s.state([2])).b).toBe(true)
    await s.whole([2], (c) => c.toggle('b'))
    expect(await s.bold([2])).toEqual(['Bold then plain'])
    expect((await s.history()).undo).toBe(2)
    await s.engine.call('pptx.undo', [false])
    await s.engine.call('pptx.undo', [false])
    expect(await s.bold([2])).toEqual(['[Bold] then plain'])
  })

  test('a table with a bold header row: every cell, then none', async () => {
    const s = await slide(table(4, [[para(run('Item')), para(run('Sum'))], [para(run('Tea')), para(run('3'))]]))
    expect(await s.bold([4])).toEqual(['[Item]', '[Sum]', 'Tea', '3'])
    await s.whole([4], (c) => c.toggle('b'))
    expect(await s.bold([4])).toEqual(['[Item]', '[Sum]', '[Tea]', '[3]'])
    await s.whole([4], (c) => c.toggle('b'))
    expect(await s.bold([4])).toEqual(['Item', 'Sum', 'Tea', '3'])
  })

  test('a new table, no cell of which has text: what is typed in any cell is bold, then in none', async () => {
    const s = await slide(table(4, [[para(), para()], [para(), para()]]))
    expect((await s.state([4])).b).toBe(false)
    await s.whole([4], (c) => c.toggle('b'))
    expect((await s.state([4])).b).toBe(true)
    await s.whole([4], (c) => c.toggle('b'))
    expect((await s.state([4])).b).toBe(false)
  })

  test('two boxes, the first one bold; in a group the same', async () => {
    const two = box(2, para(run('one', ' b="1"'))) + box(3, para(run('two')))
    for (const [tree, tops] of [[two, [2, 3]], [group(9, two), [9]]] as const) {
      const s = await slide(tree)
      await s.whole([...tops], (c) => c.toggle('b'))
      expect(await s.bold([...tops])).toEqual(['[one]', '[two]'])
      await s.whole([...tops], (c) => c.toggle('b'))
      expect(await s.bold([...tops])).toEqual(['one', 'two'])
    }
  })

  test('a line break, an empty paragraph, a box without text and an equation do not keep bold text from being all bold', async () => {
    const s = await slide(box(2, para(run('one', ' b="1"') + br + run('two', ' b="1"') + math) + para()) + box(3, para()))
    expect((await s.state([2, 3])).b).toBe(true)
    // (a field is text)
    expect((await (await slide(box(2, para(run('page ', ' b="1"') + field())))).state([2])).b).toBe(false)
  })

  test('italic, underline, strikethrough, superscript and subscript; the rest is still that of the start', async () => {
    const s = await slide(box(2, para(run('a', ' i="1" u="dbl" strike="sngStrike" sz="2400" baseline="30000"') + run('b', ' sz="1200"'))))
    expect(await s.state([2])).toMatchObject({ i: false, u: false, strike: false, sz: 24 })
    expect((await s.state([2])).baseline).toBeUndefined()
    for (const k of ['i', 'u', 'strike'] as const) await s.whole([2], (c) => c.toggle(k))
    expect(await s.state([2])).toMatchObject({ i: true, u: true, strike: true })
    await s.whole([2], (c) => c.toggleBaseline('sup'))
    expect((await s.state([2])).baseline).toBe(30)
    await s.whole([2], (c) => c.toggleBaseline('sub'))
    expect((await s.state([2])).baseline).toBe(-25)
    await s.whole([2], (c) => c.toggleBaseline('sub'))
    expect((await s.state([2])).baseline ?? 0).toBe(0)
  })
})

describe('text that is being edited', () => {
  test('selected from a bold word on: bold whole, then not; the button says what all of it has', async () => {
    const d = await (await slide(box(2, MIXED))).edit(2)
    expect(d.select(0, 0, 0, 4).b).toBe(true)
    expect(d.select(0, 2).b).toBe(true)
    expect(d.select(0, 15, 0, 0).b).toBe(false)
    d.editor.toggle('b')
    expect(d.shown()).toBe('[Bold then plain]')
    expect(d.editor.state()!.b).toBe(true)
    d.editor.toggle('b')
    expect(d.shown()).toBe('Bold then plain')
    d.editor.undo()
    d.editor.undo()
    expect(d.shown()).toBe('[Bold] then plain')
  })

  test('over several paragraphs: one only reached, an empty one and a line break do not count', async () => {
    const d = await (await slide(box(2, para(run('one', ' b="1"') + br) + para() + para(run('two', ' b="1"')) + para(run('plain'))))).edit(2)
    expect(d.select(0, 0, 3, 0).b).toBe(true)
    expect(d.select(0, 3, 2, 1).b).toBe(true)
    expect(d.select(0, 0, 3, 1).b).toBe(false)
    d.editor.toggle('b')
    expect(d.shown()).toBe('[one/]||[two]|[p]lain')
  })

  test('empty paragraphs alone, the first of them bold: what is typed in each is bold, then in none', async () => {
    const d = await (await slide(box(2, para('', ' b="1"') + para('', ' sz="2000"') + para(run('end'))))).edit(2)
    expect(d.select(0, 0, 2, 0).b).toBe(false)
    d.editor.toggle('b')
    expect(d.select(0, 0, 2, 0).b).toBe(true)
    d.editor.toggle('b')
    expect(d.select(0, 0, 2, 0).b).toBe(false)
  })

  test('superscript over text of which a part has it', async () => {
    const d = await (await slide(box(2, para(run('a', ' baseline="30000"') + run('b'))))).edit(2)
    expect(d.all().baseline).toBeUndefined()
    d.editor.toggleBaseline('sup')
    expect(d.editor.state()!.baseline).toBe(30)
    d.editor.toggleBaseline('sup')
    expect(d.editor.state()!.baseline ?? 0).toBe(0)
  })
})

/** made-up texts and selections, against a plain count of the letters: a press gives the mark to all, or takes it off all */
test('at random: a press gives a mark to all the letters selected, or takes it off all when each had it', async () => {
  let seed = 1784
  const rnd = (n: number) => {
    seed = (seed + 0x6d2b79f5) | 0
    let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return Math.floor((((t ^ (t >>> 14)) >>> 0) / 4294967296) * n)
  }
  const KEYS = ['b', 'i', 'u', 'strike'] as const
  const AS = { b: 'b="1"', i: 'i="1"', u: 'u="sng"', strike: 'strike="sngStrike"' }
  const rounds = Number(process.env.OE_ROUNDS) || 60
  const seen = { on: 0, off: 0, mixed: 0 }
  for (let n = 0; n < rounds; n++) {
    const paras = Array.from({ length: 1 + rnd(4) }, () =>
      para(Array.from({ length: rnd(4) }, () => {
        const marks = KEYS.filter(() => rnd(3) > 0).map((k) => ` ${AS[k]}`).join('')
        return rnd(6) === 0 ? br : rnd(8) === 0 ? field(marks) : run('abcdef'.slice(0, 1 + rnd(5)), marks)
      }).join('')),
    ).join('')
    const d = await (await slide(box(2, paras))).edit(2)
    /** each letter with its marks, by paragraph and place */
    const letters = () =>
      d.editor.paras.flatMap((p, pa) => {
        let o = 0
        return p.runs.flatMap((r) => (r.t === 'text' ? [...r.text!] : ['#']).map((c) => ({ pa, o: o++, c, s: (r.s ?? {}) as Record<string, unknown> })))
      })
    const key = KEYS[rnd(4)]
    const ends = [0, 1].map(() => {
      const pa = rnd(d.editor.paras.length)
      return { pa, o: rnd(plen(d.editor.paras[pa].runs) + 1) }
    })
    const [a, b] = [...ends].sort((x, y) => x.pa - y.pa || x.o - y.o)
    const into = (x: { pa: number; o: number }) => (x.pa > a.pa || (x.pa === a.pa && x.o >= a.o)) && (x.pa < b.pa || (x.pa === b.pa && x.o < b.o))
    const picked = () => letters().filter((x) => into(x) && x.c !== '\n')
    const before = letters()
    const had = picked().map((x) => !!x.s[key])
    if (!had.length) continue
    const st = d.select(ends[0].pa, ends[0].o, ends[1].pa, ends[1].o)
    expect(st[key]).toBe(had.every(Boolean))
    seen[had.every(Boolean) ? 'off' : had.some(Boolean) ? 'mixed' : 'on']++
    d.editor.toggle(key)
    expect(picked().map((x) => !!x.s[key])).toEqual(had.map(() => !had.every(Boolean)))
    // (nothing else is touched)
    const rest = (all: ReturnType<typeof letters>) => all.filter((x) => !into(x)).map((x) => [x.pa, x.o, x.c, ...KEYS.map((k) => !!x.s[k])])
    expect(rest(letters())).toEqual(rest(before))
    d.editor.toggle(key)
    expect(picked().map((x) => !!x.s[key])).toEqual(had.map(() => had.every(Boolean)))
  }
  expect(Math.min(seen.on, seen.off, seen.mixed)).toBeGreaterThan(rounds / 20)
})
