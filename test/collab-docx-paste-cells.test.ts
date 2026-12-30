/**
 * Cells pasted into the cells of a table in a shared document: every copy, and its file, has all of them (#296)
 *
 *   ALL=1 bun test test/collab-docx-paste-cells.test.ts            every block at every place (else some of them)
 *   SEEDS=500 FROM=1000 bun test test/collab-docx-paste-cells.test.ts    more random rooms
 */
import { describe, expect, test } from 'bun:test'

import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { plen, type RRun, type Sel } from '../src/react/edit/rich'
import type { Block } from '../src/core/docx/types'
import { Rng } from './collab-fuzz-lib'
import { bareDocx, para } from './docx-builder'
import { BLOCKS, cellRoom, clipboard, shown, type Copy } from './docx-cell-paste'

const at = (pa: string, o = 0, to = pa, e = o): Sel => ({ a: { pa, o }, f: { pa: to, o: e } })
const PLACES: Record<string, Sel> = {
  'the start of a cell': at('1.0.0.0'),
  'the middle of a cell': at('1.0.0.0', 2),
  'the end of a cell': at('1.0.0.0', 4),
  'some letters of a cell': at('1.0.0.0', 1, '1.0.0.0', 3),
  'an item of a list': at('1.0.2.0', 3),
  'a cell over two columns': at('1.1.0.0', 4),
  'a cell over two rows': at('1.1.1.0', 1),
  'a cell of two paragraphs, in the second': at('1.2.0.1', 3),
  'a cell with a picture': at('1.2.1.0', 4),
  'a cell with a bookmark and a page break before it': at('1.3.0.0', 0),
  'an empty cell': at('1.3.1.0'),
  'cells selected': at('1.0.0.0', 0, '1.1.0.0', 4),
  'cells selected from the last to the first': at('1.3.2.0', 2, '1.2.0.0', 1),
}

describe('cells pasted into cells in a room', () => {
  // (what is known of an edit is dropped once no step to undo needs it: while a step is being undone it is on neither
  // list, and is still needed)
  test("Undo, Redo, Undo leaves what Undo did, and keeps what somebody else pasted meanwhile", async () => {
    const cell = (inside: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inside}</w:tc>`
    const table = `<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>${'<w:gridCol w:w="3000"/>'.repeat(2)}</w:tblGrid><w:tr>${cell(para('first') + para('second'))}${cell(para('right'))}</w:tr><w:tr>${cell(para('below'))}${cell(para('other'))}</w:tr></w:tbl>`
    const r = await cellRoom(['Ann', 'Bob'], bareDocx(`${para('above')}${table}${para('tail')}`))
    try {
      const [ann, bob] = r.copies
      opDelete(ann.ed, at('1.0.1.0', 0, '1.1.0.0', 5))
      await r.settle()
      opEnter(ann.ed, at('1.1.0.0'))
      await r.settle()
      bob.ed.pasteRich(at('1.1.0.0'), clipboard(BLOCKS['one cell of three paragraphs']))
      await r.settle()
      ann.ed.undo()
      await r.settle()
      ann.ed.undo()
      const undone = sure(await r.same())
      expect(JSON.stringify(undone)).toContain('"right"')
      expect(JSON.stringify(undone)).toContain('["e",null],["f",null],["g",null]')
      ann.ed.redo()
      await r.settle()
      ann.ed.undo()
      expect(sure(await r.same())).toEqual(undone)
    } finally {
      r.close()
    }
  })

  test('an empty cell pasted over a cell of empty paragraphs leaves one', async () => {
    const cell = (inside: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inside}</w:tc>`
    const r = await cellRoom(['Ann', 'Bob'], bareDocx(`<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>${cell(para('') + para('') + para(''))}${cell(para('x'))}</w:tr></w:tbl>${para('tail')}`))
    try {
      const [ann] = r.copies
      ann.ed.pasteRich(at('0.0.0.0', 0, '0.0.1.0', 1), clipboard('<tr><td></td><td>y</td></tr>'))
      expect(sure(await r.same())[0]).toEqual([[['1×1', ['', undefined]], ['1×1', ['y', undefined]]]])
    } finally {
      r.close()
    }
  })

  const sure = (blocks: Parameters<typeof shown>[0]) => shown(blocks, true)
  Object.entries(PLACES).forEach(([place, sel], i) => {
    test(`into ${place}`, async () => {
      for (const [k, [what, rows]] of Object.entries(BLOCKS).entries()) {
        // (one cell is no block of cells: over several it is not taken)
        if ((what.startsWith('one cell') && place.startsWith('cells')) || (k && (i + k) % 4 && !process.env.ALL)) continue
        const results: unknown[] = []
        for (const tracking of [false, true]) {
          const r = await cellRoom()
          try {
            const [, bob] = r.copies
            const was = shown(await r.same())
            bob.ed.tracking = tracking
            bob.ed.pasteRich(sel, clipboard(rows))
            const now = shown(await r.same())
            expect([what, now]).not.toEqual([what, was])
            // (one who comes later has the same, from the history or from a snapshot)
            await r.enter('Cid', (i + k) % 2 === 1)
            expect(shown(await r.same())).toEqual(now)
            bob.ed.undo()
            expect([what, shown(await r.same())]).toEqual([what, was])
            bob.ed.redo()
            expect(shown(await r.same())).toEqual(now)
            const [ann, , cid] = r.copies
            const judge = [ann, bob, cid][(i + k) % 3]
            if (tracking) {
              // (rows and columns it needed stay: they are no tracked changes)
              judge.ed.review(false, true)
              const back = shown(await r.same())
              // (nor is a picture taken out one, but where the file asks for nothing else: see docx-tracks-only-random.test.ts)
              const seen = (x: unknown) => JSON.stringify(x).replaceAll('|<img>', '')
              if (JSON.stringify(now).split('×').length === JSON.stringify(was).split('×').length) expect([what, seen(back)]).toEqual([what, seen(was)])
              judge.ed.undo()
              expect([what, shown(await r.same())]).toEqual([what, now])
            }
            judge.ed.review(true, true)
            results.push(sure(await r.same()))
          } finally {
            r.close()
          }
        }
        // (accepted, it is what a paste without Suggesting gives)
        expect([what, results[1]]).toEqual([what, results[0]])
      }
    }, 60_000)
  })

  test('undone by the one who pasted, alone too, and cells cut while Suggesting', async () => {
    for (const paste of [true, false]) {
      const r = await cellRoom(['Bob'])
      try {
        const [bob] = r.copies
        const was = shown(await r.same())
        bob.ed.tracking = true
        const all = at('1.0.0.0', 0, '1.3.0.0', 5)
        if (paste) bob.ed.pasteRich(at('1.2.0.0'), clipboard(BLOCKS['two paragraphs beside one']))
        else bob.ed.copy(all, clipboard(''), true)
        expect(shown(await r.same())).not.toEqual(was)
        bob.ed.undo()
        expect(shown(await r.same())).toEqual(was)
      } finally {
        r.close()
      }
    }
  })
})

/** where a person can be: every paragraph, those of cells too */
const places = (c: Copy, blocks: Block[] = c.st.blocks, pre = ''): { pa: string; n: number }[] =>
  blocks.flatMap((b, i) =>
    b.t === 'tbl' ? b.rows.flatMap((r, ri) => r.cells.flatMap((x, ci) => places(c, x.blocks, `${pre}${i}.${ri}.${ci}.`))) : b.t === 'p' && c.ed.para(`${pre}${i}`) ? [{ pa: `${pre}${i}`, n: plen(b.runs as RRun[]) }] : [],
  )

test('cells pasted while others type, press Enter, delete, undo and judge in the same table', async () => {
  const [from, n] = [Number(process.env.FROM ?? 1), Number(process.env.SEEDS ?? 8)]
  const failed: string[] = []
  for (let seed = from; seed < from + n; seed++) {
    const rng = new Rng(seed)
    const steps: string[] = []
    const r = await cellRoom(rng.chance(0.5) ? ['Ann', 'Bob'] : ['Ann', 'Bob', 'Cid'])
    try {
      for (const c of r.copies) c.ed.tracking = rng.chance(0.7)
      const act = (c: Copy) => {
        const all = places(c)
        const cells = all.filter((x) => x.pa.includes('.'))
        const x = rng.pick(rng.chance(0.85) && cells.length ? cells : all)
        const o = rng.int(x.n + 1)
        const what = rng.pick(['paste', 'paste', 'paste', 'type', 'type', 'type', 'enter', 'back', 'forward', 'del', 'cut', 'undo', 'redo', 'row', 'accept', 'reject', 'track'])
        let sel = at(x.pa, o)
        if ((what === 'paste' && rng.chance(0.3)) || what === 'cut') {
          const y = rng.pick(cells.length ? cells : all)
          sel = at(x.pa, o, y.pa, rng.int(y.n + 1))
        } else if (what === 'del') sel = at(x.pa, o, x.pa, rng.int(x.n + 1))
        const kind = rng.pick(Object.keys(BLOCKS))
        steps.push(`${c.name} ${what} ${sel.a.pa}:${sel.a.o}-${sel.f.pa}:${sel.f.o}${what === 'paste' ? ` ${kind}` : ''}`)
        c.ed.input.lastSel = sel
        if (what === 'paste') c.ed.pasteRich(sel, clipboard(BLOCKS[kind]))
        else if (what === 'type') opInsert(c.ed, sel, c.name[0].toLowerCase())
        else if (what === 'enter') opEnter(c.ed, sel)
        else if (what === 'back') opBackspace(c.ed, sel)
        else if (what === 'forward') opDeleteForward(c.ed, sel)
        else if (what === 'del') opDelete(c.ed, sel)
        else if (what === 'cut') c.ed.copy(sel, clipboard(''), true) && opDelete(c.ed, sel)
        else if (what === 'undo') c.ed.undo()
        else if (what === 'redo') c.ed.redo()
        else if (what === 'row') c.ed.tableOp(rng.pick(['rowBelow', 'colRight', 'delRow'] as const))
        else if (what === 'track') c.ed.tracking = !c.ed.tracking
        else c.ed.review(what === 'accept', rng.chance(0.3))
      }
      for (let i = 0; i < 5; i++) {
        for (const c of rng.chance(0.5) ? r.copies : [...r.copies].reverse()) act(c)
        if (rng.chance(0.6)) await r.settle()
        // (what a snapshot holds is what has been said by then)
        if (i === 2 && rng.chance(0.3)) {
          await r.settle()
          await r.enter('Dan', rng.chance(0.5))
          await r.settle()
        }
      }
      await r.same()
    } catch (e) {
      failed.push(`seed ${seed}: ${steps.join(', ')}\n${(e as Error).message.slice(0, 1200)}`)
    } finally {
      r.close()
    }
  }
  if (failed.length) console.log(`${failed.length} of ${n}: ${failed.map((f) => /\d+/.exec(f)![0]).join()}\n${failed.slice(0, Number(process.env.SHOW ?? 3)).join('\n\n')}`)
  expect(failed).toHaveLength(0)
}, 3_600_000)

describe('concurrent typing in cells while another pastes cells over them or cuts them (#1190)', () => {
  const cell = (text: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`
  const row = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`
  const doc = async () => {
    const { bareDocx, para } = await import('./docx-builder')
    return bareDocx(
      `${para('above')}<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${[
        row(cell('left'), cell('right')),
        row(cell('below'), cell('other')),
      ].join('')}</w:tbl>${para('below')}`,
    )
  }

  async function wiredRoom(custom?: Blob) {
    const [{ startCollab }, { docxHost }, { CollabHub }, { DocumentClient }, { BlobSource }, { ZipArchive }, { Wire }] = await Promise.all([
      import('../src/collab'),
      import('../src/collab/docx-host'),
      import('../src/collab/hub'),
      import('../src/core/worker/client'),
      import('../src/core/source'),
      import('../src/core/zip'),
      import('./collab-fuzz-lib'),
    ])
    const src = custom ?? (await doc())
    const hub = new CollabHub()
    const wires = [new Wire(hub), new Wire(hub)]
    const open = async (name: string, wire: InstanceType<typeof Wire>) => {
      const client = await DocumentClient.open(src, { worker: false })
      const { editor: ed, st } = await docxHost(client)
      ed.input.sel = () => ed.input.lastSel
      ed.author = () => name
      const collab = startCollab(client, { transport: wire, room: 'd', user: { name } })
      return { name, client, ed, st, collab }
    }
    const copies = [await open('Ann', wires[0]), await open('Bo', wires[1])]
    const idle = async () => {
      for (let i = 0; i < 4; i++) {
        await Bun.sleep(1)
        await Promise.all(copies.map((c) => c.collab.session.idle()))
      }
    }
    const flush = async (order: [number, number]) => {
      for (const i of order) while (wires[i].deliverUp());
      await idle()
      for (let round = 0; round < 8; round++) {
        for (const i of order) while (wires[i].deliverUp());
        await idle()
        for (const i of order) while (wires[i].deliverDown());
        await idle()
        if (copies.every((c) => !c.collab.pending && c.collab.status === 'live' && !c.ed.busy) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) break
      }
      expect(copies.map((c) => [c.collab.pending, c.collab.status])).toEqual([[0, 'live'], [0, 'live']])
    }
    const same = async () => {
      const all = await Promise.all(
        copies.map(async (c) => {
          const blob = (await c.client.call('save')) as Blob
          const zip = await ZipArchive.open(new BlobSource(blob))
          return { shows: shown(c.st.blocks), xml: await zip.text('word/document.xml'), digest: await c.client.direct('collab.digest'), blob }
        }),
      )
      expect(all[1].shows).toEqual(all[0].shows)
      expect(all[1].xml).toBe(all[0].xml)
      expect(all[1].digest).toBe(all[0].digest)
      const again = await DocumentClient.open(all[0].blob, { worker: false })
      try {
        expect(shown((await docxHost(again)).st.blocks)).toEqual(all[0].shows)
      } finally {
        again.destroy()
      }
      return copies[0].st.blocks
    }
    const rowTexts = (blocks: Block[]) => {
      const tbl = blocks.find((b) => b.t === 'tbl')!
      return tbl.rows.map((r) => r.cells.map((c) => c.blocks.map((b) => (b.t === 'p' ? b.runs.map((x) => (x.t === 'text' ? x.text : '')).join('') : ''))))
    }
    await flush([0, 1])
    return { copies, idle, flush, same, rowTexts, close: () => copies.forEach((c) => (c.collab.close(), c.client.destroy())) }
  }

  for (const [label, order] of [['Ann first', [0, 1]] as const, ['Bo first', [1, 0]] as const]) {
    test(`paste cells while Bo types in right (${label}), then Ann undoes`, async () => {
      const r = await wiredRoom()
      try {
        const [ann, bo] = r.copies
        ann.ed.pasteRich(at('1.0.0.0', 0), clipboard('<tr><td>AA</td><td>BB</td></tr>'))
        opInsert(bo.ed, at('1.0.1.0', 5), 'Z')
        await r.idle()
        await r.flush([...order])
        expect(r.rowTexts(await r.same())[0]).toEqual([['AA'], ['BBZ']])
        ann.ed.undo()
        await r.idle()
        await r.flush([...order])
        expect(r.rowTexts(await r.same())[0]).toEqual([['left'], ['rightZ']])
      } finally {
        r.close()
      }
    })

    test(`paste cells while Bo presses Enter and types a new line in right (${label})`, async () => {
      const r = await wiredRoom()
      try {
        const [ann, bo] = r.copies
        ann.ed.pasteRich(at('1.0.0.0', 0), clipboard('<tr><td>AA</td><td>BB</td></tr>'))
        opEnter(bo.ed, at('1.0.1.0', 5))
        opInsert(bo.ed, at('1.0.1.1', 0), 'Z')
        await r.idle()
        await r.flush([...order])
        expect(r.rowTexts(await r.same())[0]).toEqual([['AA'], ['BB', 'Z']])
      } finally {
        r.close()
      }
    })

    test(`cut cells while Bo types in right (${label}), then Ann undoes`, async () => {
      const r = await wiredRoom()
      try {
        const [ann, bo] = r.copies
        const sel = at('1.0.0.0', 0, '1.0.1.0', 5)
        ann.ed.copy(sel, clipboard(''), true)
        ann.ed.remove(sel)
        opInsert(bo.ed, at('1.0.1.0', 5), 'Z')
        await r.idle()
        await r.flush([...order])
        expect(r.rowTexts(await r.same())[0]).toEqual([[''], ['Z']])
        ann.ed.undo()
        await r.idle()
        await r.flush([...order])
        expect(r.rowTexts(await r.same())[0]).toEqual([['left'], ['Zright']])
      } finally {
        r.close()
      }
    })

    test(`paste that grows the table while Bo types in an existing cell (${label})`, async () => {
      const r = await wiredRoom()
      try {
        const [ann, bo] = r.copies
        ann.ed.pasteRich(at('1.0.0.0', 0), clipboard('<tr><td>AA</td><td>BB</td></tr><tr><td>CC</td><td>DD</td></tr><tr><td>EE</td><td>FF</td></tr>'))
        opInsert(bo.ed, at('1.0.1.0', 5), 'Z')
        await r.idle()
        await r.flush([...order])
        expect(r.rowTexts(await r.same())).toEqual([[['AA'], ['BBZ']], [['CC'], ['DD']], [['EE'], ['FF']]])
      } finally {
        r.close()
      }
    })
  }

  test('pasting a row with a different picture replaces the existing picture', async () => {
    const { bareDocx, para } = await import('./docx-builder')
    const PNG_A = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
    const PNG_B = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg=='
    const pic = (rid: string, id: number, name: string) =>
      `<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><wp:extent cx="914400" cy="914400"/><wp:docPr id="${id}" name="${name}"/><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${id}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="914400"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`
    const tc = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
    const src = await bareDocx(
      `${para('above')}<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${[
        row(tc(pic('rIdA', 1, 'PicA')), tc(para('k'))),
        row(tc(pic('rIdB', 2, 'PicB')), tc(para('k'))),
      ].join('')}</w:tbl>${para('below')}`,
      {
        files: {
          'word/media/a.png': Uint8Array.from(atob(PNG_A), (c) => c.charCodeAt(0)),
          'word/media/b.png': Uint8Array.from(atob(PNG_B), (c) => c.charCodeAt(0)),
        },
        rels:
          '<Relationship Id="rIdA" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/a.png"/>' +
          '<Relationship Id="rIdB" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/b.png"/>',
        types: '<Default Extension="png" ContentType="image/png"/>',
      },
    )
    const r = await wiredRoom(src)
    try {
      const [ann] = r.copies
      const targetAt = (blocks: Block[], ri: number) => {
        const tbl = blocks.find((b) => b.t === 'tbl')!
        const p = tbl.rows[ri].cells[0].blocks[0]
        const img = p.t === 'p' ? p.runs.find((x) => x.t === 'img') : undefined
        return img?.t === 'img' ? img.target : undefined
      }
      const targetA = targetAt(ann.st.blocks, 0)
      const targetB = targetAt(ann.st.blocks, 1)
      expect(targetA).toBeTruthy()
      expect(targetB).toBeTruthy()
      expect(targetA).not.toBe(targetB)

      const dt = clipboard('')
      ann.ed.copy(at('1.1.0.0', 0, '1.1.1.0', 1), dt, false)
      ann.ed.pasteRich(at('1.0.0.0', 0), dt)
      await r.idle()
      await r.flush([0, 1])
      const after = await r.same()
      expect(targetAt(after, 0)).toBe(targetB)

      ann.ed.undo()
      await r.idle()
      await r.flush([0, 1])
      expect(targetAt(await r.same(), 0)).toBe(targetA)
    } finally {
      r.close()
    }
  })

  test('pasting plain text over identically worded bold text from the file replaces its formatting', async () => {
    const { bareDocx, para } = await import('./docx-builder')
    const tc = (inner: string) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`
    const src = await bareDocx(
      `${para('above')}<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${[
        row(tc('<w:p><w:r><w:rPr><w:b/></w:rPr><w:t>Total</w:t></w:r></w:p>'), tc(para('k'))),
        row(tc('<w:p><w:r><w:t>Total</w:t></w:r></w:p>'), tc(para('k'))),
      ].join('')}</w:tbl>${para('below')}`,
    )
    const r = await wiredRoom(src)
    try {
      const [ann] = r.copies
      const isBold = (blocks: Block[], ri: number) => {
        const tbl = blocks.find((b) => b.t === 'tbl')!
        const p = tbl.rows[ri].cells[0].blocks[0]
        const run = p.t === 'p' ? p.runs.find((x) => x.t === 'text' && x.text === 'Total') : undefined
        return !!(run?.t === 'text' && run.s?.b)
      }
      expect(isBold(ann.st.blocks, 0)).toBe(true)
      expect(isBold(ann.st.blocks, 1)).toBe(false)

      const dt = clipboard('')
      ann.ed.copy(at('1.1.0.0', 0, '1.1.1.0', 1), dt, false)
      ann.ed.pasteRich(at('1.0.0.0', 0), dt)
      await r.idle()
      await r.flush([0, 1])
      const after = await r.same()
      expect(isBold(after, 0)).toBe(false)

      ann.ed.undo()
      await r.idle()
      await r.flush([0, 1])
      expect(isBold(await r.same(), 0)).toBe(true)
    } finally {
      r.close()
    }
  })
})

