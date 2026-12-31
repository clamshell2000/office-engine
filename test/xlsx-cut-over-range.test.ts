/** cut cells pasted over cells a formula reads: the cells written over are none of its own any more (#1585) */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { moveRefsInFormula } from '../src/core/xlsx/formula'
import type { SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { at, book, openBook, rows, unzip, type BookSpec, type Opened } from './xlsx-builder'

const R = (s: string) => {
  const [a, b = a] = s.split(':').map(at)
  return { r0: a.r, c0: a.c, r1: b.r, c1: b.c }
}
/** what the view sends for a cut of `src` pasted with its top left at `to` */
function pasteOf(clip: XlsxClip, to: string): SheetOp {
  const [d, g] = [at(to), clip.range]
  const [h, w] = clip.size ?? [g.r1 - g.r0 + 1, g.c1 - g.c0 + 1]
  return { op: 'paste', range: { r0: d.r, c0: d.c, r1: d.r + h - 1, c1: d.c + w - 1 }, cells: clip.cells, ...(clip.size ? { size: clip.size } : {}), from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true }
}
const cut = async (o: Opened, src: string, to: string, from = 0, sheet = from) => (await o.engine.call('xlsx.sheetOp', [sheet, pasteOf((await o.engine.call('xlsx.copy', [from, R(src), true])) as XlsxClip, to)])) as any
const see = (o: Opened, ...cells: string[]) => Promise.all(cells.map(async (x) => `${await o.formula(0, at(x).r, at(x).c)} ${await o.shown(0, at(x).r, at(x).c)}`))
const undo = (o: Opened) => o.engine.call('xlsx.undo', [])
const redo = (o: Opened) => o.engine.call('xlsx.redo', [])

/** B1:B6 = 1..6, D1 their sum, D2 the last of them */
const six = (more: Partial<BookSpec> = {}, tail = ''): BookSpec => ({
  sheets: [
    { name: 'S', rows: rows([1, 2, 3, 4, 5, 6].map((n) => [null, n, null, n === 1 ? { f: 'SUM(B1:B6)', v: 21 } : n === 2 ? { f: 'B6', v: 6 } : null])), tail },
    { name: 'T', rows: rows([[{ f: 'SUM(S!B1:B6)', v: 21 }, { f: 'S!B6', v: 6 }]]) },
  ],
  ...more,
})

describe('a cut pasted over cells a formula reads', () => {
  test('the filter of a sheet, its print area and its print titles stay where they are, as a link does; a name of the user follows', async () => {
    const names = '<definedName name="_xlnm._FilterDatabase" localSheetId="0" hidden="1">S!$B$1:$B$6</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">S!$B$1:$B$6</definedName><definedName name="_xlnm.Print_Titles" localSheetId="0">S!$1:$2</definedName><definedName name="All">S!$B$1:$B$6</definedName>'
    const said = async (o: Opened) => {
      const zip = await o.save()
      const all = [...(await zip.text('xl/workbook.xml')).matchAll(/<definedName name="(?:_xlnm\.)?([^"]*)"[^>]*>([^<]*)</g)].map((m) => [m[1], m[2]])
      return { ...Object.fromEntries(all), ref: /<autoFilter ref="([^"]*)"/.exec(await zip.text('xl/worksheets/sheet1.xml'))?.[1] }
    }
    const was = { _FilterDatabase: 'S!$B$1:$B$6', Print_Area: 'S!$B$1:$B$6', Print_Titles: 'S!$1:$2', All: 'S!$B$1:$B$6', ref: 'B1:B6' }
    const open = async () => openBook(await book(six({ names }, '<autoFilter ref="B1:B6"/>')))
    // from beside it, and from another sheet over all of it
    const o = await open()
    await cut(o, 'A1:A2', 'B5')
    expect(await said(o)).toEqual({ ...was, All: 'S!$B$1:$B$4' })
    await undo(o)
    expect(await said(o)).toEqual(was)
    await cut(o, 'C1:C6', 'B1', 1, 0)
    expect(await said(o)).toEqual({ ...was, All: 'S!#REF!' })
    // they go along with their own cells, as before
    const p = await open()
    await cut(p, 'B1:B6', 'B3')
    expect(await said(p)).toMatchObject({ _FilterDatabase: 'S!$B$3:$B$8', Print_Area: 'S!$B$3:$B$8', All: 'S!$B$3:$B$8' })
  })

  test('the cases of the report: the range is where its cells are now, and the cell written over is gone', async () => {
    const o = await openBook(await book(six()))
    await cut(o, 'B1:B5', 'B4')
    expect(await see(o, 'D1', 'D2')).toEqual(['=SUM(B4:B8) 15', '=#REF! #REF!'])
    await undo(o)
    expect(await see(o, 'D1', 'D2')).toEqual(['=SUM(B1:B6) 21', '=B6 6'])
    await redo(o)
    expect(await see(o, 'D1', 'D2')).toEqual(['=SUM(B4:B8) 15', '=#REF! #REF!'])
    await undo(o)
    await cut(o, 'A1:A2', 'B5')
    expect(await see(o, 'D1', 'D2')).toEqual(['=SUM(B1:B4) 10', '=#REF! #REF!'])
  })

  test('formulas of another sheet, a name, a rule and a list; a link goes on leading there; and the saved file', async () => {
    const tail =
      '<conditionalFormatting sqref="F1"><cfRule type="expression" priority="1"><formula>SUM($B$1:$B$6)&gt;3</formula></cfRule></conditionalFormatting>' +
      '<dataValidations count="1"><dataValidation type="list" sqref="G1"><formula1>$B$1:$B$6</formula1></dataValidation></dataValidations><hyperlinks><hyperlink ref="H1" location="S!B6"/></hyperlinks>'
    const spec = six({ names: '<definedName name="All">S!$B$1:$B$6</definedName><definedName name="Last">S!$B$6</definedName>' }, tail)
    spec.sheets[0].rows += rows([[{ f: 'SUM(All)' }, { f: 'Last' }]], 20)
    const o = await openBook(await book(spec))
    await cut(o, 'A1:A2', 'B5')
    expect(await see(o, 'A21', 'B21')).toEqual(['=SUM(All) 10', '=Last #REF!'])
    const zip = await o.save()
    const sheet = await zip.text('xl/worksheets/sheet1.xml')
    expect(sheet).toContain('<formula>SUM($B$1:$B$4)&gt;3</formula>')
    expect(sheet).toContain('<formula1>$B$1:$B$4</formula1>')
    expect(sheet).toContain('location="S!B6"')
    const names = await zip.text('xl/workbook.xml')
    expect(names).toContain('>S!$B$1:$B$4<')
    expect(names).toMatch(/name="Last"[^>]*>S?!?#REF!</)
    const two = await zip.text('xl/worksheets/sheet2.xml')
    expect(two).toContain('SUM(S!B1:B4)')
    expect(two).toContain('S!#REF!')
    const re = await openBook(zip.blob)
    expect(await see(re, 'D1', 'D2')).toEqual(['=SUM(B1:B4) 10', '=#REF! #REF!'])
  })

  test('cut from another sheet, and a formula of the block that reads what the block is put on', async () => {
    const o = await openBook(await book(six()))
    await o.load(1)
    await cut(o, 'E1:E2', 'B1', 1, 0)
    expect(await see(o, 'D1', 'D2')).toEqual(['=SUM(B3:B6) 18', '=B6 6'])
    await undo(o)
    await o.set(0, 'C1', '=B6*2')
    await cut(o, 'B1:C1', 'B6')
    expect(await see(o, 'C6', 'D1')).toEqual(['=#REF!*2 #REF!', '=SUM(B2:B6) 15'])
  })
})

describe('the reference alone', () => {
  const moved = (text: string, src: string, to: string, from = 'S') => {
    const [g, d] = [R(src), at(to)]
    return moveRefsInFormula(text, { from, to: 'S', ...g, dr: d.r - g.r0, dc: d.c - g.c0, over: true }, 'S')
  }
  test.each([
    // written over at one end, across all of it
    ['SUM(B1:B6)', 'E1:E2', 'B1', 'SUM(B3:B6)'],
    ['SUM($B$1:B$6)', 'E1:E9', 'B5', 'SUM($B$1:B$4)'],
    ['SUM(B2:F2)', 'H1:I9', 'E1', 'SUM(B2:D2)'],
    ['SUM(B2:F2)', 'H1:I9', 'B1', 'SUM(D2:F2)'],
    // all of it
    ['SUM(B1:B6)', 'E1:E6', 'B1', 'SUM(#REF!)'],
    ['S!B6+T!B6', 'E1', 'B6', 'S!#REF!+T!B6'],
    // in the middle, a part of the width, whole columns and rows
    ['SUM(B1:B6)', 'E1:E2', 'B3', 'SUM(B1:B6)'],
    ['SUM(B1:C6)', 'E1:E6', 'C1', 'SUM(B1:B6)'],
    ['SUM(B1:C6)', 'E1:E2', 'C5', 'SUM(B1:C6)'],
    ['SUM(B:B)+SUM(2:2)', 'E1:E2', 'B2', 'SUM(B:B)+SUM(2:2)'],
    ['SUM(B:B)', 'E1:E1048576', 'B1', 'SUM(#REF!)'],
    ['SUM(B:C)', 'E1:E1048576', 'B1', 'SUM(C:C)'],
    // cells of its own went over the rest
    ['SUM(B1:B6)', 'B1:B5', 'B4', 'SUM(B4:B8)'],
    ['SUM(B1:B6)', 'B1:B5', 'B2', 'SUM(B2:B6)'],
    ['SUM(B1:B6)', 'B2:B6', 'B1', 'SUM(B1:B5)'],
    ['SUM(B1:B6)', 'B1:B3', 'B5', 'SUM(B4:B7)'],
    ['SUM(B1:B6)', 'B1:B2', 'B5', 'SUM(B3:B6)'],
    ['SUM(B1:B6)', 'B6', 'B1', 'SUM(B1:B5)'],
    ['SUM(B3:B8)', 'B6:B8', 'B2', 'SUM(B2:B5)'],
    ['SUM(B2:G2)', 'B2:D2', 'F2', 'SUM(E2:H2)'],
    // moved over its middle, or further out: as it was before
    ['SUM(B1:B6)', 'B1', 'B3', 'SUM(B1:B6)'],
    ['SUM(B2:B7)', 'B7', 'B9', 'SUM(B2:B9)'],
    ['SUM(S:T!B1:B6)', 'E1:E6', 'B1', 'SUM(S:T!B1:B6)'],
  ])('%s, %s cut to %s: %s', (text, src, to, want) => expect(moved(text, src, to)).toBe(want))

  test('cut from another sheet it is written over all the same; a move that wrote nothing over takes nothing', () => {
    expect(moved('SUM(B1:B6)+B6', 'B5:B6', 'B5', 'T')).toBe('SUM(B1:B4)+#REF!')
    expect(moveRefsInFormula('SUM(B1:B6)', { from: 'T', to: 'S', ...R('E1:E2'), dr: 0, dc: -3 }, 'S')).toBe('SUM(B1:B6)')
  })
})

describe('in a room', () => {
  async function room(file: Blob, people: number) {
    const hub = new CollabHub()
    const copies: { client: DocumentClient; collab: Collab }[] = []
    for (let i = 0; i < people; i++) {
      const client = await DocumentClient.open(file, { worker: false })
      for (const s of [0, 1]) await client.call('xlsx.load', s)
      const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name: `p${i}` } })
      while (collab.status !== 'live') await Bun.sleep(2)
      copies.push({ client, collab })
    }
    const settle = async () => {
      for (;;) {
        await Promise.all(copies.map((c) => c.collab.session.idle()))
        if (copies.every((c) => !c.collab.pending) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
        await Bun.sleep(2)
      }
    }
    /** the formulas of the saved files, the same in every copy */
    const same = async () => {
      await settle()
      const digests = await Promise.all(copies.map((c) => c.client.direct('collab.digest')))
      for (const d of digests) expect(d).toEqual(digests[0])
      const all = await Promise.all(copies.map(async (c) => {
        const z = await unzip(await c.client.call('save'))
        return [...((await z.text('xl/worksheets/sheet1.xml')) + (await z.text('xl/worksheets/sheet2.xml'))).matchAll(/<f>([^<]*)</g)].map((m) => m[1])
      }))
      for (const x of all) expect(x).toEqual(all[0])
      return all[0]
    }
    const close = () => copies.forEach((c) => (c.collab.close(), c.client.destroy()))
    return { copies, settle, same, close }
  }
  const cutIn = async (c: DocumentClient, src: string, to: string) => c.call('xlsx.sheetOp', 0, pasteOf((await c.call('xlsx.copy', 0, R(src), true)) as XlsxClip, to))

  test('every copy has it, Undo gives the references back, and a formula typed meanwhile reads what is left', async () => {
    const r = await room(await book(six()), 2)
    const [a, b] = r.copies.map((c) => c.client)
    const first = await r.same()
    await cutIn(a, 'B1:B5', 'B4')
    const over = await r.same()
    expect(over).toEqual(['SUM(B4:B8)', '#REF!', 'SUM(S!B4:B8)', 'S!#REF!'])
    await b.call('xlsx.set', 0, [{ ...at('J9'), input: '1' }])
    await r.settle()
    await a.call('xlsx.undo')
    expect(await r.same()).toEqual(first)
    await a.call('xlsx.redo')
    expect(await r.same()).toEqual(over)
    await a.call('xlsx.undo')
    await r.settle()
    await Promise.all([cutIn(a, 'A1:A2', 'B5'), b.call('xlsx.set', 0, [{ ...at('D4'), input: '=SUM(B1:B6)' }])])
    expect((await r.same()).filter((x) => x === 'SUM(B1:B4)').length).toBe(2)
    r.close()
  })

  test('random edits of three people at once: every copy ends alike', async () => {
    const rounds = Number(process.env.OE_ROUNDS ?? 6)
    for (let seed = 1; seed <= rounds; seed++) {
      let s = seed * 977
      const pick = (n: number) => {
        s = (s + 0x6d2b79f5) | 0
        let t = Math.imul(s ^ (s >>> 15), 1 | s)
        t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
        return ((t ^ (t >>> 14)) >>> 0) % n
      }
      const r = await room(await book(six({ names: '<definedName name="All">S!$B$1:$B$6</definedName>' })), 3)
      const under: Promise<unknown>[] = []
      for (let i = 0; i < 14; i++) {
        const c = r.copies[pick(3)].client
        const how = pick(9)
        const row = 1 + pick(7)
        const run =
          how < 4 ? cutIn(c, `${'ABB'[pick(3)]}${row}:B${row + pick(3)}`, `${'ABBB'[pick(4)]}${1 + pick(8)}`)
          : how === 4 ? c.call('xlsx.sheetOp', 0, { op: pick(2) ? 'insertRows' : 'deleteRows', at: pick(8), n: 1 })
          : how === 5 ? c.call('xlsx.set', pick(2), [{ r: pick(6), c: 5 + pick(2), input: `=SUM(S!B${1 + pick(3)}:B${4 + pick(4)})+S!B${1 + pick(8)}` }])
          : how === 6 ? c.call('xlsx.redo')
          : c.call('xlsx.undo')
        const done = Promise.resolve(run).catch(() => undefined)
        under.push(done)
        if (pick(3)) await done
        if (!pick(3)) await r.settle()
      }
      try {
        await Promise.all(under)
        await r.same()
      } catch (e) {
        console.log('seed', seed)
        throw e
      }
      r.close()
    }
  }, 600_000)
})
