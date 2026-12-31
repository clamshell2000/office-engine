/** Rows and columns inserted inside a group of the outline are part of it (#1709) */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { foldGroup, groupsOf } from '../src/core/xlsx/outline'
import type { SheetOp } from '../src/core/xlsx/types'
import { book, openBook, unzip } from './xlsx-builder'

/** rows with the levels of `levels` (row 1 first), a number in each; `more`: attributes of a row besides */
const grid = (levels: number[], more: Record<number, string> = {}) => levels.map((l, i) => `<row r="${i + 1}"${l ? ` outlineLevel="${l}"` : ''}${more[i + 1] ?? ''}><c r="A${i + 1}"><v>${i + 1}</v></c></row>`).join('')
const cols = (list: [min: number, max: number, width: number, level: number][]) => `<cols>${list.map(([a, b, w, l]) => `<col min="${a}" max="${b}" width="${w}" customWidth="1"${l ? ` outlineLevel="${l}"` : ''}/>`).join('')}</cols>`
const file = (rows: string, head = '', tail = '') => book({ sheets: [{ name: 'S', head, rows, tail }] })

/** the levels of the saved file: of its rows by number, of its columns by run */
const saved = async (blob: Blob) => {
  const xml = await (await unzip(blob)).text('xl/worksheets/sheet1.xml')
  const rows: Record<number, number> = {}
  for (const [, r, x] of xml.matchAll(/<row r="(\d+)"([^>]*)>/g)) if (/ outlineLevel="(\d)"/.test(x)) rows[Number(r)] = Number(/ outlineLevel="(\d)"/.exec(x)![1])
  const runs = [...xml.matchAll(/<col ([^>]*)>/g)].map(([, x]) => [/min="(\d+)"/, /max="(\d+)"/, /outlineLevel="(\d)"/].map((p) => Number(p.exec(x)?.[1] ?? 0)))
  return { rows, runs, xml }
}
const start = async (blob: Blob) => {
  const o = await openBook(blob)
  const op = (x: SheetOp) => o.engine.call('xlsx.sheetOp', [0, x]) as Promise<any>
  return { ...o, op, outline: () => o.engine.call('xlsx.outline', [0]) as Promise<any>, undo: () => o.engine.call('xlsx.undo', []), redo: () => o.engine.call('xlsx.redo', []), saved: async () => saved((await o.save()).blob) }
}

/** mulberry32 */
const random = (seed: number) => () => {
  let t = (seed += 0x6d2b79f5)
  t = Math.imul(t ^ (t >>> 15), t | 1)
  t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296
}

describe('inserted inside a group (#1709)', () => {
  test('a row is part of the group, which folds as a whole; one Undo; saved so', async () => {
    const o = await start(await file(grid([0, 1, 1, 1, 0])))
    await o.op({ op: 'insertRows', at: 2, n: 1 })
    expect((await o.saved()).rows).toEqual({ 2: 1, 3: 1, 4: 1, 5: 1 })
    const lines = (await o.outline()).rows
    const groups = groupsOf(lines, true)
    expect(groups).toEqual([{ level: 1, a: 1, b: 4, at: 5 }])
    const res = await o.op({ op: 'outline', axis: 'rows', ...foldGroup(lines, groups, groups[0], false) })
    expect(res.layout.rowSizes.filter((x: [number, number]) => x[1] === 0).map((x: [number, number]) => x[0]).sort()).toEqual([1, 2, 3, 4])
    await o.undo()
    await o.undo()
    expect((await o.saved()).rows).toEqual({ 2: 1, 3: 1, 4: 1 })
    await o.redo()
    expect((await o.saved()).rows).toEqual({ 2: 1, 3: 1, 4: 1, 5: 1 })
  })

  test('at the edges of a group it is not part of it, between two levels it has the lower one', async () => {
    const levels = [0, 1, 2, 2, 1, 0, 3]
    for (const [at, want] of [[0, 0], [1, 0], [2, 1], [3, 2], [4, 1], [5, 0], [6, 0], [7, 0], [9, 0]] as const) {
      const o = await start(await file(grid(levels)))
      await o.op({ op: 'insertRows', at, n: 2 })
      const all = [...levels, 0, 0]
      all.splice(at, 0, want, want)
      expect({ at, rows: (await o.saved()).rows }).toEqual({ at, rows: Object.fromEntries(all.map((l, i) => [i + 1, l]).filter(([, l]) => l)) })
    }
  })

  test('with the height and the format of the row above, or of the first row of a table under its header', async () => {
    const o = await start(await file(grid([1, 1, 1], { 1: ' ht="40" customHeight="1" s="0" customFormat="1"' })))
    await o.op({ op: 'insertRows', at: 1, n: 1 })
    expect((await o.saved()).xml).toContain('<row r="2" ht="40" customHeight="1" s="0" customFormat="1" outlineLevel="1"')
    const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const t = await start(
      await book({
        sheets: [{ name: 'S', rows: '<row r="1" outlineLevel="1"><c r="A1" t="inlineStr"><is><t>head</t></is></c></row>' + grid([1, 1, 0]).slice(grid([1]).length), tail: '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>' }],
        parts: {
          'xl/worksheets/_rels/sheet1.xml.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${R}/table" Target="../tables/table1.xml"/></Relationships>`,
          'xl/tables/table1.xml': '<table xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" id="1" name="T" displayName="T" ref="A1:A2"><tableColumns count="1"><tableColumn id="1" name="head"/></tableColumns></table>',
        },
      }),
    )
    await t.op({ op: 'insertRows', at: 1, n: 1 })
    expect((await t.saved()).rows).toEqual({ 1: 1, 2: 1, 3: 1 })
  })

  test('a row put into a folded group shows, and opens and folds with it', async () => {
    const o = await start(await file(grid([0, 1, 1, 0], { 2: ' hidden="1"', 3: ' hidden="1"', 4: ' collapsed="1"' })))
    await o.op({ op: 'insertRows', at: 2, n: 1 })
    const lines = (await o.outline()).rows
    expect(lines.map((l: any) => [l.i, l.level, l.hidden])).toEqual([[1, 1, true], [2, 1, false], [3, 1, true], [4, 0, false]])
    expect(groupsOf(lines, true)).toEqual([{ level: 1, a: 1, b: 3, at: 4 }])
  })

  test('columns: also between two of a group whose widths differ', async () => {
    for (const [list, at, want] of [
      // (one run of columns alike took the new one in before, too)
      [[[2, 4, 10, 1]], 2, [[2, 5, 1]]],
      [[[2, 2, 10, 1], [3, 3, 20, 1]], 2, [[2, 3, 1], [4, 4, 1]]],
      [[[2, 2, 10, 2], [3, 3, 20, 1]], 2, [[2, 2, 2], [3, 3, 1], [4, 4, 1]]],
      [[[2, 2, 10, 1], [3, 3, 20, 0]], 2, [[2, 2, 1], [3, 3, 0], [4, 4, 0]]],
      [[[1, 1, 20, 0], [2, 3, 10, 1]], 1, [[1, 2, 0], [3, 4, 1]]],
    ] as [[number, number, number, number][], number, number[][]][]) {
      const o = await start(await file(grid([0]), cols(list)))
      const before = await o.saved()
      await o.op({ op: 'insertCols', at, n: 1 })
      expect((await o.saved()).runs).toEqual(want)
      await o.undo()
      expect((await o.saved()).runs).toEqual(before.runs)
    }
  })

  test('a level the file has damaged is none, or the deepest there is', async () => {
    const o = await start(await file(grid([0]) + '<row r="2" outlineLevel="99"/><row r="3" outlineLevel="12"/><row r="4" outlineLevel="-2"/><row r="5" outlineLevel="-1"/><row r="6" outlineLevel="x"/><row r="7" outlineLevel="1"/>'))
    for (const at of [6, 5, 4, 3, 2]) await o.op({ op: 'insertRows', at, n: 1 })
    const xml = (await o.saved()).xml
    expect([3, 5, 7, 9, 11].map((r) => new RegExp(`<row r="${r}"[^>]*outlineLevel="([^"]*)"`).exec(xml)?.[1])).toEqual(['7', undefined, undefined, undefined, undefined])
  })

  test('in a room every copy has the same groups, also after Undo by one of them', async () => {
    const hub = new CollabHub()
    const src = await file(grid([0, 1, 1, 1, 0]), cols([[2, 2, 10, 1], [3, 3, 20, 1]]))
    const copies = await Promise.all(
      [0, 1].map(async (i) => {
        const client = await DocumentClient.open(src, { worker: false })
        return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 5 * (i + 1)), room: 'x', user: { name: `u${i}` } }) }
      }),
    )
    const settle = async () => {
      const cs: Collab[] = copies.map((c) => c.collab)
      for (let i = 0; i < 400; i++) {
        await new Promise((r) => setTimeout(r, 10))
        await Promise.all(cs.map((c) => c.session.idle()))
        if (cs.every((c) => c.pending === 0 && c.status === 'live') && new Set(cs.map((c) => c.session.rev)).size === 1) return
      }
      throw new Error('did not settle')
    }
    const same = async () => {
      await settle()
      const digests = await Promise.all(copies.map((c) => c.client.direct('collab.digest')))
      expect(digests[0]).toEqual(digests[1])
      return Promise.all(copies.map(async (c) => (await saved((await c.client.call('save')) as Blob)).rows))
    }
    await settle()
    // both at once, at two places of one group
    await Promise.all([copies[0].client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 2, n: 1 }), copies[1].client.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 3, n: 2 })])
    await copies[1].client.call('xlsx.sheetOp', 0, { op: 'insertCols', at: 2, n: 1 })
    const all = { 2: 1, 3: 1, 4: 1, 5: 1, 6: 1, 7: 1 }
    expect(await same()).toEqual([all, all])
    await copies[0].client.call('xlsx.undo')
    const less = { 2: 1, 3: 1, 4: 1, 5: 1, 6: 1 }
    expect(await same()).toEqual([less, less])
    await copies[0].client.call('xlsx.redo')
    expect(await same()).toEqual([all, all])
  })
  test('made-up groups, inserted in and deleted from, with Undo and Redo: the levels are those of a plain list', async () => {
    const rounds = Number(process.env.OE_ROUNDS ?? 60)
    expect(rounds).toBeGreaterThan(0)
    let within = 0
    for (let seed = 1; seed <= rounds; seed++) {
      const next = random(seed)
      const rnd = (n: number) => Math.floor(next() * n)
      const axis = rnd(2) ? 'Rows' : 'Cols'
      let levels = Array.from({ length: 8 }, () => (rnd(3) ? rnd(3) : 0))
      // (columns of a few widths: alike or not, runs are cut where they differ)
      const o = await start(axis === 'Rows' ? await file(grid(levels)) : await file(grid([0]), cols(levels.map((l, i) => [i + 1, i + 1, 10 + rnd(2) * 10, l]))))
      const read = async () => {
        const s = await o.saved()
        const out: number[] = []
        if (axis === 'Rows') for (const [r, l] of Object.entries(s.rows)) out[Number(r) - 1] = l
        else for (const [a, b, l] of s.runs) for (let c = a; c <= b; c++) out[c - 1] = l
        return Array.from({ length: 40 }, (_, i) => out[i] ?? 0)
      }
      const past: number[][] = []
      let future: number[][] = []
      for (let k = 0; k < 6; k++) {
        const what = rnd(6)
        if (what === 0 && past.length) {
          await o.undo()
          future.push(levels)
          levels = past.pop()!
        } else if (what === 1 && future.length) {
          await o.redo()
          past.push(levels)
          levels = future.pop()!
        } else {
          const at = rnd(10)
          const n = 1 + rnd(3)
          past.push(levels)
          future = []
          levels = [...levels]
          while (levels.length < at + n) levels.push(0)
          if (what === 2) levels.splice(at, n)
          else {
            const level = at ? Math.min(levels[at - 1], levels[at]) : 0
            if (level) within++
            levels.splice(at, 0, ...Array.from({ length: n }, () => level))
          }
          await o.op({ op: `${what === 2 ? 'delete' : 'insert'}${axis}`, at, n } as SheetOp)
        }
        expect({ seed, k, axis, levels: await read() }).toEqual({ seed, k, axis, levels: Array.from({ length: 40 }, (_, i) => levels[i] ?? 0) })
      }
    }
    // (that rows did come inside groups: about one in every two rounds)
    expect(within).toBeGreaterThan(rounds / 4)
  })
})
