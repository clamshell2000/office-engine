/** A range over whole columns of a table takes in the rows the table gets at its end: in cells, names, charts and rules (#1531) */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { at, openBook, unzip, type Opened } from './xlsx-builder'
import { tableBook, type TableSpec } from './xlsx-table-book'

const open = async (spec?: TableSpec) => {
  const o = await openBook(await tableBook(spec))
  await o.load(1)
  return o
}
/** a row above the totals row, `n` of them */
const above = (o: Opened, n = 1, row = 6) => o.engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: row - 1, n }])
/** as a person types: the table under which it is typed grows */
const type = (o: Opened, ref: string, input: string) => o.engine.call('xlsx.set', [0, [{ ...at(ref), input }], { grow: true }])
const undo = (o: Opened) => o.engine.call('xlsx.undo', [])
const redo = (o: Opened) => o.engine.call('xlsx.redo', [])
const f = (o: Opened, ref: string, sheet = 0) => o.formula(sheet, at(ref).r, at(ref).c)
const v = (o: Opened, ref: string, sheet = 0) => o.shown(sheet, at(ref).r, at(ref).c)
const texts = async (o: Opened) => {
  const s = await o.save()
  return Object.fromEntries(await Promise.all(s.paths.filter((p) => /^xl\/(workbook|worksheets\/sheet\d|charts\/chart\d|tables\/table\d)\.xml$/.test(p)).map(async (p) => [p, await s.text(p)])))
}

describe('a row put in at the end of a table that has a totals row', () => {
  test('is in the sum beside the table, as it is in the total', async () => {
    const o = await open({ cells: { F2: 'SUM(B2:B5)' } })
    await above(o)
    expect(await f(o, 'F2')).toBe('=SUM(B2:B6)')
    await o.set(0, 'B6', '100')
    expect(await Promise.all([v(o, 'F2'), v(o, 'B7')])).toEqual(['110', '110'])
    await undo(o)
    await undo(o)
    expect([await f(o, 'F2'), await v(o, 'F2')]).toEqual(['=SUM(B2:B5)', '10'])
    await redo(o)
    expect(await f(o, 'F2')).toBe('=SUM(B2:B6)')
  })

  test('with the heading, over several columns, from another sheet, two rows at once', async () => {
    const cells = { F2: 'COUNTA(B1:B5)', F3: 'VLOOKUP("New",A2:B5,2,FALSE)', F4: 'SUMIFS(B2:B5,A2:A5,"Pen")', F5: 'SUM($B$2:$B$5)+MAX(B2:B5)', F9: 'ROWS(A1:B5)' }
    const o = await open({ cells, other: { A1: 'SUM(Data!B2:B5)', A3: 'SUM(B2:B5)' } })
    await above(o, 2)
    await o.set(0, 'A6', 'New')
    await o.set(0, 'B6', '7')
    await o.set(0, 'A7', 'Pen')
    await o.set(0, 'B7', '8')
    expect(await Promise.all(['F2', 'F3', 'F4', 'F5', 'F11'].map((x) => f(o, x)))).toEqual(['=COUNTA(B1:B7)', '=VLOOKUP("New",A2:B7,2,FALSE)', '=SUMIFS(B2:B7,A2:A7,"Pen")', '=SUM($B$2:$B$7)+MAX(B2:B7)', '=ROWS(A1:B7)'])
    expect(await Promise.all(['F2', 'F3', 'F4', 'F5', 'F11'].map((x) => v(o, x)))).toEqual(['7', '7', '9', '33', '7'])
    expect([await f(o, 'A1', 1), await v(o, 'A1', 1), await f(o, 'A3', 1)]).toEqual(['=SUM(Data!B2:B7)', '25', '=SUM(B2:B5)'])
  })

  test('not: a part of the rows, past the columns, one cell, a row put in the middle, or under the header', async () => {
    const cells = { F2: 'SUM(B2:B4)', F3: 'SUM(B3:B5)', F4: 'COUNTA(A2:C5)', F5: 'B5', F8: 'SUM(B:B)', F9: 'SUM(B2:B6)' }
    const o = await open({ cells })
    await above(o)
    expect(await Promise.all(['F2', 'F3', 'F4', 'F5', 'F9', 'F10'].map((x) => f(o, x)))).toEqual(['=SUM(B2:B4)', '=SUM(B3:B5)', '=COUNTA(A2:C5)', '=B5', '=SUM(B:B)', '=SUM(B2:B7)'])
    const p = await open({ cells: { F2: 'SUM(B2:B5)' } })
    await above(p, 1, 4)
    expect(await f(p, 'F2')).toBe('=SUM(B2:B6)')
    await above(p, 1, 2)
    expect(await f(p, 'F3')).toBe('=SUM(B3:B7)')
    // (no table there: a range that ends above the row put in is as it was, as before)
    const q = await open({ totals: false, cells: { F2: 'SUM(B2:B5)' } })
    await above(q)
    expect(await f(q, 'F2')).toBe('=SUM(B2:B5)')
  })

  test('a running total, and what is left from a row on, stay what they are; a share of the whole takes the row in', async () => {
    const o = await open({ cells: { F2: 'SUM(B$2:B2)', F3: 'SUM(B$2:B3)', F4: 'SUM(B$2:B4)', F5: 'SUM(B$2:B5)', G2: 'SUM(B2:B$5)', G3: 'SUM(B3:B$5)', H2: 'B2/SUM(B$2:B$5)', H5: 'B5/SUM(B$2:B$5)' } })
    await above(o)
    expect(await Promise.all(['F4', 'F5', 'G2', 'G3', 'H2', 'H5'].map((x) => f(o, x)))).toEqual(['=SUM(B$2:B4)', '=SUM(B$2:B5)', '=SUM(B2:B$5)', '=SUM(B3:B$5)', '=B2/SUM(B$2:B$6)', '=B5/SUM(B$2:B$6)'])
    const p = await open({ share: (r) => `B${r}/SUM(B$2:B$5)` })
    await above(p)
    await p.set(0, 'B6', '10')
    expect(await Promise.all(['C2', 'C5', 'C6'].map((x) => f(p, x)))).toEqual(['=B2/SUM(B$2:B$6)', '=B5/SUM(B$2:B$6)', '=B6/SUM(B$2:B$6)'])
    expect(await v(p, 'C6')).toBe('0.5')
    expect((await texts(p))['xl/tables/table1.xml']).toContain('<calculatedColumnFormula>B2/SUM(B$2:B$6)</calculatedColumnFormula>')
    const q = await open({ share: (r) => `SUM(B$2:B${r})` })
    await above(q)
    await q.set(0, 'B6', '10')
    expect(await Promise.all(['C5', 'C6'].map((x) => v(q, x)))).toEqual(['10', '20'])
  })
})

describe('what is not a cell', () => {
  const spec: TableSpec = {
    names: '<definedName name="Qty">Data!$B$2:$B$5</definedName><definedName name="Part">Data!$B$2:$B$4</definedName><definedName name="_xlnm.Print_Area" localSheetId="0">Data!$A$1:$B$5</definedName>',
    cells: { F2: 'SUM(Qty)' },
    other: { A1: 'SUM(Qty)' },
    chart: 'Data!$B$2:$B$5',
    tail: '<conditionalFormatting sqref="H2:H3"><cfRule type="expression" priority="1"><formula>H2=MAX($B$2:$B$5)</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="J2"><formula1>$A$2:$A$5</formula1></dataValidation></dataValidations>',
    otherTail: '<conditionalFormatting sqref="B2"><cfRule type="expression" priority="1"><formula>B2=MAX(Data!$B$2:$B$5)</formula></cfRule></conditionalFormatting><dataValidations count="1"><dataValidation type="list" sqref="J2"><formula1>Data!$A$2:$A$5</formula1></dataValidation></dataValidations>',
  }
  const places = (x: Record<string, string>) => {
    const all = (path: string, re: RegExp) => [...x[path].matchAll(re)].map((m) => m[1])
    return {
      names: all('xl/workbook.xml', /<definedName [^>]*>([^<]*)</g),
      chart: all('xl/charts/chart1.xml', /<c:f>([^<]*)</g),
      rules: ['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml'].flatMap((p) => all(p, /<formula1?>([^<]*)</g)),
    }
  }
  const was = { names: ['Data!$B$2:$B$5', 'Data!$B$2:$B$4', 'Data!$A$1:$B$5'], chart: ['Data!$B$1', 'Data!$A$2:$A$5', 'Data!$B$2:$B$5'], rules: ['H2=MAX($B$2:$B$5)', '$A$2:$A$5', 'B2=MAX(Data!$B$2:$B$5)', 'Data!$A$2:$A$5'] }
  const is = { names: ['Data!$B$2:$B$6', 'Data!$B$2:$B$4', 'Data!$A$1:$B$5'], chart: ['Data!$B$1', 'Data!$A$2:$A$6', 'Data!$B$2:$B$6'], rules: ['H2=MAX($B$2:$B$6)', '$A$2:$A$6', 'B2=MAX(Data!$B$2:$B$6)', 'Data!$A$2:$A$6'] }

  for (const [way, grow, steps] of [
    ['a row above the totals row', async (o: Opened) => void (await above(o)), 1],
    ['a row typed under the table', async (o: Opened) => void (await type(o, 'B6', '9')), 2],
  ] as const)
    test(`names, a chart, lists and conditional formats of either sheet: ${way}`, async () => {
      const o = await open({ ...spec, totals: steps === 1 })
      await o.set(1, 'F9', '1')
      const first = await texts(o)
      expect(places(first)).toEqual(was)
      await grow(o)
      if (steps === 1) await o.set(0, 'B6', '9')
      expect([await v(o, 'F2'), await v(o, 'A1', 1)]).toEqual(['19', '19'])
      const grown = await texts(o)
      expect(places(grown)).toEqual(is)
      for (let i = 0; i < 2; i++) await undo(o)
      expect(places(await texts(o))).toEqual(was)
      expect([await v(o, 'F2'), await v(o, 'A1', 1)]).toEqual(['10', '10'])
      for (let i = 0; i < 2; i++) await redo(o)
      expect(places(await texts(o))).toEqual(is)
      expect(await v(o, 'F2')).toBe('19')
    })
})

describe('a row typed or pasted under a table without a totals row', () => {
  test('is in the ranges; the growth is one step of Undo, which gives them back', async () => {
    const o = await open({ totals: false, cells: { F2: 'SUM(B2:B5)' }, other: { A1: 'SUM(Data!$B$1:$B$5)' } })
    await type(o, 'B6', '5')
    expect([await f(o, 'F2'), await v(o, 'F2'), await f(o, 'A1', 1), await v(o, 'A1', 1)]).toEqual(['=SUM(B2:B6)', '15', '=SUM(Data!$B$1:$B$6)', '15'])
    await undo(o)
    expect([await f(o, 'F2'), await v(o, 'F2'), await v(o, 'B6')]).toEqual(['=SUM(B2:B5)', '10', '5'])
    await redo(o)
    expect([await f(o, 'F2'), await v(o, 'F2')]).toEqual(['=SUM(B2:B6)', '15'])
    await o.engine.call('xlsx.sheetOp', [0, { op: 'paste', range: { r0: 6, c0: 1, r1: 7, c1: 1 }, cells: [[[0, 6, 0]], [[0, 7, 0]]], from: { sheet: '', r0: 0, c0: 0 }, grow: true }])
    expect([await f(o, 'F2'), await v(o, 'F2')]).toEqual(['=SUM(B2:B8)', '28'])
  })

  test('the total typed right under the table reads the rows above it, not itself', async () => {
    const o = await open({ totals: false, cells: { F2: 'SUM(B2:B5)' } })
    await type(o, 'A6', 'Total')
    await type(o, 'B6', '=SUM(B2:B5)')
    expect([await f(o, 'B6'), await v(o, 'B6')]).toEqual(['=SUM(B2:B5)', '10'])
    const p = await open({ totals: false })
    await type(p, 'B6', '=SUM(B2:B5)*2')
    expect([await f(p, 'B6'), await v(p, 'B6')]).toEqual(['=SUM(B2:B5)*2', '20'])
  })
})

/** numbers made from a seed */
const rng = (seed: number) => {
  let s = seed
  return (n: number) => {
    s = (s + 0x6d2b79f5) | 0
    let t = Math.imul(s ^ (s >>> 15), 1 | s)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) % n
  }
}

test('random rows at every place, typing, undo and redo: the ranges over the column are always those of the table', async () => {
  const rounds = Number(process.env.OE_ROUNDS ?? 25)
  for (let seed = 1; seed <= rounds; seed++) {
    const pick = rng(seed)
    const totals = pick(3) > 0
    const o = await open({ totals, names: '<definedName name="Whole">Data!$B$2:$B$5</definedName>', cells: { F1: 'SUM(B2:B5)', G1: 'SUM(List[Qty])', H1: 'SUM(Whole)' }, other: { A1: 'SUM(Data!B$1:B$5)' } })
    const states: string[] = [JSON.stringify(await texts(o))]
    let end = 5
    for (let i = 0; i < 6; i++) {
      const how = pick(4)
      if (how === 0) await above(o, 1 + pick(2), totals && pick(2) ? end + 1 : 3 + pick(end - 1))
      else if (how === 1) await o.engine.call('xlsx.sheetOp', [0, { op: 'deleteRows', at: 1 + pick(Math.max(1, end - 2)), n: 1 }])
      else if (how === 2 && !totals) await type(o, `B${end + 1}`, String(pick(50)))
      else await o.set(0, `B${2 + pick(end - 1)}`, String(pick(50)))
      const table = (await texts(o))['xl/tables/table1.xml']
      const [, first, last] = /ref="[A-Z]+(\d+):[A-Z]+(\d+)"/.exec(table)!.map(Number)
      end = last - (totals ? 1 : 0)
      const row = first === 1 ? 1 : first
      expect({ seed, i, how, got: [await f(o, `F${row}`), await v(o, `F${row}`), await v(o, `H${row}`), await v(o, 'A1', 1)] }).toEqual({ seed, i, how, got: [`=SUM(B${first + 1}:B${end})`, ...Array(3).fill(await v(o, `G${row}`))] })
      states.push('')
    }
    while ((await o.engine.call('xlsx.undo', [])) !== null);
    expect(places(JSON.stringify(await texts(o)))).toEqual(places(states[0]))
  }
}, 60_000)
/** the formulas and the table's range in the saved parts */
const places = (all: string) => [...all.matchAll(/<(?:f|c:f|formula|definedName [^>]*)>([^<]*)<|<table [^>]*?(ref=\\"[^"]*)"/g)].map((m) => m[1] ?? m[2])

describe('in a room', () => {
  async function room(blob: Blob, people: number) {
    const hub = new CollabHub()
    const copies: { client: DocumentClient; collab: Collab }[] = []
    for (let i = 0; i < people; i++) {
      const client = await DocumentClient.open(blob, { worker: false })
      const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name: `p${i}` } })
      while (collab.status !== 'live') await Bun.sleep(2)
      copies.push({ client, collab })
    }
    const settle = async () => {
      for (;;) {
        const rev = Math.max(...copies.map((c) => c.collab.session.rev))
        await Promise.all(copies.map((c) => c.collab.session.idle()))
        if (copies.every((c) => !c.collab.pending && c.collab.session.rev === rev) && rev === Math.max(...copies.map((c) => c.collab.session.rev))) return
        await Bun.sleep(2)
      }
    }
    const files = () => Promise.all(copies.map(async (c) => {
      const z = await unzip(await c.client.call('save'))
      return JSON.stringify(await Promise.all(['xl/workbook.xml', 'xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'xl/tables/table1.xml', 'xl/charts/chart1.xml'].filter((p) => z.has(p)).map(async (p) => [p, await z.text(p)])))
    }))
    const same = async () => {
      await settle()
      const digests = await Promise.all(copies.map((c) => c.client.direct('collab.digest')))
      for (const d of digests) expect(d).toEqual(digests[0])
      const all = (await files()).map(places)
      for (const x of all) expect(x).toEqual(all[0])
      return all[0]
    }
    const close = () =>
      copies.forEach((c) => {
        c.collab.close()
        c.client.destroy()
      })
    return { copies, settle, same, close }
  }
  const spec: TableSpec = {
    names: '<definedName name="Whole">Data!$B$2:$B$5</definedName>', chart: 'Data!$B$2:$B$5', cells: { F2: 'SUM(B2:B5)' }, other: { A1: 'SUM(Data!B2:B5)' },
    otherTail: '<conditionalFormatting sqref="B2"><cfRule type="expression" priority="1"><formula>B2=MAX(Data!$B$2:$B$5)</formula></cfRule></conditionalFormatting>',
  }

  test('the ranges follow in every copy, and go back when the one who typed takes it back', async () => {
    const r = await room(await tableBook({ ...spec, totals: false }), 3)
    const [a, b] = r.copies.map((c) => c.client)
    const first = await r.same()
    await a.call('xlsx.set', 0, [{ ...at('B6'), input: '5' }], { grow: true })
    const grown = await r.same()
    expect(grown.filter((x) => x.includes('6')).length).toBeGreaterThanOrEqual(5)
    await b.call('xlsx.set', 0, [{ ...at('J9'), input: '1' }])
    await r.settle()
    await a.call('xlsx.undo')
    expect(await r.same()).toEqual(first)
    await a.call('xlsx.redo')
    expect(await r.same()).toEqual(grown)
    r.close()
  })

  test('a sum somebody typed before the row was put in is still theirs to take back', async () => {
    const r = await room(await tableBook(spec), 2)
    const [a, b] = r.copies.map((c) => c.client)
    await a.call('xlsx.set', 0, [{ ...at('G2'), input: '=SUM(B2:B5)' }])
    await r.settle()
    await b.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 5, n: 1 })
    expect((await r.same()).filter((x) => x === 'SUM(B2:B6)').length).toBe(2)
    await a.call('xlsx.undo')
    expect((await r.same()).filter((x) => x === 'SUM(B2:B6)').length).toBe(1)
    await a.call('xlsx.redo')
    expect((await r.same()).filter((x) => x === 'SUM(B2:B6)').length).toBe(2)
    // both at the same moment: the sum typed reads the row the other put in
    await Promise.all([a.call('xlsx.set', 0, [{ ...at('H2'), input: '=SUM(B2:B6)' }]), b.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 6, n: 1 })])
    expect((await r.same()).filter((x) => x === 'SUM(B2:B7)').length).toBe(3)
    r.close()
  })

  test('random edits of three people at once: every copy ends alike', async () => {
    const rounds = Number(process.env.OE_ROUNDS ?? 6)
    for (let seed = 1; seed <= rounds; seed++) {
      const pick = rng(seed * 977)
      const totals = pick(2) > 0
      const r = await room(await tableBook({ ...spec, totals }), 3)
      for (let i = 0; i < 14; i++) {
        const c = r.copies[pick(3)].client
        const row = 2 + pick(8)
        const how = pick(9)
        const run =
          how < 2 ? c.call('xlsx.set', 0, [{ r: row, c: 1, input: String(pick(90)) }], { grow: true })
          : how === 2 ? c.call('xlsx.sheetOp', 0, { op: 'insertRows', at: totals ? 5 : row, n: 1 + pick(2) })
          : how === 3 ? c.call('xlsx.sheetOp', 0, { op: 'insertRows', at: row, n: 1 })
          : how === 4 ? c.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: row, n: 1 })
          : how === 5 ? c.call('xlsx.set', pick(2), [{ r: 1 + pick(6), c: 6 + pick(2), input: `=SUM(Data!B$2:B$${4 + pick(5)})` }])
          : how === 6 ? c.call('xlsx.redo')
          : c.call('xlsx.undo')
        const done = Promise.resolve(run).catch(() => null)
        if (pick(2)) await done
        if (!pick(4)) await r.settle()
      }
      await r.same().catch((e) => { throw new Error(`seed ${seed}: ${e}`) })
      r.close()
    }
  }, 60_000)
})
