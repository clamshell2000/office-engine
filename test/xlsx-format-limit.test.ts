/**
 * Excel opens a workbook with at most 206 number formats of its own, and reports one with more as damaged (#1375). A
 * saved file has those its cells use; where these are too many, it is said, and nothing is left out.
 */
import { describe, expect, test } from 'bun:test'
import { CollabHub, MemoryTransport, compact, startCollab } from '../src/collab'
import { DocumentClient } from '../src/core/worker/client'
import type { Engine } from '../src/core/worker/engine'
import { XlsxEditor } from '../src/core/xlsx/editor'
import type { BlockOut, FmtPatch } from '../src/core/xlsx/types'
import { book, openBook, unzip, type BookSpec } from './xlsx-builder'

const MAX = 206
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const list = (n: number, one: (i: number) => string) => Array.from({ length: n }, (_, i) => one(i)).join('')

/** a styles part with `n` formats of its own (`0" f0"`, `0" f1"`…), cell format i + 1 having format i; `more`: other entries of the list */
const styles = (n: number, { more = '', named = '' } = {}) =>
  `<styleSheet xmlns="${NS}"><numFmts count="${n}">${more}${list(n, (i) => `<numFmt numFmtId="${164 + i}" formatCode="0&quot; f${i}&quot;"/>`)}</numFmts>` +
  '<fonts count="1"><font><sz val="11"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border/></borders>' +
  `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>${named}</cellStyleXfs>` +
  `<cellXfs count="${n + 1}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>${list(n, (i) => `<xf numFmtId="${164 + i}" fontId="0" fillId="0" borderId="0" applyNumberFormat="1"/>`)}</cellXfs></styleSheet>`
/** rows of one cell each in column A, with cell formats `xfs` */
const cells = (xfs: number[]) => xfs.map((s, i) => `<row r="${i + 1}"><c r="A${i + 1}" s="${s}"><v>1</v></c></row>`).join('')
const upTo = (n: number) => Array.from({ length: n }, (_, i) => i + 1)

const one = (r: number, c = 5) => ({ r0: r, c0: c, r1: r, c1: c })
/** `n` cells of column F with a format of their own each */
const paint = async (engine: Engine, n: number, from = 0, name = 'u') => {
  for (let i = from; i < from + n; i++) await engine.call('xlsx.format', [0, one(i), { numFmt: `0" ${name}${i}"` } as FmtPatch])
}
const saved = async (blob: Blob) => {
  const zip = await unzip(blob)
  const xml = await zip.text('xl/styles.xml')
  const codes = [...xml.matchAll(/<numFmt numFmtId="(\d+)" formatCode="([^"]*)"/g)].map((m) => [Number(m[1]), m[2].replace(/&quot;/g, '')] as const)
  return { zip, xml, codes: codes.map((c) => c[1]), ids: codes.map((c) => c[0]), count: Number(/<numFmts count="(\d+)"/.exec(xml)?.[1] ?? 0) }
}
const told = (events: { event: string; data: any }[]) => events.filter((e) => e.event === 'warning').map((e) => e.data.text as string)
/** what the rows from 0 to `to` of a sheet show */
const texts = async (engine: Engine, sheet = 0, to = 400) => ((await engine.call('xlsx.block', [sheet, 0, to])) as BlockOut).rows.flatMap((r) => r.cells.map((c) => `${r.r}:${c[0]} ${c[1]}`))
const open = async (spec: BookSpec | Blob) => {
  const x = await openBook(spec instanceof Blob ? spec : await book(spec))
  await x.load(0)
  return x
}
const plain = { sheets: [{ name: 'S', rows: list(250, (i) => `<row r="${i + 1}"><c r="F${i + 1}"><v>${i}</v></c></row>`) }] }
const PAST = /^The cells have 207 number formats of their own now: Excel opens a file with at most 206, and reports one with more as damaged\. Undo this/
const SAVED = (n: number) => `The saved file has ${n} number formats of its own: Excel opens a file with at most 206, and reports one with more as damaged. Give more of the cells the same number format, and save again.`

/** a seeded stream of whole numbers under n */
function mulberry32(seed: number) {
  let a = seed
  return (n: number) => {
    a = (a + 0x6d2b79f5) | 0
    let t = Math.imul(a ^ (a >>> 15), 1 | a)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return Math.floor((((t ^ (t >>> 14)) >>> 0) / 4294967296) * n)
  }
}

describe('more number formats than Excel reads', () => {
  test('are told when an edit takes the cells past the limit and when they are saved, and all of them are saved', async () => {
    const { engine, events } = await open(plain)
    await paint(engine, MAX)
    expect(told(events)).toEqual([])
    expect((await saved((await engine.call('save', [])) as Blob)).count).toBe(MAX)
    expect(told(events)).toEqual([])
    await paint(engine, 4, MAX)
    expect(told(events)).toEqual([expect.stringMatching(PAST)])
    const before = await texts(engine)
    const file = await saved((await engine.call('save', [])) as Blob)
    expect([file.count, file.codes.length]).toEqual([MAX + 4, MAX + 4])
    expect(told(events).slice(1)).toEqual([SAVED(MAX + 4)])
    // (the same again says nothing new)
    await engine.call('save', [])
    expect(told(events)).toHaveLength(2)
    expect(await texts((await open(file.zip.blob)).engine)).toEqual(before)
  })

  test('are told again after they were taken back', async () => {
    const { engine, events } = await open(plain)
    await paint(engine, MAX + 1)
    await engine.call('xlsx.undo', [])
    await engine.call('xlsx.set', [0, [{ r: 0, c: 0, input: 'a' }]])
    expect(told(events)).toHaveLength(1)
    await paint(engine, 1, MAX)
    expect(told(events)).toEqual([expect.stringMatching(PAST), expect.stringMatching(PAST)])
    // (one step back of many is no new message)
    await paint(engine, 3, MAX + 1)
    await engine.call('xlsx.undo', [])
    await engine.call('xlsx.redo', [])
    expect(told(events)).toHaveLength(2)
  })

  test('of the file itself are told by the save, and the file is saved whole', async () => {
    const { engine, events } = await open({ sheets: [{ name: 'S', rows: cells(upTo(300)) }], styles: styles(300) })
    const file = await saved((await engine.call('save', [])) as Blob)
    expect([file.count, told(events)]).toEqual([300, [SAVED(300)]])
  })

  test('of the file itself are not told as the work of an edit', async () => {
    const { engine, events } = await open({ sheets: [{ name: 'S', rows: cells(upTo(230)) }], styles: styles(230) })
    await engine.call('xlsx.format', [0, one(0, 0), { b: true } as FmtPatch])
    await engine.call('xlsx.set', [0, [{ r: 0, c: 1, input: '3/4/2026' }]])
    await paint(engine, 1)
    await engine.call('xlsx.undo', [])
    await engine.call('xlsx.redo', [])
    expect(told(events)).toEqual([])
  })

  test('are told each time an edit takes the cells past the limit, also when it was put right by hand before', async () => {
    const { engine, events } = await open(plain)
    await paint(engine, MAX)
    const at = (r: number, patch: FmtPatch) => engine.call('xlsx.format', [0, one(r), patch])
    for (let k = 1; k <= 3; k++) {
      // (the same format each time: that of the cell is known already)
      await at(220, { numFmt: '0" again"' } as FmtPatch)
      expect(told(events)).toHaveLength(k)
      await at(221, { numFmt: `0" more${k}"` } as FmtPatch)
      expect(told(events)).toHaveLength(k)
      await at(220, { numFmt: '0' } as FmtPatch)
      if (k < 3) await engine.call('xlsx.set', [0, [{ r: 221, c: 5, input: '' }]])
      if (k === 1) await engine.call('xlsx.format', [0, one(221), { numFmt: 'General' } as FmtPatch])
      else await engine.call('xlsx.sheetOp', [0, { op: 'deleteRows', at: 221, n: 1 }])
    }
  })

  test('cost nothing where no number format is given: the cells are read for those edits only', async () => {
    const { engine } = await open({ sheets: [{ name: 'S', rows: cells(upTo(230)) }], styles: styles(230) })
    const proto = XlsxEditor.prototype as unknown as { usedFormats(): number }
    const real = proto.usedFormats
    let read = 0
    proto.usedFormats = function () {
      read++
      return real.call(this)
    }
    try {
      for (let i = 0; i < 20; i++) await engine.call('xlsx.set', [0, [{ r: i, c: 1, input: `t${i}` }]])
      await engine.call('xlsx.format', [0, one(3), { b: true } as FmtPatch])
      await engine.call('xlsx.sheetOp', [0, { op: 'insertRows', at: 2, n: 1 }])
      expect(read).toBe(0)
      await paint(engine, 1)
      expect(read).toBeGreaterThan(0)
    } finally {
      proto.usedFormats = real
    }
  })
})

describe('number formats no cell uses any more', () => {
  test('are left out of the file saved when there are too many, and the cells show what they did', async () => {
    const { engine, events } = await open(plain)
    // (the same ten cells, thirty times another format)
    for (let k = 0; k < 30; k++) for (let i = 0; i < 10; i++) await engine.call('xlsx.format', [0, one(i), { numFmt: `0" k${k}-${i}"`, ...(k % 2 ? { b: true } : {}) } as FmtPatch])
    const before = await texts(engine)
    expect(before[3]).toBe('3:5 3 k29-3')
    const file = await saved((await engine.call('save', [])) as Blob)
    expect([file.count, file.codes.length, told(events)]).toEqual([MAX, MAX, []])
    for (let i = 0; i < 10; i++) expect(file.codes).toContain(`0 k29-${i}`)
    // (no cell format names one that is not there)
    for (const [, id] of file.xml.split('<cellXfs')[1].matchAll(/<xf[^>]*?numFmtId="(\d+)"/g)) expect(Number(id) < 164 || file.ids.includes(Number(id))).toBe(true)
    expect(await texts((await open(file.zip.blob)).engine)).toEqual(before)
    // (the workbook that is open has them all still: Undo brings one back)
    await engine.call('xlsx.undo', [])
    expect((await texts(engine))[9]).toBe('9:5 9 k28-9')
    expect((await saved((await engine.call('save', [])) as Blob)).codes).toContain('0 k28-9')
  })

  test('are not those of a cell whose sheet writes its attributes in another way', async () => {
    const rows = `<row r='1'><c s = '221' r='A1'><v>1</v></c><c r="B1" s=" 222 "><v>1</v></c></row>`
    const { engine } = await open({ sheets: [{ name: 'S', rows: cells([1]) }, { name: 'T', rows }], styles: styles(230) })
    const file = await saved((await engine.call('save', [])) as Blob)
    expect(file.count).toBe(MAX)
    const again = await open(file.zip.blob)
    await again.load(1)
    expect(await texts(again.engine, 1)).toEqual(['0:0 1 f220', '0:1 1 f221'])
  })

  test('stay as they are where they are not too many', async () => {
    const { engine } = await open({ sheets: [{ name: 'S', rows: cells([1]) }], styles: styles(MAX) })
    await engine.call('xlsx.set', [0, [{ r: 0, c: 1, input: '5' }]])
    const file = await saved((await engine.call('save', [])) as Blob)
    expect(file.xml).toBe(styles(MAX))
  })

  test('go from the end of the list, no more than has to be', async () => {
    const { engine } = await open({ sheets: [{ name: 'S', rows: cells([1, 2, 210]) }], styles: styles(210) })
    const { codes } = await saved((await engine.call('save', [])) as Blob)
    expect(codes).toEqual([...upTo(205).map((i) => `0 f${i - 1}`), '0 f209'])
  })

  test('are not the ones a row, a column, another sheet, a named style, a pivot table or a scenario names', async () => {
    const pivot = `<pivotTableDefinition xmlns="${NS}"><dataFields count="1"><dataField name="Sum" fld="0" numFmtId="368"/></dataFields></pivotTableDefinition>`
    const { engine, events } = await open({
      sheets: [
        { name: 'S', head: '<cols><col min="2" max="2" width="9" style="206" customWidth="1"/></cols>', rows: '<row r="1" s="205" customFormat="1"><c r="A1"><v>1</v></c></row>', tail: '<scenarios><scenario name="x" count="1"><inputCells r="A1" val="1" numFmtId="367"/></scenario></scenarios>' },
        { name: 'Never shown', rows: '<row r="1"><c r="A1" t="n" s="204"><v>1</v></c></row>' },
        { name: 'Shown', rows: '<row r="1"><c r="A1"><v>1</v></c></row>' },
      ],
      styles: styles(210, { named: '<xf numFmtId="370" fontId="0" fillId="0" borderId="0"/>' }),
      parts: { 'xl/pivotTables/pivotTable1.xml': pivot },
    })
    // (a format of its own in a sheet that is written again)
    await engine.call('xlsx.load', [2])
    await engine.call('xlsx.format', [2, one(0, 0), { numFmt: '0" new"' } as FmtPatch])
    const { codes } = await saved((await engine.call('save', [])) as Blob)
    expect(codes).toHaveLength(MAX)
    for (const name of ['f205', 'f204', 'f203', 'f206', 'f203', 'f204', 'new']) expect(codes).toContain(`0 ${name}`)
    expect(codes).not.toContain('0 f209')
    expect(told(events)).toEqual([])
  })

  test('are not the ones with a number of Excel’s own: they count, and stay', async () => {
    const more = [5, 6, 7, 8, 41, 42, 43, 44].map((id) => `<numFmt numFmtId="${id}" formatCode="0&quot; €${id}&quot;"/>`).join('')
    const { engine, events } = await open({ sheets: [{ name: 'S', rows: cells([1, 2]) }], styles: styles(230, { more }) })
    const file = await saved((await engine.call('save', [])) as Blob)
    expect([file.count, file.codes.length, file.codes.slice(0, 9), told(events)]).toEqual([MAX, MAX, ['0 €5', '0 €6', '0 €7', '0 €8', '0 €41', '0 €42', '0 €43', '0 €44', '0 f0'], []])
    // (of 198 formats and these eight one more is too many)
    const full = await open({ sheets: [{ name: 'S', rows: cells(upTo(198)) }], styles: styles(198, { more }) })
    await paint(full.engine, 1)
    expect(told(full.events)).toEqual([expect.stringMatching(PAST)])
    expect((await saved((await full.engine.call('save', [])) as Blob)).count).toBe(207)
    expect(told(full.events).slice(1)).toEqual([SAVED(207)])
  })
})

test('random edits of many formats: the file saved shows what the workbook does, with no more formats than it needs', async () => {
  let full = 0
  for (let seed = 1; seed <= 6; seed++) {
    const rnd = mulberry32(seed)
    const { engine, events } = await open({ sheets: [{ name: 'S', rows: cells([1, 0, 3, 200]) }, { name: 'T', rows: cells([199, 5]) }], styles: styles(200) })
    for (let k = 0; k < 60; k++) {
      const [r, c] = [rnd(12), rnd(6)]
      const numFmt = `0" r${rnd(80)}"`
      const what = rnd(9)
      if (what < 4) await engine.call('xlsx.format', [0, { r0: r, c0: c, r1: r + rnd(3), c1: c + rnd(3) }, { numFmt } as FmtPatch])
      else if (what === 4) await engine.call('xlsx.format', [0, { r0: r, c0: 0, r1: r, c1: 16_383 }, { numFmt } as FmtPatch])
      else if (what === 5) await engine.call('xlsx.format', [0, { r0: 0, c0: c, r1: 1_048_575, c1: c }, { numFmt } as FmtPatch])
      else if (what === 6) await engine.call('xlsx.set', [0, [{ r, c, input: String(rnd(99)) }]])
      else if (what === 7) await engine.call('xlsx.sheetOp', [0, rnd(2) ? { op: 'insertRows', at: r, n: 1 } : { op: 'deleteRows', at: r, n: 1 }])
      else await engine.call(rnd(2) ? 'xlsx.undo' : 'xlsx.redo', [])
    }
    const file = await saved((await engine.call('save', [])) as Blob)
    expect([seed, file.count <= MAX, file.codes.length, told(events)]).toEqual([seed, true, file.count, []])
    if (file.count === MAX) full++
    const again = await open(file.zip.blob)
    await again.load(1)
    // (a cell typed where a row or column has a format shows it)
    for (const e of [engine, again.engine]) await e.call('xlsx.set', [0, [{ r: 14, c: 2, input: '7' }, { r: 3, c: 9, input: '7' }]])
    expect(await texts(again.engine)).toEqual(await texts(engine))
    expect(await texts(again.engine, 1)).toEqual(['0:0 1 f198', '1:0 1 f4'])
  }
  // (most of them had more in their list than fit)
  expect(full).toBeGreaterThan(3)
})

test('in a room the one whose edit it was is told, every copy saves the same, and one who joins later sees the same', async () => {
  const hub = new CollabHub()
  const src = await book(plain)
  const join = async (name: string, from: Blob, base = 0) => {
    const client = await DocumentClient.open(from, { worker: false, name: 'a.xlsx' })
    const said: string[] = []
    client.on('warning', (w) => said.push(w.text))
    await client.call('xlsx.load', 0)
    const collab = startCollab(client, { transport: new MemoryTransport(hub), room: 'r', user: { name }, base })
    for (let i = 0; i < 300 && collab.status !== 'live'; i++) await new Promise((r) => setTimeout(r, 10))
    return { client, collab, said }
  }
  const show = async (c: DocumentClient) => (await c.call('xlsx.block', 0, 0, 260)).rows.flatMap((r) => r.cells.map((x) => `${r.r}:${x[0]} ${x[1]}`))
  const [a, b] = [await join('A', src), await join('B', src)]
  const settle = async (...all: (typeof a)[]) => {
    for (let i = 0; i < 500; i++) {
      await new Promise((r) => setTimeout(r, 10))
      if (all.every((x) => x.collab.pending === 0) && new Set(all.map((x) => x.collab.session.rev)).size === 1 && new Set(await Promise.all(all.map((x) => show(x.client).then(String)))).size === 1) return
    }
    throw new Error('did not settle')
  }
  const fmt = (x: typeof a, r: number, code: string) => x.client.call('xlsx.format', 0, one(r), { numFmt: `0" ${code}"` })
  // (A gives a hundred cells three formats after each other, B another hundred one)
  for (let k = 0; k < 3; k++) for (let i = 0; i < 100; i++) await fmt(a, i, `a${k}-${i}`)
  for (let i = 100; i < 206; i++) await fmt(b, i, `b${i}`)
  await settle(a, b)
  expect([a.said, b.said]).toEqual([[], []])
  const files = await Promise.all([a, b].map(async (x) => saved(await x.client.call('save'))))
  expect(files[0].count).toBe(MAX)
  expect(files[1].xml).toBe(files[0].xml)
  expect(await texts((await open(files[0].zip.blob)).engine)).toEqual(await show(a.client))

  // C joins from a snapshot, a saved file without the formats left out; then a cell is given one of those, and one is new
  const server = await DocumentClient.open(src, { worker: false })
  const snap = await compact(server, { batches: hub.rooms.get('r')!.log })
  const file = await server.call('save')
  server.destroy()
  expect(hub.snapshot('r', snap)).toBe(true)
  const c = await join('C', file, snap.seq)
  await settle(a, b, c)
  await fmt(b, 0, 'a1-99')
  await fmt(c, 206, 'c206')
  await settle(a, b, c)
  // (all of them undo and go on)
  await a.client.call('xlsx.undo')
  await fmt(b, 206, 'b206')
  await settle(a, b, c)
  const digests = await Promise.all([a, b, c].map((x) => x.client.direct('collab.digest')))
  expect(new Set(digests).size).toBe(1)
  expect([a.said, b.said, c.said.length]).toEqual([[], [], 1])
  for (const x of [a, b, c]) {
    x.collab.close()
    x.client.destroy()
  }
})
