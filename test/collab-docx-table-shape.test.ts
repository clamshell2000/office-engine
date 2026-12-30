/** Two people who change the shape of one table at once: rows, columns, merged cells, fills and lines of both stay (#1146) */
import { afterEach, expect, test } from 'bun:test'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { OPS_REV } from '../src/collab/protocol'
import { registerHost } from '../src/collab/hosts'
import type { Block, Paragraph, Table, TableCell } from '../src/core/docx/types'
import { colIds, gridOf, mergeCells, named, rowIds, unmergeCell } from '../src/react/docx/tables'
import { mergeTable, tableShape } from '../src/react/docx/table-merge'
import { opEnter, opInsert } from '../src/react/edit/input'
import { bareDocx, para, table } from './docx-builder'
import { caret, load, textOf } from './docx-table-harness'

type Copy = Awaited<ReturnType<typeof load>> & { transport: MemoryTransport; collab: ReturnType<typeof startCollab>; name: string; close: () => void }
const open: Copy[] = []
afterEach(() => open.splice(0).forEach((x) => x.close()))

async function join(hub: CollabHub, src: Blob, name: string): Promise<Copy> {
  const x = await load(src)
  registerHost(x.client, 'docx', { editor: x.ed, st: x.st } as any)
  const transport = new MemoryTransport(hub, () => 0)
  const collab = startCollab(x.client, { transport, room: 'd', user: { name } })
  const c: Copy = { ...x, transport, collab, name, close: () => (collab.close(), x.client.destroy()) }
  open.push(c)
  await idle([c])
  return c
}

async function idle(all: Copy[]) {
  for (let [i, end] = [0, Date.now() + 5000]; Date.now() < end; i++) {
    await new Promise<void>((r) => setImmediate(r))
    if (i > 20 && all.every((c) => !c.collab.pending && !c.ed.busy && c.collab.status === 'live') && new Set(all.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error(`not settled: ${all.map((c) => `${c.name} ${c.collab.status} ${c.collab.pending} ${c.collab.session.error ?? ''}`).join(', ')}`)
}

const cellText = (blocks: Block[]): string => blocks.map((b) => (b.t === 'tbl' ? `(${shown(b)})` : textOf(b))).join('/')
/** a table by its places: each cell with its text, the place of a merged one it goes over as "<", none as "." */
function shown(t: Table): string {
  const { cells, nCols } = gridOf(t)
  const rows = t.rows.map(() => new Array<string>(nCols).fill('.'))
  for (const c of cells)
    for (let r = c.ri; r < c.ri + c.cell.rowSpan; r++)
      for (let g = c.g; g < c.g + c.cell.colSpan; g++) {
        if (!rows[r] || rows[r]![g] !== '.') throw new Error(`cells one over the other at ${r}:${g}`)
        rows[r]![g] = r === c.ri && g === c.g ? cellText(c.cell.blocks) + (c.cell.shd ? `{${c.cell.shd.toLowerCase().replace('#', '')}}` : '') : '<'
      }
  return rows.map((r) => r.join(' | ')).join('\n')
}
const all = (blocks: Block[]) => blocks.map((b) => (b.t === 'tbl' ? shown(b) : b.t === 'p' ? textOf(b) : '')).join('\n--\n')
const ids = (c: Copy) => {
  const of = (bs: Block[]): unknown[] => bs.map((b) => (b.t === 'p' ? b.pid : b.t === 'tbl' ? [colIds(b), b.rows.map((r, i) => [rowIds(b)[i], r.cells.map((x) => of(x.blocks))])] : 0))
  return JSON.stringify(of(c.blocks))
}

/** what every copy shows, after checking that all are one document, with one who joins now, and that it is what is saved */
async function same(hub: CollabHub, src: Blob, copies: Copy[]) {
  await idle(copies)
  const everyone = [...copies, await join(hub, src, 'late')]
  await idle(everyone)
  const [a, ...rest] = everyone
  const now = all(a!.blocks)
  for (const c of rest) {
    expect(all(c.blocks)).toBe(now)
    expect(ids(c)).toBe(ids(a!))
  }
  const digests = await Promise.all(everyone.map((c) => c.client.direct('collab.digest')))
  expect(new Set(digests).size).toBe(1)
  // (as Word has it: every row reaches the last column but where it is left short)
  const saved = await a!.reopen()
  expect(all(saved.blocks)).toBe(now)
  saved.close()
  everyone.at(-1)!.close()
  open.splice(open.indexOf(everyone.at(-1)!), 1)
  return now
}

/** `text` typed at the start of the cell in row `r`, column `g` of the first table */
function type(c: Copy, r: number, g: number, text: string) {
  const bi = c.blocks.findIndex((b) => b.t === 'tbl')
  const at = gridOf(c.blocks[bi] as Table).at(r, g)!
  const k = at.cell.blocks.findIndex((b) => b.t === 'p')
  opInsert(c.ed, caret(`${bi}.${at.ri}.${at.ci}.${k}`), text)
}
function select(c: Copy, r: number, g: number, r1 = r, g1 = g) {
  const bi = c.blocks.findIndex((b) => b.t === 'tbl')
  const t = c.blocks[bi] as Table
  const [x, y] = [gridOf(t).at(r, g)!, gridOf(t).at(r1, g1)!]
  const pos = (z: typeof x) => ({ pa: `${bi}.${z.ri}.${z.ci}.${z.cell.blocks.findIndex((b) => b.t === 'p')}`, o: 0 })
  const sel = { a: pos(x), f: pos(y) }
  c.ed.input.sel = () => sel
  c.ed.input.lastSel = sel
}
const op = (kind: Parameters<Copy['ed']['tableOp']>[0], r: number, g: number) => (c: Copy) => (select(c, r, g), c.ed.tableOp(kind))
const merge = (r: number, g: number, r1: number, g1: number) => (c: Copy) => (select(c, r, g, r1, g1), c.ed.mergeCells())
const shade = (r: number, g: number, r1: number, g1: number, color: string) => (c: Copy) => (select(c, r, g, r1, g1), c.ed.setCellShade(color))
const split = (r: number, g: number) => (c: Copy) => (select(c, r, g), c.ed.unmergeCell())

async function pair(rows: string[][] | string, start?: (c: Copy) => unknown) {
  const hub = new CollabHub()
  const src = await bareDocx(para('Top') + (typeof rows === 'string' ? rows : table(rows)) + para('End'))
  const [a, b] = [await join(hub, src, 'Ann'), await join(hub, src, 'Bob')]
  if (start) start(a)
  await idle([a, b])
  /** both do theirs before either sees the other's; that of `x` is first at the server */
  const atOnce = async (x: Copy, xs: (c: Copy) => unknown, y: Copy, ys: (c: Copy) => unknown) => {
    x.transport.drop()
    y.transport.drop()
    xs(x)
    ys(y)
    x.transport.connect()
    await idle([x])
    y.transport.connect()
    return (await same(hub, src, [a, b])).split('\n--\n')[1]!
  }
  return { hub, src, a, b, atOnce }
}

test('a row of one and a column of the other are both there, with what each typed in them', async () => {
  for (const first of [0, 1]) {
    const { hub, src, a, b, atOnce } = await pair([['a', 'b'], ['c', 'd']])
    const ann = (c: Copy) => (op('rowBelow', 0, 0)(c), type(c, 1, 0, 'ANN'))
    const bob = (c: Copy) => (op('colRight', 0, 0)(c), type(c, 0, 1, 'BOB'))
    const now = await (first ? atOnce(b, bob, a, ann) : atOnce(a, ann, b, bob))
    expect(now).toBe('a | BOB | b\nANN |  | \nc |  | d')
    a.ed.undo()
    a.ed.undo()
    expect((await same(hub, src, [a, b])).split('\n--\n')[1]).toBe('a | BOB | b\nc |  | d')
  }
})

const T33 = [['a', 'b', 'c'], ['d', 'e', 'f'], ['g', 'h', 'i']]
const say = (t: string[][]) => t.map((r) => r.join(' | ')).join('\n')
const tableOf = (c: Copy) => c.blocks.find((b): b is Table => b.t === 'tbl')!
function tracked(c: Copy, f: (c: Copy) => unknown) {
  c.ed.setTracking(true)
  f(c)
  c.ed.setTracking(false)
}
const OPS: Record<string, (c: Copy) => unknown> = {
  'row below 1': (c) => (op('rowBelow', 0, 0)(c), type(c, 1, 0, 'R')),
  'row below 2': (c) => (op('rowBelow', 1, 0)(c), type(c, 2, 2, 'S')),
  'row above 1': (c) => (op('rowAbove', 0, 0)(c), type(c, 0, 0, 'T')),
  'column right of 1': (c) => (op('colRight', 0, 0)(c), type(c, 0, 1, 'C')),
  'column right of 3': (c) => (op('colRight', 0, 2)(c), type(c, 2, 3, 'D')),
  'column left of 1': (c) => (op('colLeft', 0, 0)(c), type(c, 0, 0, 'L')),
  'row 2 deleted': op('delRow', 1, 0),
  'row 1 deleted': op('delRow', 0, 0),
  'column 2 deleted': op('delCol', 0, 1),
  'column 1 deleted': op('delCol', 0, 0),
  'a+d merged': merge(0, 0, 1, 0),
  'd+e merged': merge(1, 0, 1, 1),
  'a+b+d+e merged': merge(0, 0, 1, 1),
  'e+f+h+i merged': merge(1, 1, 2, 2),
  'a split': split(0, 0),
  'row 2 red': shade(1, 0, 1, 2, '#ff0000'),
  'e green': shade(1, 1, 1, 1, '#00ff00'),
  'red lines round a..e': (c) => (select(c, 0, 0, 1, 1), c.ed.setCellBorders('outer', '1pt solid #ff0000')),
  'no lines': (c) => (select(c, 0, 0, 2, 2), c.ed.setCellBorders('none')),
  'widths': (c) => c.ed.setColumnWidths(1, tableOf(c).cols.map((w, i) => (i === 0 ? w + 20 : i === 1 ? w - 20 : w))),
  'table deleted': op('delTable', 0, 0),
  'tracked row below 1': (c) => tracked(c, OPS['row below 1']!),
  'tracked column right of 1': (c) => tracked(c, OPS['column right of 1']!),
  'tracked row 2 deleted': (c) => tracked(c, OPS['row 2 deleted']!),
  'tracked column 2 deleted': (c) => tracked(c, OPS['column 2 deleted']!),
}

/** what is left of two changes made at once, whichever is first at the server (`else`: when the second is) */
const PAIRS: [string, string, string, string?][] = [
  ['row below 1', 'row below 1', 'a | b | c\nR |  | \nR |  | \nd | e | f\ng | h | i'],
  ['row below 1', 'row below 2', 'a | b | c\nR |  | \nd | e | f\n |  | S\ng | h | i'],
  ['row below 1', 'column 2 deleted', 'a | c\nR | \nd | f\ng | i'],
  ['row below 1', 'row 1 deleted', 'R |  | \nd | e | f\ng | h | i'],
  ['row below 1', 'a+b+d+e merged', 'a/b/d/e/R/ | < | c\n< | < | \n< | < | f\ng | h | i'],
  ['row below 1', 'row 2 red', 'a | b | c\nR |  | \nd{ff0000} | e{ff0000} | f{ff0000}\ng | h | i'],
  ['column right of 1', 'column right of 3', 'a | C | b | c | \nd |  | e | f | \ng |  | h | i | D'],
  ['column right of 1', 'row 2 deleted', 'a | C | b | c\ng |  | h | i'],
  ['row 2 deleted', 'row 1 deleted', 'g | h | i'],
  ['row 2 deleted', 'column 2 deleted', 'a | c\ng | i'],
  ['row 2 deleted', 'row 2 deleted', 'a | b | c\ng | h | i'],
  ['row 2 deleted', 'a+b+d+e merged', 'a/b | < | c\ng | h | i'],
  ['row 2 deleted', 'row 2 red', 'a | b | c\ng | h | i'],
  ['column 1 deleted', 'e+f+h+i merged', 'b | c\ne/f/h/i | <\n< | <'],
  ['a+d merged', 'e green', 'a/d | b | c\n< | e{00ff00} | f\ng | h | i'],
  // (one cell would be over the other: the first stays)
  ['a+d merged', 'd+e merged', 'a/d | b | c\n< | e | f\ng | h | i', 'a | b | c\nd/e | < | f\ng | h | i'],
  ['a+d merged', 'a+b+d+e merged', 'a/d/b/e | < | c\n< | < | f\ng | h | i', 'a/b/d/e | < | c\n< | < | f\ng | h | i'],
  ['e green', 'row 2 red', 'a | b | c\nd{ff0000} | e{ff0000} | f{ff0000}\ng | h | i', 'a | b | c\nd{ff0000} | e{00ff00} | f{ff0000}\ng | h | i'],
  ['table deleted', 'row below 1', 'End'],
]
const sorted = (cell: string) => cell.split('\n').map((r) => r.split(' | ').map((c) => c.split('/').sort().join('/')).join(' | ')).join('\n')
for (const [x, y, one, other = one] of PAIRS)
  test(`at once: ${x}, ${y}; each takes theirs back`, async () => {
    for (const first of [0, 1]) {
      const { hub, src, a, b, atOnce } = await pair(T33)
      const now = await (first ? atOnce(b, OPS[y]!, a, OPS[x]!) : atOnce(a, OPS[x]!, b, OPS[y]!))
      // (what is put together in a merged cell is in the order of its places or of the changes)
      expect(sorted(now)).toBe(sorted(first ? other : one))
      for (const c of [a, b]) for (let i = 0; i < 2; i++) (c.ed.undo(), await idle([a, b]))
      expect((await same(hub, src, [a, b])).split('\n--\n')[1]).toBe(say(T33))
      for (const c of open.splice(0)) c.close()
    }
  })

test('a merged cell goes over a column put in through it, and is split again by Undo', async () => {
  for (const first of [0, 1]) {
    const { hub, src, a, b, atOnce } = await pair(T33)
    const [x, y] = [OPS['a+b+d+e merged']!, OPS['column right of 1']!]
    const now = await (first ? atOnce(b, y, a, x) : atOnce(a, x, b, y))
    expect(sorted(now)).toBe(sorted('a/b/d/e/C/ | < | < | c\n< | < | < | f\ng |  | h | i'))
    a.ed.undo()
    // (what the new column brought stays with what it stood after)
    const back = (await same(hub, src, [a, b])).split('\n--\n')[1]!
    expect(back.split('C').length).toBe(2)
    expect(back.replace(/C|\//g, '')).toBe('a |  | b | c\nd |  | e | f\ng |  | h | i')
  }
})

test('lines, fills and widths of one stay with a row and a column of the other', async () => {
  for (const first of [0, 1]) {
    const { a, b, atOnce } = await pair(T33)
    const look = (c: Copy) => (OPS['red lines round a..e']!(c), OPS['e green']!(c), OPS.widths!(c))
    const shape = (c: Copy) => (OPS['row below 1']!(c), OPS['column right of 3']!(c))
    await (first ? atOnce(b, shape, a, look) : atOnce(a, look, b, shape))
    const t = tableOf(a)
    const at = (r: number, g: number) => gridOf(t).at(r, g)!.cell
    const red = (r: number, g: number) => (['t', 'r', 'b', 'l'] as const).filter((k) => /ff0000/i.test(at(r, g).borders?.[k] ?? '')).join(' ')
    // (the row put in is like the one above it where it was made: before the lines were there)
    expect([red(0, 0), red(0, 1), red(2, 0), red(2, 1), red(3, 1)]).toEqual(['t l', 't r', 'b l', 'r b', 't'])
    expect(at(2, 1).shd?.toLowerCase()).toBe('#00ff00')
    expect(t.cols.length).toBe(4)
    expect(t.cols[0]! - t.cols[1]!).toBeGreaterThan(20)
    for (const c of open.splice(0)) c.close()
  }
})

test('rows and columns put in or taken out while suggesting are so for both, and Reject takes them back', async () => {
  for (const first of [0, 1]) {
    const { hub, src, a, b, atOnce } = await pair(T33)
    const [x, y] = [OPS['tracked row below 1']!, OPS['tracked column 2 deleted']!]
    expect(await (first ? atOnce(b, y, a, x) : atOnce(a, x, b, y))).toBe('a | b | c\nR |  | \nd | e | f\ng | h | i')
    a.ed.review(false, true)
    expect((await same(hub, src, [a, b])).split('\n--\n')[1]).toBe(say(T33))
    for (const c of open.splice(0)) c.close()
  }
})

test('a table in a cell goes with the column of its cell when two cells are merged at once (#1146)', async () => {
  const cell = (xml: string) => `<w:tc>${xml}</w:tc>`
  const body = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr>${cell(para('one'))}${cell(para('two') + table([['x', 'y']]) + para('three'))}</w:tr></w:tbl>`
  for (const first of [0, 1]) {
    const { a, b, atOnce } = await pair(body)
    const [x, y] = [op('delCol', 0, 1), merge(0, 0, 0, 1)]
    expect(await (first ? atOnce(b, y, a, x) : atOnce(a, x, b, y))).toBe('one')
    for (const c of open.splice(0)) c.close()
  }
})

test('text typed in an empty cell that another merges at once is in the merged cell, though its table was changed since', async () => {
  for (const [name, before] of [['nothing', () => {}], ['a row', op('rowBelow', 0, 1)], ['a column', op('colLeft', 0, 1)]] as const)
    for (const first of [0, 1]) {
      const { a, b, atOnce } = await pair([['a', ''], ['c', 'd']])
      const ann = (c: Copy) => (before(c), type(c, 0, name === 'a column' ? 2 : 1, 'X'))
      const bob = merge(0, 0, 0, 1)
      const now = await (first ? atOnce(b, bob, a, ann) : atOnce(a, ann, b, bob))
      expect(`${name}: ${now.split(' | ')[0]!.replace('//', '/').replace(/\/$/, '')}`).toBe(`${name}: a/X`)
      for (const c of open.splice(0)) c.close()
    }
})

test('Enter before the first table of a document while another deletes that table and takes it back (#1452)', async () => {
  for (const first of ['Ben', 'Cem']) {
    const hub = new CollabHub()
    const src = await bareDocx(table([['one'], ['two']]) + table([['three'], ['four']]) + para('z'))
    const [ann, ben, cem] = [await join(hub, src, 'Ann'), await join(hub, src, 'Ben'), await join(hub, src, 'Cem')]
    for (const c of [ben, cem]) c.transport.drop()
    op('delTable', 0, 0)(ben)
    ben.ed.undo()
    opEnter(cem.ed, caret('0.0.0.0'))
    const [x, y] = first === 'Ben' ? [ben, cem] : [cem, ben]
    x.transport.connect()
    await idle([ann, x])
    y.transport.connect()
    expect((await same(hub, src, [ann, ben, cem])).split('\n--\n').filter(Boolean)).toEqual(['one\ntwo', 'three\nfour', 'z'])
    for (const c of open.splice(0)) c.close()
  }
})

// ------------------------------------------------ histories

/** the operations of a room where Ann and Bob change the table at once, as the server has them, and the table there */
async function history(ann: (c: Copy) => unknown, bob: (c: Copy) => unknown) {
  const { hub, src, a, b, atOnce } = await pair(T33)
  const now = await atOnce(a, ann, b, bob)
  const seen: any[] = []
  hub.connect((m) => seen.push(m)).receive({ t: 'hello', room: 'd', user: { name: 'x' }, have: 0, rev: OPS_REV } as never)
  await idle([a, b])
  for (const c of open.splice(0)) c.close()
  return { src, now, log: structuredClone(seen.find((m) => m.t === 'welcome').log) as { base: number; ops: any[] }[] }
}
/** the table two people who join a room with that history have */
async function played(src: Blob, log: { base: number; ops: any[] }[]) {
  const hub = new CollabHub()
  const link = hub.connect(() => {})
  link.receive({ t: 'hello', room: 'd', user: { name: 'x' }, have: 0, rev: OPS_REV } as never)
  log.forEach((b, i) => link.receive({ t: 'ops', id: `b${i}`, base: i, ops: b.ops } as never))
  const a = await join(hub, src, 'Ann')
  const now = (await same(hub, src, [a, await join(hub, src, 'Bob')])).split('\n--\n')[1]!
  // (they go on)
  const t = tableOf(a)
  if (t) op('rowBelow', 0, 0)(a)
  await same(hub, src, open.filter((c) => c.name !== 'late'))
  for (const c of open.splice(0)) c.close()
  return now
}

test('a history from before: a change of a table that does not say what it found is made as it was then', async () => {
  const { src, now, log } = await history(OPS['row below 1']!, OPS['column right of 1']!)
  expect(await played(src, log)).toBe(now)
  for (const b of log) for (const o of b.ops) delete o.was
  // (the later one's table: what #1146 was)
  expect(await played(src, log)).toBe('a | C | b | c\nd |  | e | f\ng |  | h | i')
})

test('what a peer says of the table it found may be anything', async () => {
  const { src, log } = await history(OPS['row below 1']!, OPS['e+f+h+i merged']!)
  const last = log.length - 1
  const k = log[last]!.ops.findIndex((o) => o.was)
  const was = log[last]!.ops[k].was[0]
  const row = { cells: [{ has: [1], colSpan: 1, rowSpan: 1 }] }
  const wrong: unknown[] = [
    null, 5, 'x', {}, [], [null], [[]], [{ ...was, rows: 7 }], [{ ...was, rows: [99] }], [{ ...was, rows: [-1, 'a', null] }], [{ ...was, rows: [] }], [{ ...was, cols: 'x' }], [{ ...was, cols: [] }],
    [{ ...was, cols: ['a', null, {}] }], [{ ...was, ids: 3 }], [{ ...was, ids: [1, 1, 1] }], [{ ...was, ids: ['__proto__', NaN, {}] }], [{ ...was, rows: [0, 0, 0] }],
    [{ ...was, rows: [{ cells: [{ has: 5, colSpan: 1, rowSpan: 1 }] }] }], [{ ...was, rows: [{ cells: [{ has: [{}, [null], 'x'], colSpan: 1, rowSpan: 1 }] }] }],
    [{ ...was, rows: [{ cells: [{ has: [], colSpan: 1e9, rowSpan: 1e9 }] }] }], [{ ...was, rows: [{ cells: [{ has: [], colSpan: -1, rowSpan: 0.5 }] }] }], [{ ...was, rows: [{ ...row, before: 1e9 }] }], [{ ...was, rows: [{ ...row, before: 'x' }] }],
    [{ ...was, rows: [{ ...row, id: 'x' }, { ...row, id: {} }] }], [{ ...was, rows: [{ cells: [{ has: [2], colSpan: 1, rowSpan: 1, own: JSON.parse('{"__proto__":{"x":1}}'), set: 5, borders: 'x', shd: {} }] }] }],
  ]
  const started = performance.now()
  for (const [i, w] of wrong.entries()) {
    const ops = structuredClone(log)
    ops[last]!.ops[k].was = w
    expect(`${i}: ${(await played(src, ops)).split('\n').length > 1}`).toBe(`${i}: true`)
  }
  expect(({} as any).x).toBeUndefined()
  expect(performance.now() - started).toBeLessThan(20_000)
})

test('a change of a long table put together with another takes time as the table is long, not more', async () => {
  const time = (n: number) => {
    const p = (pid: number): Block => ({ t: 'p', ps: {} as never, runs: [], pid })
    const cell = (pid: number): TableCell => ({ colSpan: 1, rowSpan: 1, borders: {}, pad: [0, 0, 0, 0], blocks: [p(pid)] })
    const row = (r: number, first: number) => ({ id: first + r, cells: Array.from({ length: 6 }, (_, g) => cell(1e6 * (g + 1) + first + r)) })
    const was: Table = { t: 'tbl', cols: [70, 70, 70, 70, 70, 70], ids: [1, 2, 3, 4, 5, 6], rows: Array.from({ length: n }, (_, r) => row(r, 1000)) }
    // (one pastes as many rows again in the middle, the other puts in a column and takes out each third row)
    const next: Table = { ...was, rows: [...was.rows.slice(0, n / 2), ...Array.from({ length: n }, (_, r) => row(r, 500_000)), ...was.rows.slice(n / 2)] }
    const cur: Table = {
      ...was, cols: [60, 60, 60, 60, 60, 60, 60], ids: [1, 2, 7, 3, 4, 5, 6],
      rows: was.rows.filter((_, r) => r % 3).map((r, i) => ({ ...r, cells: [...r.cells.slice(0, 2), cell(9e6 + i), ...r.cells.slice(2)] })),
    }
    const put = new Set(next.rows.flatMap((r) => (r.id! >= 500_000 ? r.cells.map((c) => (c.blocks[0] as { pid: number }).pid) : [])))
    const start = performance.now()
    const out = mergeTable(tableShape(was), next, cur, { set: new Set(), put, into: new Map() })!
    const took = performance.now() - start
    expect([out.rows.length, out.ids, out.rows.every((r) => r.cells.length === 7)]).toEqual([cur.rows.length + n, [1, 2, 7, 3, 4, 5, 6], true])
    return took
  }
  time(1000)
  const [small, large] = [1000, 8000].map((n) => Math.min(...[1, 2, 3].map(() => time(n))))
  expect(large!).toBeLessThan(small! * 8 * 3)
}, 30_000)

/** `SHOW=1`: every pair of them, with what is left and what Undo gives (`once`: both press it at once; `MERGED`: a table with a merged cell) */
test.if(!!process.env.SHOW)('pairs', async () => {
  const every = OPS
  const start = process.env.MERGED ? merge(0, 0, 1, 1) : undefined
  const names = Object.keys(every)
  for (const x of names) for (const y of names) {
    if (names.indexOf(y) < names.indexOf(x)) continue
    const out: string[] = []
    for (const first of [0, 1]) {
      const { hub, src, a, b, atOnce } = await pair(T33, start)
      const was = all(a.blocks).split('\n--\n')[1]
      try {
        const now = await (first ? atOnce(b, every[y]!, a, every[x]!) : atOnce(a, every[x]!, b, every[y]!))
        out.push(now.replaceAll('\n', '  ;  '))
        const steps = [a, b].map((c) => (c.ed as any).history.length)
        for (const c of first ? [b, a] : [a, b]) for (let i = c === a && start ? 1 : 0; i < steps[c === a ? 0 : 1]!; i++) { c.ed.undo(); if (process.env.SHOW !== 'once') await idle([a, b]) }
        const back = (await same(hub, src, [a, b])).split('\n--\n')[1]!
        if (back !== was) out.push('   UNDO ' + back.replaceAll('\n', '  ;  '))
      } catch (e) { out.push('ERR ' + (e as Error).message.slice(0, 600)) }
      for (const c of open.splice(0)) c.close()
    }
    console.log(`${x}  +  ${y}\n   ${[...new Set(out)].join('\n   ')}`)
  }
}, 120000)

test('a row that leaves out its first column, with a merged cell from above beside it, is saved as it is shown', async () => {
  const tc = (text: string, more = '') => `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${more}</w:tcPr>${para(text)}</w:tc>`
  const ragged = `<w:tbl><w:tblPr/><w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid><w:tr>${tc('a')}${tc('m', '<w:vMerge w:val="restart"/>')}${tc('c')}</w:tr><w:tr><w:trPr><w:gridBefore w:val="1"/></w:trPr>${tc('', '<w:vMerge/>')}${tc('d')}</w:tr></w:tbl>`
  for (const first of [0, 1]) {
    const { a, b, atOnce } = await pair(ragged)
    const ann = op('colRight', 0, 2)
    const bob = shade(0, 0, 0, 0, '#ff0000')
    const now = await (first ? atOnce(b, bob, a, ann) : atOnce(a, ann, b, bob))
    expect(now).toBe('a{ff0000} | m | c | \n. | < | d | ')
    for (const c of open.splice(0)) c.close()
  }
})

test('a large merged cell split by two at once, and a wide table, take their time by their cells', () => {
  let pid = 100
  const P = (): Paragraph => ({ t: 'p', ps: {}, runs: [], pid: pid++ }) as unknown as Paragraph
  const cell = () => ({ blocks: [P()], colSpan: 1, rowSpan: 1, borders: {} })
  const grid = (rows: number, cols: number) => named({ t: 'tbl', tid: 1, cols: Array(cols).fill(50), rows: Array.from({ length: rows }, () => ({ cells: Array.from({ length: cols }, cell) })) } as unknown as Table)
  const told = { set: new Set<number>(), put: new Set<number>(), into: new Map() }
  const from = performance.now()
  // 10,000 cells of each of the two, which went through each other
  const merged = named(mergeCells(grid(100, 100), { r0: 0, r1: 99, g0: 0, g1: 99 })!)
  const [ann, bob] = [0, 1].map(() => unmergeCell(merged, 0, 0, P)!)
  const now = mergeTable(tableShape(merged), bob, ann, told) ?? bob
  expect(gridOf(now).cells.length).toBe(10_000)
  // 20,000 columns put in on one side, rows on the other: for each place of the crossing the whole row was gone through
  const was = grid(2, 2)
  const wide = { ...was, ids: [...colIds(was), ...Array.from({ length: 20_000 }, (_, i) => 2e7 + i)], cols: Array(20_002).fill(1), rows: was.rows.map((r) => ({ ...r, cells: [...r.cells, ...Array.from({ length: 20_000 }, cell)] })) } as unknown as Table
  const tall = { ...was, rows: [...was.rows, ...Array.from({ length: 10 }, (_, i) => ({ id: 3e7 + i, cells: [{ ...cell(), colSpan: 2 }] }))] } as unknown as Table
  expect(mergeTable(tableShape(was), wide, tall, told)!.rows.length).toBe(12)
  expect(performance.now() - from).toBeLessThan(6000)
}, 60_000)
