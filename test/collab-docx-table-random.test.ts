/**
 * Three people who change one table at random, at the same time and out of touch now and then: every copy ends as one
 * document, and so does that of who joins then. What was typed is there once, in a cell, unless somebody took it out.
 */
import { afterEach, expect, test } from 'bun:test'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { registerHost } from '../src/collab/hosts'
import type { Block, Table } from '../src/core/docx/types'
import { colIds, gridOf, rowIds, type GridCell } from '../src/react/docx/tables'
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
  for (let [i, end] = [0, Date.now() + 8000]; Date.now() < end; i++) {
    await new Promise<void>((r) => setImmediate(r))
    if (i > 20 && all.every((c) => !c.collab.pending && !c.ed.busy && c.collab.status === 'live') && new Set(all.map((c) => c.collab.session.rev)).size < 2) return
  }
  throw new Error(`not settled: ${all.map((c) => `${c.name} ${c.collab.status} ${c.collab.pending} ${c.collab.session.error ?? ''}`).join(', ')}`)
}

const say = (bs: Block[]): unknown[] => bs.map((b) => (b.t === 'p' ? `${b.pid}:${textOf(b)}` : b.t === 'tbl' ? { rows: rowIds(b), cols: colIds(b, gridOf(b).nCols), cells: b.rows.map((r) => r.cells.map((c) => [c.colSpan, c.rowSpan, c.shd ?? '', say(c.blocks)])) } : b.t))
const texts = (bs: Block[]): string[] => bs.flatMap((b) => (b.t === 'p' ? [textOf(b)] : b.t === 'tbl' ? b.rows.flatMap((r) => r.cells.flatMap((c) => texts(c.blocks))) : []))
/** what is wrong with a table: cells one over the other, past its last row, a cell that does not end with a paragraph */
function faults(t: Table): string[] {
  const { cells, nCols } = gridOf(t)
  const out: string[] = []
  const seen = new Set<number>()
  for (const { ri, g, cell } of cells) {
    if (ri + cell.rowSpan > t.rows.length) out.push(`a cell of row ${ri} ends past the table`)
    if (cell.blocks.at(-1)?.t !== 'p') out.push(`a cell of row ${ri} ends without a paragraph`)
    for (let r = ri; r < ri + cell.rowSpan; r++) for (let k = g; k < g + cell.colSpan; k++) seen.has(r * nCols + k) ? out.push(`two cells at ${r}:${k}`) : seen.add(r * nCols + k)
    for (const b of cell.blocks) if (b.t === 'tbl') out.push(...faults(b))
  }
  if (seen.size !== nCols * t.rows.length) out.push(`${nCols * t.rows.length - seen.size} places without a cell`)
  if (new Set(rowIds(t)).size !== t.rows.length || new Set(colIds(t, nCols)).size !== nCols) out.push('two rows or columns of one name')
  return out
}

const rng = (seed: number) => () => ((seed = (seed * 1103515245 + 12345) & 0x7fffffff), seed / 0x7fffffff)
const NESTED = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${para('one')}</w:tc><w:tc>${para('two')}${table([['x', 'y']])}${para('three')}</w:tc></w:tr><w:tr><w:tc>${para('four')}${para('five')}</w:tc><w:tc>${para('six')}</w:tc></w:tr></w:tbl>`
const BODIES = [table([['a', 'b', 'c'], ['d', 'e', 'f'], ['g', 'h', 'i']]), table([['a', 'b'], ['c', 'd'], ['e', 'f'], ['g', 'h']]), NESTED]

/** `keep`: nobody takes a row or a column out, or a step back */
async function room(seed: number, log: string[], keep: boolean) {
  const r = rng(seed * 7919)
  for (let i = 0; i < 5; i++) r()
  const n = (k: number) => Math.floor(r() * k)
  const hub = new CollabHub()
  const src = await bareDocx(para('Top') + BODIES[seed % BODIES.length] + para('End'))
  const copies = [await join(hub, src, 'Ann'), await join(hub, src, 'Bob'), await join(hub, src, 'Cem')]
  await idle(copies)
  const off = new Set<Copy>()
  let typed = 0
  const at = (c: Copy, from?: GridCell) => {
    const bi = c.blocks.findIndex((b) => b.t === 'tbl')
    if (bi < 0) return undefined
    const { cells } = gridOf(c.blocks[bi] as Table)
    const near = from ? cells.filter((x) => Math.abs(x.ri - from.ri) < 2 && Math.abs(x.g - from.g) < 2) : cells
    const x = near[n(near.length)]!
    const ps = x.cell.blocks.flatMap((b, k) => (b.t === 'p' ? [k] : []))
    return { x, bi, pa: `${bi}.${x.ri}.${x.ci}.${ps[n(ps.length)]}` }
  }
  const act = (c: Copy) => {
    const [a, k] = [at(c), n(keep ? 85 : 100)]
    if (!a) return void (c.ed.undo(), log.push(`${c.name} undo (no table)`))
    const sel = caret(a.pa)
    c.ed.input.sel = () => sel
    c.ed.input.lastSel = sel
    const ops = (['rowBelow', 'rowAbove', 'colRight', 'colLeft', 'delRow', 'delCol'] as const).slice(0, keep ? 4 : 6)
    if (k < 30) {
      const text = `<${typed++}>`
      log.push(`${c.name} ${a.pa} types ${text}`)
      return void opInsert(c.ed, sel, text)
    }
    if (k < 34) return void (log.push(`${c.name} ${a.pa} Enter`), opEnter(c.ed, sel))
    if (k < 64) {
      const op = ops[n(ops.length)]!
      log.push(`${c.name} ${a.pa} ${op}`)
      return void c.ed.tableOp(op)
    }
    if (k < 76) {
      const b = at(c, a.x)!
      const range = { a: { pa: a.pa, o: 0 }, f: { pa: b.pa, o: 0 } }
      c.ed.input.sel = () => range
      c.ed.input.lastSel = range
      log.push(`${c.name} ${a.pa}..${b.pa} merge`)
      return void c.ed.mergeCells()
    }
    if (k < 80) return void (log.push(`${c.name} ${a.pa} split`), c.ed.unmergeCell())
    if (k < 85) return void (log.push(`${c.name} ${a.pa} fill`), c.ed.setCellShade(['#ff0000', '#00ff00', null][n(3)]!))
    if (k < 95) return void (log.push(`${c.name} undo`), c.ed.undo())
    log.push(`${c.name} redo`)
    c.ed.redo()
  }
  for (let i = 0; i < 14; i++) {
    const c = copies[n(3)]!
    if (r() < 0.3) {
      if (off.delete(c)) (log.push(`${c.name} is back`), c.transport.connect())
      else (off.add(c), log.push(`${c.name} is away`), c.transport.drop())
    }
    act(c)
    if (r() < 0.4) await new Promise<void>((x) => setImmediate(x))
    if (r() < 0.2) (log.push('all in'), await idle(copies.filter((x) => !off.has(x))))
  }
  for (const c of off) c.transport.connect()
  await idle(copies)
  const late = await join(hub, src, 'late')
  await idle([...copies, late])
  const now = JSON.stringify(say(copies[0]!.blocks))
  for (const c of [...copies.slice(1), late]) if (JSON.stringify(say(c.blocks)) !== now) throw new Error(`${c.name} differs:\n${now}\n${JSON.stringify(say(c.blocks))}`)
  const digests = await Promise.all([...copies, late].map((c) => c.client.direct('collab.digest')))
  if (new Set(digests).size > 1) throw new Error('digests differ')
  const t = copies[0]!.blocks.find((b): b is Table => b.t === 'tbl')
  if (t && faults(t).length) throw new Error(faults(t).join(', '))
  const all = texts(copies[0]!.blocks).join('')
  for (let i = 0; i < typed; i++) {
    const times = all.split(`<${i}>`).length - 1
    if (times > 1 || (keep && !times)) throw new Error(`<${i}> is there ${times} times:\n${now}`)
  }
  const saved = await copies[0]!.reopen()
  const [shown, read] = [copies[0]!.blocks, saved.blocks].map((bs) => texts(bs).join('|'))
  saved.close()
  if (shown !== read) throw new Error(`the file has:\n${read}\nnot:\n${shown}`)
}

const [FROM, SEEDS] = [Number(process.env.FROM ?? 1), Number(process.env.SEEDS ?? 60)]
for (const keep of [false, true])
  test(`${SEEDS} rooms${keep ? ' where nothing is taken out: all that was typed is there, once' : ''}`, async () => {
    const failed: string[] = []
    for (let seed = FROM; seed < FROM + SEEDS; seed++) {
      const log: string[] = []
      await room(seed, log, keep).catch((e) => failed.push(`seed ${seed}: ${(e as Error).message}\n${log.join('\n')}`))
      for (const c of open.splice(0)) c.close()
    }
    if (failed.length) console.log(`${failed.length} rooms failed: ${failed.map((f) => f.slice(0, f.indexOf(':'))).join(', ')}\n\n${failed.slice(0, Number(process.env.MANY ?? 3)).join('\n\n')}`)
    expect(failed.length).toBe(0)
  }, 600_000)
