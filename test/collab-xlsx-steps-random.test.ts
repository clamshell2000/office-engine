/**
 * Two or three people in a room who cut and paste, sort, insert rows and columns, rename sheets, merge, set lists,
 * type, Undo and Redo, every value a cell's own. Made one action at a time, every value of the file is in the workbook
 * exactly once afterwards and no typed one twice (#1203 #1222 #1277); made by several at once, offline for a while, the
 * copies are equal, nothing is there twice, and the saved file opens again with what the room shows.
 * `STEP_SEEDS=500` for more, `STEP_FIRST` to start at one, `STEP_ALL=1` to run them all and list those that fail.
 */
import { expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { Range, SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { book, rows } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const ROWS = 40
/** A2:C9 of the first sheet: `v00`, `v01`… */
const START = Array.from({ length: 8 }, (_, r) => Array.from({ length: 3 }, (_, c) => `v${r}${c}`))
const spec = () => book({ sheets: [{ name: 'One', rows: rows([['h1', 'h2', 'h3'], ...START]) }, { name: 'Two', rows: rows([['two']]) }] })

async function join(hub: CollabHub, name: string, src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  for (const i of [0, 1]) await client.call('xlsx.load', i)
  const transport = new MemoryTransport(hub, () => 1)
  const collab = startCollab(client, { transport, room: 'x', user: { name } })
  return { client, collab, transport }
}
type Copy = Awaited<ReturnType<typeof join>>

async function settle(copies: Copy[]) {
  for (let i = 0; i < 2000; i++) {
    await sleep(2)
    await Promise.all(copies.map((c) => c.collab.session.idle()))
    if (copies.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle')
}

/** what the cells of both sheets show, by `sheet!row,col` */
async function shown(client: DocumentClient) {
  const out: [string, string][] = []
  for (const sheet of [0, 1]) {
    await client.call('xlsx.load', sheet)
    let blk = await client.call('xlsx.block', sheet, 0, ROWS)
    // (a file just opened is read while it is asked for: not all of it at once)
    for (let i = 0; i < 500 && !blk.complete && !blk.rows.length; i++) blk = await sleep(2).then(() => client.call('xlsx.block', sheet, 0, ROWS))
    for (const row of blk.rows) for (const [c, v] of row.cells) if (v) out.push([`${sheet}!${row.r},${c}`, String(v)])
  }
  return out
}

async function check(copies: Copy[], log: string[], kept: boolean) {
  await settle(copies)
  const states = []
  for (const c of copies) states.push(await shown(c.client))
  for (const s of states.slice(1)) expect({ log, state: s }).toEqual({ log, state: states[0] })
  const saved = await DocumentClient.open(await copies[0].client.call('save'), { worker: false })
  await saved.call('xlsx.load', 0)
  await saved.call('xlsx.load', 1)
  expect({ log, file: await shown(saved) }).toEqual({ log, file: states[0] })
  saved.destroy()
  const count = new Map<string, number>()
  for (const [, v] of states[0]) count.set(v, (count.get(v) ?? 0) + 1)
  expect({ log, twice: [...count].filter(([v, n]) => n > 1 && /^[vt]\d/.test(v)) }).toEqual({ log, twice: [] })
  if (kept) expect({ log, lost: START.flat().filter((v) => !count.has(v)) }).toEqual({ log, lost: [] })
}

async function run(seed: number, together: boolean) {
  let state = (seed * 2654435761) | 0
  const rand = (n: number) => {
    state = (Math.imul(state ^ (state >>> 15), 2246822519) + 0x9e3779b9) | 0
    return (state >>> 7) % n
  }
  const hub = new CollabHub()
  const src = await spec()
  const copies: Copy[] = []
  for (const name of ['A', 'B', 'C'].slice(0, 2 + rand(2))) copies.push(await join(hub, name, src))
  await settle(copies)
  const log: string[] = []
  let typed = 0
  const block = (): Range => {
    const r0 = 1 + rand(10)
    const c0 = rand(5)
    return { r0, c0, r1: r0 + rand(3), c1: c0 + rand(3) }
  }

  const act = async (who: number) => {
    const c = copies[who]
    const sheet = rand(2)
    const say = (what: string) => log.push(`${'ABC'[who]} ${what}`)
    const at = async () => new Set((await shown(c.client)).map(([k]) => k))
    const free = async (on: number, g: Range) => {
      const used = await at()
      for (let r = g.r0; r <= g.r1; r++) for (let col = g.c0; col <= g.c1; col++) if (used.has(`${on}!${r},${col}`)) return false
      return true
    }
    const kind = rand(16)
    if (kind < 4) {
      const from = block()
      const to = rand(2)
      const [r, col] = [rand(30), rand(10)]
      const dest = { r0: r, c0: col, r1: r + from.r1 - from.r0, c1: col + from.c1 - from.c0 }
      // (onto empty cells: a paste over others writes them over, which is what it is for)
      if (!(await free(to, dest))) return
      say(`cut ${sheet}!${JSON.stringify(from)} to ${to}!${r},${col}`)
      const clip = (await c.client.call('xlsx.copy', sheet, from, true)) as XlsxClip
      const g = clip.range
      await c.client.call('xlsx.sheetOp', to, { op: 'paste', range: { r0: r, c0: col, r1: r + g.r1 - g.r0, c1: col + g.c1 - g.c0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true } as SheetOp)
    } else if (kind === 4) {
      const g = block()
      say(`sort ${sheet}!${JSON.stringify(g)}`)
      await c.client.call('xlsx.sheetOp', sheet, { op: 'sort', range: g, col: g.c0, desc: rand(2) === 0 })
    } else if (kind < 7) {
      const op = rand(2) ? 'insertRows' : 'insertCols'
      const n = 1 + rand(2)
      const where = rand(op === 'insertRows' ? 12 : 6)
      say(`${op} ${n} at ${where} of ${sheet}`)
      await c.client.call('xlsx.sheetOp', sheet, { op, at: where, n })
    } else if (kind === 7) {
      const g = block()
      if (!(await free(sheet, g))) return
      say(`merge ${sheet}!${JSON.stringify(g)}`)
      await c.client.call('xlsx.sheetOp', sheet, { op: 'merge', range: g })
    } else if (kind === 8) {
      const g = block()
      say(`list ${sheet}!${JSON.stringify(g)}`)
      await c.client.call('xlsx.sheetOp', sheet, { op: 'validate', range: g, rule: rand(3) ? { values: ['a', 'b'] } : null })
    } else if (kind === 9) {
      const name = `S${rand(1000)}`
      say(`rename ${sheet} ${name}`)
      await c.client.call('xlsx.bookOp', { op: 'rename', index: sheet, name })
    } else if (kind === 10) {
      const [r, col] = [rand(20), rand(8)]
      if (!(await free(sheet, { r0: r, c0: col, r1: r, c1: col }))) return
      const input = `t${typed++}`
      say(`type ${sheet}!${r},${col} ${input}`)
      await c.client.call('xlsx.set', sheet, [{ r, c: col, input }])
    } else {
      const which = kind < 14 ? 'xlsx.undo' : 'xlsx.redo'
      say(which.slice(5))
      await c.client.call(which)
    }
  }
  /** a refusal is an answer: merged cells in the way, a protected place */
  const tried = (who: number) => act(who).catch((e: Error) => void log.push(`  ${'ABC'[who]} refused: ${e.message}`))

  if (!together)
    for (let step = 0; step < 30; step++) {
      await tried(rand(copies.length))
      await check(copies, log, true)
    }
  else
    for (let round = 0; round < 6; round++) {
      log.push(`round ${round}`)
      const away = rand(copies.length + 1)
      const gone = copies[away]
      if (gone) {
        log.push(`${'ABC'[away]} offline`)
        gone.transport.drop()
      }
      // (several actions of the one who is away, one of each of the others; what waits for the hub is answered once back)
      const asked: Promise<unknown>[] = []
      for (let i = 0; i < 3; i++) {
        asked.push(tried(gone && i < 2 ? away : rand(copies.length)))
        await sleep(30)
      }
      gone?.transport.connect()
      await Promise.all(asked)
      await check(copies, log, false)
    }
  for (const c of copies) {
    c.collab.close()
    c.client.destroy()
  }
}

const FIRST = Number(process.env.STEP_FIRST ?? 1)
const asked = process.env.STEP_SEEDS ? Array.from({ length: Number(process.env.STEP_SEEDS) }, (_, i) => FIRST + i) : process.env.STEP_FIRST ? [FIRST] : undefined

const all = (name: string, together: boolean, few: number[]) => {
  const seeds = asked ?? few
  test(`${name}, ${seeds.length} random runs`, async () => {
    const failed: string[] = []
    for (const seed of seeds) {
      try {
        await run(seed, together)
      } catch (e) {
        if (!process.env.STEP_ALL) {
          console.log('seed', seed)
          throw e
        }
        const m = (e as { message: string }).message.replace(/\x1b\[[0-9;]*m/g, '')
        failed.push(`${seed} ${/- Expected/.test(m) ? (/"lost"/.test(m) ? 'lost' : /"twice"/.test(m) ? 'twice' : /"file"/.test(m) ? 'file' : 'copies') : m.slice(0, 80)}`)
      }
    }
    expect(failed).toEqual([])
  }, 3_000_000)
}

all('one action after another', false, [1, 2, 3, 4, 5, 6])
all('several at once, offline for a while', true, [1, 2, 3, 4, 5, 6])
