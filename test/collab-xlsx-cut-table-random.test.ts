/**
 * Two or three people in a room who cut whole tables while others sort, insert and delete rows, rename a column, delete
 * the sheet cut to, merge cells where the table goes, cut it too, and take it all back in any order. After every time
 * the room has settled: the copies are equal, each table's header cells are the names of its columns, and no table is
 * over a blank header; in the saved file too. `CUT_SEEDS=500` for more, `CUT_FIRST` to start at one,
 * `CUT_ALL=1` to run them all and list the seeds that fail.
 */
import { expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { Range, XlsxClip } from '../src/core/xlsx/types'
import { book, rows, unzip } from './xlsx-builder'
import { sales } from './xlsx-sales'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const parse = (ref: string): Range => {
  const [a, b = a] = ref.split(':').map((x) => ({ c: x.charCodeAt(0) - 65, r: Number(x.slice(1)) - 1 }))
  return { r0: a.r, c0: a.c, r1: b.r, c1: b.c }
}

async function join(hub: CollabHub, name: string, src: Blob) {
  const client = await DocumentClient.open(src, { worker: false })
  for (const i of [0, 1, 2]) await client.call('xlsx.load', i)
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'x', user: { name } })
  // (the sheets as they are now, by their part)
  let sheets = ['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml', 'xl/worksheets/sheet3.xml']
  client.on('collab:xlsx' as never, (res: { sheets?: { path: string }[] }) => res.sheets && (sheets = res.sheets.map((s) => s.path)))
  return { client, collab, paths: () => sheets, gone: (path: string) => (sheets = sheets.filter((p) => p !== path)) }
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

/** the tables of the saved file: the sheet (by part) each is on, where, and what its columns are called */
async function tables(c: Copy) {
  const zip = await unzip(await c.client.call('save'))
  const out: { sheet: string; ref: string; names: string[] }[] = []
  for (const sheet of c.paths()) {
    const rp = sheet.replace(/([^/]*)$/, '_rels/$1.rels')
    if (!zip.has(rp) || !zip.has(sheet)) continue
    for (const m of (await zip.text(rp)).matchAll(/Target="([^"]*table\d+\.xml)"/g)) {
      const xml = await zip.text(`xl/tables/${m[1].split('/').pop()}`)
      out.push({ sheet, ref: / ref="([^"]*)"/.exec(xml)![1], names: [...xml.matchAll(/<tableColumn [^>]*?name="([^"]*)"/g)].map((x) => x[1]) })
    }
  }
  return out
}

/** every cell that shows something or holds a formula */
async function cells(c: Copy, sheet: number) {
  const out: string[] = []
  const blk = await c.client.call('xlsx.block', sheet, 0, 60)
  for (const row of blk.rows)
    for (const [col, shown] of row.cells) {
      const d = await c.client.call('xlsx.cell', sheet, row.r, col)
      if (shown || d?.formula) out.push(`${row.r},${col}:${shown}:${d?.formula ?? ''}`)
    }
  return out
}

async function check(copies: Copy[], log: string[]) {
  await settle(copies)
  const states: unknown[] = []
  for (const c of copies) {
    const all = []
    for (let i = 0; i < c.paths().length; i++) all.push(await cells(c, i))
    states.push({ cells: all, tables: await tables(c) })
  }
  for (const s of states.slice(1)) expect({ log, state: s }).toEqual({ log, state: states[0] })
  // the saved file, opened again
  const c = copies[0]
  const saved = await DocumentClient.open(await c.client.call('save'), { worker: false })
  const found = await tables(c)
  expect({ log, many: found.length }).toEqual({ log, many: 1 })
  for (const t of found) {
    const sheet = c.paths().indexOf(t.sheet)
    const g = parse(t.ref)
    for (const [where, client] of [['room', c.client], ['file', saved]] as const) {
      await client.call('xlsx.load', sheet)
      let blk = await client.call('xlsx.block', sheet, g.r0, g.r0 + 1)
      for (; !blk.complete; blk = await client.call('xlsx.block', sheet, g.r0, g.r0 + 1)) await sleep(2)
      const row = new Map(blk.rows.find((x) => x.r === g.r0)?.cells.map((x) => [x[0], String(x[1])]))
      const header = t.names.map((_, i) => row.get(g.c0 + i) ?? '')
      expect({ log, where, ref: t.ref, header }).toEqual({ log, where, ref: t.ref, header: t.names })
    }
  }
  saved.destroy()
}

const ITEMS = ['pen', 'ink', 'pad', 'cap', 'bag']

/** where each item stands, as `sheet:row,col` */
async function items(c: Copy) {
  const out = new Map<string, string[]>(ITEMS.map((x) => [x, []]))
  for (let sheet = 0; sheet < c.paths().length; sheet++)
    for (const line of await cells(c, sheet)) {
      const [at, shown, formula] = line.split(':')
      // (not what a formula shows of one)
      if (formula) continue
      out.get(shown)?.push(`${sheet}:${at}`)
    }
  return out
}

const spec = () => {
  const s = sales({ totals: true })
  s.sheets.push({ name: 'Spare', rows: rows([['spare']]) })
  return s
}

async function run(seed: number) {
  let state = (seed * 2654435761) | 0
  const rand = (n: number) => {
    state = (Math.imul(state ^ (state >>> 15), 2246822519) + 0x9e3779b9) | 0
    return (state >>> 7) % n
  }
  const hub = new CollabHub()
  const src = await book(spec())
  const copies: Copy[] = []
  for (const name of ['A', 'B', 'C'].slice(0, 2 + rand(2))) copies.push(await join(hub, name, src))
  await settle(copies)
  const log: string[] = []

  const act = async (who: number, back = false) => {
    const c = copies[who]
    const t = (await tables(c))[0]
    const g = t && parse(t.ref)
    const sheet = t ? c.paths().indexOf(t.sheet) : 0
    const say = (what: string) => log.push(`${'ABC'[who]} ${what}`)
    const kind = back ? 10 + rand(4) : rand(14)
    if (kind < 4 && g) {
      // the table, sometimes with an empty row under it, to a few places of this sheet or another
      const to = rand(c.paths().length)
      const [r, col] = [[0, 7], [1, 0], [9, 1], [0, 1], [2, 2]][rand(5)]
      const block = { ...g, r1: g.r1 + (rand(4) === 0 ? 1 : 0) }
      say(`cut ${t.ref} of ${sheet} to ${to}:${r},${col}`)
      const clip = (await c.client.call('xlsx.copy', sheet, block, true)) as XlsxClip
      const [h, w] = clip.size ?? [clip.cells.length, Math.max(...clip.cells.map((x) => x.length))]
      await c.client.call('xlsx.sheetOp', to, { op: 'paste', range: { r0: r, c0: col, r1: r + h - 1, c1: col + w - 1 }, cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: block.r0, c0: block.c0 }, moved: true, clears: true })
    } else if (kind === 4 && g) {
      say('sort')
      await c.client.call('xlsx.sheetOp', sheet, { op: 'sort', range: { ...g, r0: g.r0 + 1, r1: Math.max(g.r0 + 1, g.r1 - 1) }, col: g.c0 + rand(g.c1 - g.c0 + 1) })
    } else if ((kind === 5 || kind === 6) && g) {
      const at = g.r0 + 1 + rand(Math.max(1, g.r1 - g.r0 - 1))
      say(`${kind === 5 ? 'insert' : 'delete'} row ${at} of ${sheet}`)
      await c.client.call('xlsx.sheetOp', sheet, { op: kind === 5 ? 'insertRows' : 'deleteRows', at, n: 1 })
    } else if (kind === 7 && g) {
      const col = g.c0 + rand(g.c1 - g.c0 + 1)
      const name = `N${rand(100)}`
      say(`rename ${g.r0},${col} of ${sheet} ${name}`)
      await c.client.call('xlsx.set', sheet, [{ r: g.r0, c: col, input: name }])
    } else if (kind === 8 && c.paths().length === 3 && rand(2)) {
      const at = c.paths().findIndex((p, i) => i > 0 && p !== t?.sheet)
      if (at < 0) return
      say(`delete sheet ${at}`)
      const path = c.paths()[at]
      await c.client.call('xlsx.bookOp', { op: 'delete', index: at })
      c.gone(path)
    } else if (kind === 9) {
      const to = rand(c.paths().length)
      say(`merge on ${to}`)
      await c.client.call('xlsx.sheetOp', to, { op: 'merge', range: [parse('I2:J2'), parse('B10:C10')][rand(2)] })
    } else if (kind >= 10) {
      const which = kind === 13 ? 'xlsx.redo' : 'xlsx.undo'
      say(which.slice(5))
      await c.client.call(which)
    }
  }
  /** a refusal is an answer: a table in the way, merged cells, a sheet gone */
  const tried = (who: number, back?: boolean) => act(who, back).catch((e: Error) => void log.push(`  ${'ABC'[who]} refused: ${e.message}`))

  await check(copies, log)
  for (let round = 0; round < 7; round++) {
    const many = rand(copies.length) + 1
    const first = rand(copies.length)
    log.push(`round ${round}`)
    await Promise.all(Array.from({ length: many }, (_, i) => tried((first + i) % copies.length)))
    await check(copies, log)
  }
  // then it is taken back, and made again, one at a time
  log.push('taking back')
  for (let i = 0; i < 10; i++) {
    await tried(rand(copies.length), true)
    await check(copies, log)
  }
  for (const c of copies) {
    c.collab.close()
    c.client.destroy()
  }
}

// (without CUT_SEEDS a handful: the last two found an Undo that, rolled back, left a copy with the table on another sheet)
const FIRST = Number(process.env.CUT_FIRST ?? 1)
/**
 * One action at a time, so that what is right is known: every item of the table is in the workbook once (or gone because
 * somebody deleted its row, column or sheet), and the table is over those there are. All of them cut, take back, and
 * insert and delete rows and columns, on any sheet. (No cut to where the table is: taken back after another moved the
 * cells on, it writes them a second time, of a table or not.)
 */
async function walk(seed: number) {
  let state = (seed * 2654435761) | 0
  const rand = (n: number) => {
    state = (Math.imul(state ^ (state >>> 15), 2246822519) + 0x9e3779b9) | 0
    return (state >>> 7) % n
  }
  const hub = new CollabHub()
  const src = await book(spec())
  const copies: Copy[] = []
  for (const name of ['A', 'B', 'C'].slice(0, 2 + rand(2))) copies.push(await join(hub, name, src))
  await settle(copies)
  const log: string[] = []
  const deleted = new Set<string>()
  for (let step = 0; step < 24; step++) {
    const kind = rand(12)
    const who = rand(copies.length)
    const c = copies[who]
    const t = (await tables(c))[0]
    const g = t && parse(t.ref)
    const sheet = t ? c.paths().indexOf(t.sheet) : 0
    const say = (what: string) => log.push(`${'ABC'[who]} ${what}`)
    const before = await items(c)
    let deletes = false
    try {
      if (kind < 3 && g) {
        const to = rand(c.paths().length)
        const [r, col] = [[0, 7], [1, 0], [9, 1], [0, 1], [2, 2], [12, 6]][rand(6)]
        if (to === sheet && r === g.r0 && col === g.c0) continue
        say(`cut ${t.ref} of ${sheet} to ${to}:${r},${col}`)
        const clip = (await c.client.call('xlsx.copy', sheet, g, true)) as XlsxClip
        const [h, w] = clip.size ?? [clip.cells.length, Math.max(...clip.cells.map((x) => x.length))]
        await c.client.call('xlsx.sheetOp', to, { op: 'paste', range: { r0: r, c0: col, r1: r + h - 1, c1: col + w - 1 }, cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true })
      } else if (kind < 6) {
        const on = rand(2) ? sheet : rand(c.paths().length)
        const rowwise = rand(2) === 0
        const at = rand(rowwise ? 16 : 12)
        const ins = rand(3) > 0
        deletes = !ins
        say(`${ins ? 'insert' : 'delete'} ${rowwise ? 'row' : 'column'} ${at} of ${on}`)
        await c.client.call('xlsx.sheetOp', on, { op: rowwise ? (ins ? 'insertRows' : 'deleteRows') : ins ? 'insertCols' : 'deleteCols', at, n: 1 })
      } else {
        const which = kind < 10 ? 'xlsx.undo' : 'xlsx.redo'
        say(which.slice(5))
        await c.client.call(which)
      }
    } catch (e) {
      log.push(`  refused: ${(e as Error).message}`)
    }
    await check(copies, log)
    const now = await items(c)
    const found = (await tables(c))[0]
    const at = found && parse(found.ref)
    for (const [item, places] of now) {
      if (!places.length && deletes && before.get(item)!.length) deleted.add(item)
      if (process.env.CUT_LOG && places.length !== (places.length === 0 && deleted.has(item) ? 0 : 1)) console.log(log.join('\n'), item, places, found)
      expect({ log, item, places: places.length }).toEqual({ log, item, places: places.length === 0 && deleted.has(item) ? 0 : 1 })
      for (const place of places) {
        const [on, rc] = place.split(':')
        const [r, col] = rc.split(',').map(Number)
        const inside = c.paths().indexOf(found.sheet) === Number(on) && r > at.r0 && r <= at.r1 && col >= at.c0 && col <= at.c1
        if (process.env.CUT_LOG && !inside) console.log(log.join('\n'), item, place, found, c.paths())
        expect({ log, item, place, table: `${found.ref}`, inside }).toEqual({ log, item, place, table: `${found.ref}`, inside: true })
      }
    }
  }
  for (const c of copies) {
    c.collab.close()
    c.client.destroy()
  }
}

const asked = process.env.CUT_SEEDS ? Array.from({ length: Number(process.env.CUT_SEEDS) }, (_, i) => FIRST + i) : process.env.CUT_FIRST ? [FIRST] : undefined

const all = (name: string, one: (seed: number) => Promise<void>, few: number[], seeds = asked ?? few) => test(`${name}, ${seeds.length} random runs`, async () => {
  const failed: string[] = []
  for (const seed of seeds) {
    try {
      await one(seed)
    } catch (e) {
      if (!process.env.CUT_ALL) {
        console.log('seed', seed)
        throw e
      }
      const m = (e as { message: string }).message.replace(/\x1b\[[0-9;]*m/g, '')
      failed.push(`${seed} ${/- Expected/.test(m) ? (/"header"/.test(m) ? 'header' : /"many"/.test(m) ? 'tables' : 'copies') : m.slice(0, 80)}`)
    }
  }
  expect(failed).toEqual([])
}, 3_000_000)

all('cut tables in a room', run, [1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 1121, 1429])
// (113: a row deleted through both places of a table, at another row of each)
all('cut tables in a room, one action after another', walk, [1, 2, 3, 4, 5, 113])
