/** Array formulas over several cells in a room: what one person pastes, fills or takes back where another works too. */
import { expect, test } from 'bun:test'
import { CollabHub, MemoryTransport, startCollab } from '../src/collab'
import { openSource } from '../src/core/source'
import { DocumentClient } from '../src/core/worker/client'
import type { Range, SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { ZipArchive } from '../src/core/zip'
import { at, book, cell, openBook } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const range = (a: string, b = a): Range => ({ r0: at(a).r, c0: at(a).c, r1: at(b).r, c1: at(b).c })
/** numbers in A1:B3; C1:C3 is `{=A1:A3*2}` */
const ROWS =
  `<row r="1">${cell('A1', 1)}${cell('B1', 10)}<c r="C1"><f t="array" ref="C1:C3">A1:A3*2</f><v>2</v></c></row>` +
  `<row r="2">${cell('A2', 2)}${cell('B2', 20)}${cell('C2', 4)}</row><row r="3">${cell('A3', 3)}${cell('B3', 30)}${cell('C3', 6)}</row>`

async function room(...names: string[]) {
  const hub = new CollabHub()
  const file = await book({ sheets: [{ name: 'S', rows: ROWS }] })
  const all = await Promise.all(
    names.map(async (name) => {
      const client = await DocumentClient.open(file, { worker: false })
      await client.call('xlsx.load', 0)
      await sleep(20)
      const transport = new MemoryTransport(hub, () => 0)
      const collab = startCollab(client, { transport, room: 'arrays', user: { name } })
      return {
        client,
        collab,
        transport,
        set: (ref: string, input: string) => client.call('xlsx.set', 0, [{ r: at(ref).r, c: at(ref).c, input }]),
        clear: (g: Range) => client.call('xlsx.sheetOp', 0, { op: 'clear', range: g } as SheetOp),
        fill: (g: Range, dir: 'down' | 'right') => client.call('xlsx.sheetOp', 0, { op: 'fill', range: g, dir } as SheetOp),
        /** `from`: the cell the copy says it was made at, for another distance than it was */
        async paste(g: Range, to: string, from?: string) {
          const clip = (await client.call('xlsx.copy', 0, g)) as XlsxClip
          const p = at(to)
          const o = from ? at(from) : { r: clip.range.r0, c: clip.range.c0 }
          await client.call('xlsx.sheetOp', 0, { op: 'paste', range: { r0: p.r, c0: p.c, r1: p.r + g.r1 - g.r0, c1: p.c + g.c1 - g.c0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: o.r, c0: o.c } } as SheetOp)
        },
      }
    }),
  )
  const settle = async () => {
    for (let i = 0; i < 1000; i++) {
      await sleep(2)
      const live = all.filter((x) => x.collab.status === 'live')
      await Promise.all(live.map((x) => x.collab.session.idle()))
      if (live.every((x) => x.collab.pending === 0) && new Set(live.map((x) => x.collab.session.rev)).size <= 1) return
    }
    throw new Error('did not settle')
  }
  const away = (x: (typeof all)[number]) => x.transport.drop()
  const back = async (x: (typeof all)[number]) => {
    x.transport.connect()
    for (let i = 0; i < 1000 && x.collab.status !== 'live'; i++) await sleep(2)
    await settle()
  }
  /** what every copy holds, the same in all of them: the arrays, and the values of the cells asked for */
  const alike = async (...refs: string[]) => {
    await settle()
    const seen = await Promise.all(
      all.map(async (x) => {
        const xml = new TextDecoder().decode(await (await ZipArchive.open(await openSource(await x.client.call('save')))).bytes('xl/worksheets/sheet1.xml'))
        const arrays = [...xml.matchAll(/<f t="array" ref="([^"]*)"[^>]*>([^<]*)/g)].map((m) => `${m[1]} ${m[2]}`)
        const { rows } = await x.client.call('xlsx.block', 0, 0, 40)
        const values = refs.map((ref) => String(rows.find((r) => r.r === at(ref).r)?.cells.find((c) => c[0] === at(ref).c)?.[1] ?? ''))
        return { arrays, values, digest: await x.client.call('collab.digest') }
      }),
    )
    for (const other of seen.slice(1)) expect(other).toEqual(seen[0])
    return { arrays: seen[0].arrays, values: seen[0].values }
  }
  await settle()
  return { all, away, back, settle, alike, close: () => all.forEach((x) => (x.collab.close(), x.client.destroy())) }
}
const OWN = 'C1:C3 A1:A3*2'

test('Undo of an array pasted leaves the one somebody else pasted over it since', async () => {
  const { all: [ann, bob], settle, alike, close } = await room('Ann', 'Bob')
  await ann.paste(range('C1', 'C3'), 'F1')
  await settle()
  // (hers reads D1:D3, and his B1:B3. F2 and F3 of his show what those cells were given when she pasted: 4 and 6)
  await bob.set('B2', '2')
  await bob.set('B3', '3')
  await bob.paste(range('C1', 'C3'), 'F1', 'E1')
  expect(await alike('F1', 'F2', 'F3')).toEqual({ arrays: [OWN, 'F1:F3 B1:B3*2'], values: ['20', '4', '6'] })
  await ann.client.call('xlsx.undo')
  expect(await alike('F1', 'F2', 'F3')).toEqual({ arrays: [OWN, 'F1:F3 B1:B3*2'], values: ['20', '4', '6'] })
  // he takes his back, and hers is there
  await bob.client.call('xlsx.undo')
  expect((await alike()).arrays).toEqual([OWN, 'F1:F3 D1:D3*2'])
  close()
})

test('Undo brings an array back onto cells others have emptied, also when it is made again after more of theirs', async () => {
  const { all: [ann, bob], away, back, settle, alike, close } = await room('Ann', 'Bob')
  await ann.paste(range('B1', 'C3'), 'E1')
  await ann.fill(range('E1', 'F3'), 'right')
  expect(await alike('F1', 'F2', 'F3')).toEqual({ arrays: [OWN], values: ['10', '20', '30'] })
  away(ann)
  await ann.client.call('xlsx.undo')
  await bob.clear(range('F2', 'F3'))
  await settle()
  await bob.set('H1', '1')
  await bob.set('H2', '2')
  await back(ann)
  expect(await alike('F1', 'F2', 'F3')).toEqual({ arrays: [OWN, 'F1:F3 D1:D3*2'], values: ['0', '0', '0'] })
  await ann.client.call('xlsx.redo')
  expect(await alike('F1', 'F2', 'F3')).toEqual({ arrays: [OWN], values: ['10', '20', '30'] })
  close()
})

test('Undo of an array of which somebody wrote over a part takes away what is left of it, and no array comes back when it is made again', async () => {
  const { all: [ann, bob], away, back, settle, alike, close } = await room('Ann', 'Bob')
  // (pasted at the same time: his 2 goes over a part of her array, which is none from then on)
  away(bob)
  await bob.set('F2', 'his')
  await ann.paste(range('C1', 'C3'), 'F1')
  await back(bob)
  expect((await alike('F2')).values).toEqual(['his'])
  expect((await alike()).arrays).toEqual([OWN])
  away(ann)
  await ann.client.call('xlsx.undo')
  await bob.set('H1', '1')
  await settle()
  await bob.set('H2', '2')
  await back(ann)
  expect(await alike('F1', 'F2')).toEqual({ arrays: [OWN], values: ['', 'his'] })
  close()
})

for (const first of ['the one that is over a part of the array', 'the one it reads'] as const)
  test(`a part of an array written over while somebody types what it reads: its other cells keep one value in every copy (away: ${first})`, async () => {
    const { all: [ann, bob], away, back, settle, alike, close } = await room('Ann', 'Bob')
    away(bob)
    await bob.set('D2', 'his')
    await ann.paste(range('C1', 'C3'), 'D1')
    await settle()
    if (first === 'the one it reads') {
      away(ann)
      await ann.set('B3', '7')
      await back(bob)
      // (his was there first: 30 doubled)
      await back(ann)
      expect(await alike('D2', 'D3')).toEqual({ arrays: [OWN], values: ['his', '60'] })
    } else {
      await ann.set('B3', '7')
      await back(bob)
      expect(await alike('D2', 'D3')).toEqual({ arrays: [OWN], values: ['his', '14'] })
    }
    close()
  })

test('a fill from the results of an array while somebody types what it reads gives one value in every copy', async () => {
  const { all: [ann, bob], away, back, settle, alike, close } = await room('Ann', 'Bob')
  away(bob)
  await bob.fill(range('C3', 'C5'), 'down')
  await ann.set('A3', '9')
  await settle()
  await back(bob)
  expect(await alike('C3', 'C4', 'C5')).toEqual({ arrays: [OWN], values: ['18', '18', '18'] })
  // and the other way round
  away(ann)
  await ann.set('A3', '4')
  await bob.fill(range('C3', 'E3'), 'right')
  await settle()
  await back(ann)
  expect(await alike('C3', 'D3', 'E3')).toEqual({ arrays: [OWN], values: ['8', '18', '18'] })
  close()
})

test('a copy that says its arrays lie over each other: no cell is in two, and it takes no time', async () => {
  const o = await openBook(await book({ sheets: [{ name: 'S', rows: ROWS }] }))
  const paste = (n: number, size: number) => {
    const cells = Array.from({ length: n }, () => Array.from({ length: n }, () => [0, 1, 0, '$A$1', null, { array: [size, size] }]))
    return o.engine.call('xlsx.sheetOp', [0, { op: 'paste', range: range('H1'), size: [2000, 2000], cells, from: { sheet: 'xl/worksheets/sheet1.xml', r0: 0, c0: 7 } } as never])
  }
  await paste(3, 2)
  const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
  expect([...xml.matchAll(/<f t="array" ref="([^"]*)"/g)].map((m) => m[1])).toEqual(['C1:C3', 'H1:I2', 'J1:K2', 'H3:I4', 'J3:K4'])
  await o.engine.call('xlsx.undo', [])
  const from = performance.now()
  await expect(paste(40, 1500)).rejects.toThrow('Too many cells to paste at once')
  expect(performance.now() - from).toBeLessThan(5000)
}, 20_000)
