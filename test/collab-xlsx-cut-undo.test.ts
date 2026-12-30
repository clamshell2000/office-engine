/** Undo and Redo of a cut in a room: the rules of its cells, and what one person did to the cells since; a sheet name typed with no cell behind it */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { textFollows } from '../src/collab/xlsx-typed'
import { DocumentClient } from '../src/core/worker/client'
import type { SheetOp } from '../src/core/xlsx/types'
import { followTyped } from '../src/core/xlsx/formula/assist'
import { book, cell, unzip } from './xlsx-builder'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
async function join(hub: CollabHub, name: string, file: Blob, opts: any = {}, sheets = [0, 1]) {
  const client = await DocumentClient.open(file, { worker: false, ...opts })
  for (const i of sheets) await client.call('xlsx.load', i)
  const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'x', user: { name } })
  const left: string[] = []
  client.on('collab:left' as never, (k: any) => left.push(k))
  return { client, collab, left }
}
async function settle(cs: any[]) {
  for (let i = 0; i < 500; i++) {
    await sleep(3)
    await Promise.all(cs.map((c) => c.collab.session.idle()))
    if (cs.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && new Set(cs.map((c) => c.collab.session.rev)).size === 1) return
  }
  throw new Error('did not settle ' + cs.map((c) => c.collab.status + ' ' + c.collab.session.error))
}
type Step = (a: any, b: any) => Promise<unknown>
const R = (ref: string) => { const [a, b = a] = ref.split(':').map((x) => ({ c: x.charCodeAt(0) - 65, r: Number(x.slice(1)) - 1 })); return { r0: a!.r, c0: a!.c, r1: b!.r, c1: b!.c } }
const cut = (from: string, to: string, toSheet = 0, sheet = 0): Step => async (a) => {
  const clip: any = await a.client.call('xlsx.copy', sheet, R(from), true)
  const g = clip.range, d = R(to)
  await a.client.call('xlsx.sheetOp', toSheet, { op: 'paste', range: { ...d, r1: d.r0 + g.r1 - g.r0, c1: d.c0 + g.c1 - g.c0 }, cells: clip.cells, from: { sheet: clip.sheet, r0: g.r0, c0: g.c0 }, moved: true, clears: true })
}
const G = `<row r="1">${cell('A1', 1)}${cell('B1', 2)}${cell('D1', 3)}${cell('E1', 4)}</row>`
const tail = '<dataValidations count="2"><dataValidation type="custom" showErrorMessage="1" sqref="A1:A5"><formula1>B1&gt;0</formula1></dataValidation><dataValidation type="custom" showErrorMessage="1" sqref="D1:D5"><formula1>B1&gt;0</formula1></dataValidation></dataValidations>'
const rules = async (c: any) => [...(await (await unzip(await c.client.call('save'))).text('xl/worksheets/sheet1.xml')).matchAll(/<dataValidation [^>]*?sqref="([^"]*)"[^>]*>(?:<formula1>([^<]*))?/g)].map((m) => `[${m[1]}: ${m[2]}]`).join(' ')
test('Undo and Redo of a cut keep rules apart whose relative formulas read from other cells', async () => {
  const file = await book({ sheets: [{ name: 'One', rows: G, tail }, { name: 'Two', rows: '' }] })
  const hub = new CollabHub()
  const a = await join(hub, 'A', file), b = await join(hub, 'B', file)
  await settle([a, b])
  await rules(a)
  await cut('A1:A2', 'G1')(a, b)
  await settle([a, b])
  const moved = await rules(a)
  await b.client.call('xlsx.sheetOp', 0, { op: 'validate', range: R('J9'), rule: { values: ['a'] } } as SheetOp)
  await settle([a, b])
  await a.client.call('xlsx.undo')
  await settle([a, b])
  const sorted = (s: string) => s.match(/\[[^\]]*\]/g)!.filter((x) => !x.startsWith('[J9')).sort()
  const undone = sorted(await rules(a))
  // (each rule says what it said: no range of one is under the formula of the other)
  expect(undone.join(' ')).not.toContain('D1:D5 A1')
  expect(undone).toContain('[D1:D5: B1&gt;0]')
  await a.client.call('xlsx.redo')
  await settle([a, b])
  expect(sorted(await rules(a)).join(' ')).toContain(moved.match(/\[G1[^\]]*\]/)![0].slice(1, 3))
  a.collab.close()
  b.collab.close()
})

test('a sheet name typed with no cell behind it stays, whatever is deleted', () => {
  const sheets = [{ path: 's1', name: 'One' }]
  for (const op of ['deleteRows', 'deleteCols'] as const) {
    const f = textFollows({ t: 'sheet', id: 'x', sheet: 's1', op: { op, at: 0, n: 1 }, did: { name: 'One' } } as any, { sheet: 0 } as any, sheets)!
    for (const typed of ['One!', "A5+One!"]) expect(followTyped(typed, (g) => f.text(g, 's1')).text.endsWith('One!')).toBe(true)
  }
})

describe('a cut of one who is alone in the room', () => {
  const texts = async (c: any) => ((await c.client.call('xlsx.copy', 0, R('A1:F9'), true)) as { text: string }).text
  test('is undone with a row of the pasted cells deleted: all of them are back', async () => {
    const file = await book({ sheets: [{ name: 'One', rows: [1, 2, 3].map((r) => `<row r="${r}">${cell('A' + r, r * 11)}</row>`).join('') }] })
    const a = await join(new CollabHub(), 'A', file, {}, [0])
    await settle([a])
    const was = await texts(a)
    await cut('A1:A3', 'C5')(a, a)
    await settle([a])
    await a.client.call('xlsx.sheetOp', 0, { op: 'deleteRows', at: 5, n: 1 })
    await settle([a])
    await a.client.call('xlsx.undo')
    await settle([a])
    const lines = (t: string) => t.split('\n').map((l) => l.trimEnd()).filter(Boolean)
    expect(lines(await texts(a))).toEqual(lines(was))
    expect(a.left).toEqual([])
    a.collab.close()
  })

  test('is undone and redone where it took cells that a formula beside them fills', async () => {
    const file = await book({ sheets: [{ name: 'One', rows: '' }] })
    const a = await join(new CollabHub(), 'A', file, {}, [0])
    await settle([a])
    await a.client.call('xlsx.set', 0, [{ r: 0, c: 2, input: '=SEQUENCE(3)' }])
    await settle([a])
    const was = await texts(a)
    await cut('C2:C3', 'E1')(a, a)
    await settle([a])
    const moved = await texts(a)
    expect(moved).toContain('1\t\t2')
    for (const [step, now] of [['xlsx.undo', was], ['xlsx.redo', moved]] as const) {
      await a.client.call(step)
      await settle([a])
      expect((await texts(a)).split('\n').map((l) => l.trimEnd())).toEqual(now.split('\n').map((l) => l.trimEnd()))
    }
    expect(a.left).toEqual([])
    a.collab.close()
  })
})
