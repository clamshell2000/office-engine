/** a fill from a cell that only shows a result of a formula above or beside it: an empty cell, as in Excel (#1710) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { ClipCell, SheetOp, XlsxClip } from '../src/core/xlsx/types'
import { at, book, openBook, rows, type Opened } from './xlsx-builder'

const range = (a: string, b = a) => ({ r0: at(a).r, c0: at(a).c, r1: at(b).r, c1: at(b).c })
const FILE = () => book({ sheets: [{ name: 'S', rows: rows([[10], [20], [30]]) }] })
/** 10, 20, 30 in A1:A3 and =A1:A3*2 typed in C2 */
async function open(formula = '=A1:A3*2', cell = 'C2') {
  const o = await openBook(await FILE())
  await o.set(0, cell, formula)
  return o
}
const op = (o: Opened, x: SheetOp) => o.engine.call('xlsx.sheetOp', [0, x]) as Promise<{ filled?: string }>
const shown = async (o: Opened, a: string, b: string) => {
  const g = range(a, b)
  const out: string[] = []
  for (let r = g.r0; r <= g.r1; r++) for (let c = g.c0; c <= g.c1; c++) out.push((await o.shown(0, r, c)) || '-')
  return out.join()
}

describe('the results of a formula stay when a fill begins at one of them', () => {
  test('Ctrl+D over C3:C5 (the report), and Undo', async () => {
    const o = await open()
    await op(o, { op: 'fill', range: range('C3', 'C5'), dir: 'down' })
    expect(await shown(o, 'C1', 'C6')).toBe('-,20,40,60,-,-')
    await o.set(0, 'A1', '11')
    expect(await shown(o, 'C2', 'C5')).toBe('22,40,60,-')
    await o.engine.call('xlsx.undo', [])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, 'C2', 'C5')).toBe('20,40,60,-')
    await o.engine.call('xlsx.redo', [])
    expect(await shown(o, 'C2', 'C5')).toBe('20,40,60,-')
  })

  test('Ctrl+R out of them, and along a row of them', async () => {
    const o = await open()
    await op(o, { op: 'fill', range: range('C3', 'E4'), dir: 'right' })
    expect(await shown(o, 'C2', 'E4')).toBe('20,-,-,40,-,-,60,-,-')
    const across = await open('=TRANSPOSE(A1:A3)', 'C1')
    await op(across, { op: 'fill', range: range('D1', 'G1'), dir: 'right' })
    expect(await shown(across, 'C1', 'G1')).toBe('10,20,30,-,-')
  })

  test('the fill handle: one, two and all but the first; the tag of it says copied', async () => {
    for (const [from, to] of [['C3', 'C3'], ['C3', 'C4'], ['C4', 'C4']]) {
      for (const mode of ['auto', 'series'] as const) {
        const o = await open()
        const res = await op(o, { op: 'fill', range: range(from, 'C7'), dir: 'down', mode, src: range(from, to) })
        expect(await shown(o, 'C2', 'C7')).toBe('20,40,60,-,-,-')
        if (mode === 'auto') expect(res.filled).toBe('copy')
      }
    }
  })

  test('"Copy cells" of the tag: the block it repeats has nothing of them, their formats it has', async () => {
    const o = await open()
    const clip = (whole: boolean) => o.engine.call('xlsx.copy', [0, range('C3', 'C4'), false, undefined, whole]) as Promise<XlsxClip>
    expect((await clip(true)).cells.flat()).toEqual([null, null] as ClipCell[])
    // (a copy to the clipboard has the values)
    expect((await clip(false)).cells.flat().map((c) => c?.[1])).toEqual([40, 60])
    expect((await clip(false)).text).toBe('40\n60')
  })

  test('a format of the cell goes on, the value does not; what is in the way is emptied as by any empty cell', async () => {
    const o = await open()
    await o.engine.call('xlsx.format', [0, [range('C4')], { b: true }])
    await o.set(0, 'C6', '7')
    await op(o, { op: 'fill', range: range('C4', 'C7'), dir: 'down' })
    expect(await shown(o, 'C2', 'C7')).toBe('20,40,60,-,-,-')
    const f = async (ref: string) => ((await o.engine.call('xlsx.formatOf', [0, range(ref)])) as { b?: boolean }).b
    expect([await f('C4'), await f('C6'), await f('C8')].map(Boolean)).toEqual([true, true, false])
  })

  test('numbers beside them go on; a gap where a result is stays one', async () => {
    const o = await open('=A1:A3*2', 'C1')
    await o.set(0, 'B1', '1')
    await o.set(0, 'B2', '2')
    await op(o, { op: 'fill', range: range('B1', 'C5'), dir: 'down', mode: 'auto', src: range('B1', 'C2') })
    // (C1 holds the formula itself: it goes on, and C2 is empty)
    expect(await shown(o, 'B1', 'B5')).toBe('1,2,3,4,5')
  })
})

describe('as before', () => {
  test('the formula itself is filled, and spills where there is room', async () => {
    const o = await open('=TRANSPOSE($A$1:$A$3)', 'C1')
    await op(o, { op: 'fill', range: range('C1', 'C3'), dir: 'down' })
    expect(await shown(o, 'C1', 'E3')).toBe('10,20,30,10,20,30,10,20,30')
  })

  test('a value filled over the results is in their way', async () => {
    const o = await open('=A1:A3*2', 'C2')
    await o.set(0, 'C1', '5')
    await op(o, { op: 'fill', range: range('C1', 'C3'), dir: 'down' })
    expect(await shown(o, 'C1', 'C4')).toBe('5,5,5,-')
    const p = await open()
    await p.set(0, 'B3', '5')
    await op(p, { op: 'fill', range: range('B3', 'C3'), dir: 'right' })
    expect(await shown(p, 'C2', 'C4')).toBe('#SPILL!,5,-')
  })

  test('an array formula entered over C2:C4 is no spill: a cell of it is repeated as its value', async () => {
    const xml = '<row r="1"><c r="A1"><v>10</v></c></row><row r="2"><c r="A2"><v>20</v></c><c r="C2"><f t="array" ref="C2:C4">A1:A3*2</f><v>20</v></c></row><row r="3"><c r="A3"><v>30</v></c><c r="C3"><v>40</v></c></row><row r="4"><c r="C4"><v>60</v></c></row>'
    const o = await openBook(await book({ sheets: [{ name: 'S', rows: xml }] }))
    await op(o, { op: 'fill', range: range('C4', 'C6'), dir: 'down' })
    expect(await shown(o, 'C2', 'C6')).toBe('20,40,60,60,60')
    await expect(op(o, { op: 'fill', range: range('C3', 'C5'), dir: 'down' })).rejects.toThrow()
  })
})

test('in a room both copies keep the results, through Undo and Redo of the fill', async () => {
  const blob = await FILE()
  const hub = new CollabHub()
  const join = async (name: string) => {
    const client = await DocumentClient.open(blob, { worker: false })
    await client.call('xlsx.load', 0)
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'r', user: { name } }) }
  }
  const both = [await join('Ann'), await join('Bo')]
  const column = async () => {
    for (let i = 0; i < 300; i++) {
      await new Promise((r) => setTimeout(r, 10))
      if (both.every((x) => x.collab.pending === 0 && x.collab.status === 'live') && both[0].collab.session.rev === both[1].collab.session.rev) break
    }
    const [a, b] = await Promise.all(both.map(async (x) => { const { rows } = await x.client.call('xlsx.block', 0, 1, 5); return [1, 2, 3, 4].map((r) => rows.find((y) => y.r === r)?.cells.find((k) => k[0] === 2)?.[1] || '-') }))
    expect(b).toEqual(a)
    expect(await both[0].client.direct('collab.digest')).toEqual(await both[1].client.direct('collab.digest'))
    return a.join()
  }
  const [ann, bo] = both.map((x) => x.client)
  await ann.call('xlsx.set', 0, [{ r: 1, c: 2, input: '=A1:A3*2' }])
  expect(await column()).toBe('20,40,60,-')
  // (at the same time: what the formula reads changes)
  await Promise.all([ann.call('xlsx.sheetOp', 0, { op: 'fill', range: range('C3', 'C5'), dir: 'down' }), bo.call('xlsx.set', 0, [{ r: 1, c: 0, input: '25' }])])
  expect(await column()).toBe('20,50,60,-')
  await ann.call('xlsx.undo')
  expect(await column()).toBe('20,50,60,-')
  await ann.call('xlsx.redo')
  expect(await column()).toBe('20,50,60,-')
  for (const x of both) {
    x.collab.close()
    x.client.destroy()
  }
})
