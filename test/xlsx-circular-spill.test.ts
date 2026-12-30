/**
 * Circles through the cells a dynamic array formula fills: a cell it fills is its own to be asked for. Whatever was
 * entered first and whatever was filled before, the workbook holds what a full calculation of its saved file gives,
 * and every copy of a room holds it, one that joins from a snapshot too.
 */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { compact } from '../src/collab/compact'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { at, book } from './xlsx-builder'

type Step = [string, string] | 'undo'

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))

/** the cells of the first sheet as the file holds them: formulas, values and the cells each array fills */
async function held(client: DocumentClient): Promise<string> {
  const zip = await ZipArchive.open(new BlobSource((await client.call('save')) as Blob))
  const xml = new TextDecoder().decode(await zip.bytes('xl/worksheets/sheet1.xml'))
  const cells = xml.match(/<c [^>]*?(?:\/>|>.*?<\/c>)/g) ?? []
  return cells
    .filter((c) => !c.endsWith('/>'))
    .map((c) => {
      const ref = / ref="([^"]+)"/.exec(c)?.[1] ?? / r="([^"]+)"/.exec(c)![1]
      return `${ref}=${/<v>([^<]*)<\/v>/.exec(c)?.[1] ?? ''}`
    })
    .sort()
    .join(' ')
}

/** what computing all of the saved file gives */
async function computed(client: DocumentClient): Promise<string> {
  const re = await DocumentClient.open((await client.call('save')) as Blob, { worker: false })
  await re.call('xlsx.load', 0)
  const engine = (re as unknown as { engine: { xed(): { workbook: { settled(): Promise<void> }; recalcAll(): void } } }).engine
  await engine.xed().workbook.settled()
  const opened = await held(re)
  engine.xed().recalcAll()
  const all = await held(re)
  re.destroy()
  return opened === all ? all : `${opened} / ${all}`
}

async function play(steps: Step[], calcPr?: string): Promise<string[]> {
  const src = await book({ ...(calcPr ? { calcPr } : {}), sheets: [{ name: 'S', rows: '<row r="1"><c r="Z1"><v>0</v></c></row>' }] })
  const hub = new CollabHub()
  const copies: { client: DocumentClient; collab: Collab }[] = []
  const join = async (file: Parameters<typeof DocumentClient.open>[0], base?: number) => {
    const client = await DocumentClient.open(file, { worker: false })
    await client.call('xlsx.load', 0)
    const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name: 'u' }, base })
    for (let i = 0; i < 400 && collab.status !== 'live'; i++) await sleep(1)
    copies.push({ client, collab })
  }
  const settle = async () => {
    for (let i = 0; i < 600; i++) {
      await sleep(1)
      await Promise.all(copies.map((c) => c.collab.session.idle()))
      if (copies.every((c) => c.collab.pending === 0) && new Set(copies.map((c) => c.collab.session.rev)).size === 1) return
    }
    throw new Error('did not settle')
  }
  const out: string[] = []
  /** every copy and a full calculation of the file agree */
  const check = async () => {
    const live = await held(copies[0].client)
    expect([steps, await computed(copies[0].client)]).toEqual([steps, live])
    for (const c of copies.slice(1)) expect([steps, await held(c.client)]).toEqual([steps, live])
    out.push(live)
  }
  const run = async (who: number, step: Step) => {
    const client = copies[who].client
    if (step === 'undo') await client.call('xlsx.undo')
    else {
      const { r, c } = at(step[0])
      await client.call('xlsx.set', 0, [{ r, c, input: step[1] }])
    }
    await settle()
    await check()
  }
  await join(src)
  for (const step of steps) await run(0, step)
  const server = await DocumentClient.open(src, { worker: false })
  await server.call('xlsx.load', 0)
  const snap = decode(encode(await compact(server, { batches: hub.rooms.get('r')!.log }))) as Parameters<CollabHub['snapshot']>[1]
  const file = await server.call('save')
  server.destroy()
  expect(hub.snapshot('r', snap)).toBe(true)
  await join(file, snap.seq)
  await run(1, ['Z1', '1'])
  await run(0, ['Z1', '2'])
  for (const { client, collab } of copies) {
    collab.close()
    client.destroy()
  }
  return out
}

/** every order of the steps */
function orders<T>(list: T[]): T[][] {
  return list.length < 2 ? [list] : list.flatMap((x, i) => orders(list.filter((_, j) => j !== i)).map((rest) => [x, ...rest]))
}

const BYROW = '=_xlfn.BYROW(A2:A3,_xlfn.LAMBDA(r,SUM(r)+5))'

/** circles: the steps that make one, and what all its cells show */
const CIRCLES: [string, [string, string][], string][] = [
  ['a spill over what reads it', [['C1', '=A2:A3*2'], ['A2', '=C2+1']], 'A2=0 C1=0'],
  ['BYROW read by both its inputs', [['C1', BYROW], ['A2', '=N(C2)+1'], ['A3', '=N(C2)+1']], 'A2=0 A3=0 C1=0'],
  ['two spills that fill each other\'s inputs', [['A1', '=_xlfn.SEQUENCE(3)+C2'], ['C1', '=_xlfn.SEQUENCE(3)+A2']], 'A1=0 C1=0'],
  ['three spills', [['C1', '=A2:A3+1'], ['A2', '=E1:E2+1'], ['E1', '=C1:C2+1']], 'A2=0 C1=0 E1=0'],
  ['a size that depends on the circle', [['C1', '=_xlfn.SEQUENCE(A2+2)'], ['A2', '=C2+1']], 'A2=0 C1=0'],
  ['one spill that reads its own cell', [['C1', '=_xlfn.SEQUENCE(MAX(1,MIN(3,C3)))']], 'C1=0'],
]

describe('a circle through a spill shows 0, in any order of entry', () => {
  for (const [label, cells, shown] of CIRCLES) {
    for (const iterate of [false, true]) {
      test(`${label}${iterate ? ', iterative calculation on' : ''}`, async () => {
        for (const steps of orders(cells)) {
          const out = await play(steps, iterate ? '<calcPr iterate="1"/>' : undefined)
          expect([steps, out[steps.length - 1]]).toEqual([steps, `${shown} Z1=0`])
        }
      }, 60_000)
    }
  }
})

describe('a circle through a spill that is broken', () => {
  test('by an edit: the spills come back; and by undo', async () => {
    const out = await play([['C1', '=A2:A3*2'], ['A2', '=C2+1'], ['A2', '7'], ['A2', '=C2+1'], 'undo'])
    expect(out[2]).toBe('A2=7 C1:C2=14 C2=0 Z1=0')
    expect(out[3]).toBe('A2=0 C1=0 Z1=0')
    expect(out[4]).toBe('A2=7 C1:C2=14 C2=0 Z1=0')
  })

  test('by a cell in the way of the spill: what was in the circle through it is computed', async () => {
    const out = await play([['D3', '=B4:B6+1'], ['B4', '=D5+1'], ['D4', '2']])
    expect(out[1]).toBe('B4=0 D3=0 Z1=0')
    // (a file cannot hold #SPILL! as a value: the blocked formula is written as #VALUE!, and computed again when read)
    expect(out[2]).toBe('B4=1 D3=#VALUE! D4=2 Z1=0')
  })

  test('by the removal of one of its formulas', async () => {
    const out = await play([['B4', '=D5+1'], ['D3', '=B4:B6+1'], ['D3', '2']])
    expect(out[2]).toBe('B4=1 D3=2 Z1=0')
  })
})

describe('what OFFSET and INDIRECT ask for is found when a spill fills it', () => {
  for (const reads of ['=OFFSET(A1,2,2,2,1)', '=INDIRECT("C3:C4")']) {
    test(`a circle with ${reads}, in either order`, async () => {
      for (const steps of orders<[string, string]>([['C2', '=B2:B3+1'], ['B1', reads]])) {
        const out = await play(steps)
        expect([steps, out[1]]).toEqual([steps, 'B1=0 C2=0 Z1=0'])
      }
    })
  }

  test('a whole column, when a spill makes the sheet grow', async () => {
    const out = await play([['A1', '=SUM(OFFSET(C:C,0,0))'], ['C1', '=_xlfn.SEQUENCE(N(B1)+1)'], ['B1', '19']])
    expect(out[2]).toBe('A1=210 B1=19 C1:C20=1 C2=2 C3=3 C4=4 C5=5 C6=6 C7=7 C8=8 C9=9 C10=10 C11=11 C12=12 C13=13 C14=14 C15=15 C16=16 C17=17 C18=18 C19=19 C20=20 Z1=0'.split(' ').sort().join(' '))
  })

  test('a formula that asks for another cell each time is found by the one it asks now', async () => {
    const out = await play([['A1', '=OFFSET(B1,N(B5),0)+1'], ['B5', '1'], ['B5', '2'], ['B3', '=_xlfn.SEQUENCE(1,1,7)'], ['B2', '=_xlfn.SEQUENCE(1,1,4)'], ['B5', '1']])
    expect(out[4]).toContain('A1=8 ')
    expect(out[5]).toContain('A1=5 ')
  })
})

test('a copy of a sheet computes what reads the original by a name: not what was copied from a circle there', async () => {
  // (by a name that is not of the sheet itself: one that is, the copy has of its own cells)
  const src = await book({ names: '<definedName name="nm">INDIRECT("S!A1")</definedName>', sheets: [{ name: 'S', rows: '<row r="1"><c r="A1"><v>1</v></c></row>' }] })
  const client = await DocumentClient.open(src, { worker: false })
  await client.call('xlsx.load', 0)
  await client.call('xlsx.set', 0, [{ r: 0, c: 0, input: '=nm+1' }])
  await client.call('xlsx.bookOp', { op: 'duplicate', index: 0 })
  await client.call('xlsx.load', 1)
  expect(Number((await client.call('xlsx.cell', 0, 0, 0))?.value)).toBe(0)
  expect(Number((await client.call('xlsx.cell', 1, 0, 0))?.value)).toBe(1)
  client.destroy()
})
