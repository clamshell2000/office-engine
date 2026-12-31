/** the drag of the fill handle over a row of a list (#1589), and over dates at uneven steps (#1590) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import type { SheetOp } from '../src/core/xlsx/types'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

// style 1: a date, 2: a date with its time
const STYLES =
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><numFmts count="2"><numFmt numFmtId="170" formatCode="yyyy\\-mm\\-dd"/><numFmt numFmtId="171" formatCode="yyyy\\-mm\\-dd\\ hh:mm"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="3"><xf/><xf numFmtId="170" applyNumberFormat="1"/><xf numFmtId="171" applyNumberFormat="1"/></cellXfs></styleSheet>'
const day = (iso: string, s = 1): CellSpec => ({ s, v: (Date.parse(iso + (iso.length > 10 ? ':00Z' : 'T00:00Z')) - Date.UTC(1899, 11, 30)) / 86400000 })

type Cells = (CellSpec | null)[][]
type Mode = 'auto' | 'series'
const op = (cells: Cells, more: number, dir: 'down' | 'right', mode: Mode): SheetOp => {
  const [r1, c1] = [cells.length - 1, cells[0].length - 1]
  return { op: 'fill', range: { r0: 0, c0: 0, r1: r1 + (dir === 'down' ? more : 0), c1: c1 + (dir === 'right' ? more : 0) }, dir, mode, src: { r0: 0, c0: 0, r1, c1 } }
}
/** the block `cells`, dragged `more` rows down (columns to the right): what the new cells show, a row (column) a text */
async function dragged(cells: Cells, more = 3, dir: 'down' | 'right' = 'down', mode: Mode = 'auto') {
  const o = await openBook(await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows(cells) }] }))
  await o.engine.call('xlsx.sheetOp', [0, op(cells, more, dir, mode)])
  const lines: string[] = []
  for (let k = 0; k < more; k++) {
    const line: string[] = []
    if (dir === 'down') for (let c = 0; c < cells[0].length; c++) line.push(await o.shown(0, cells.length + k, c))
    else for (let r = 0; r < cells.length; r++) line.push(await o.shown(0, r, cells[0].length + k))
    lines.push(line.join(' | '))
  }
  return lines
}

describe('a row of a list under the fill handle (#1589)', () => {
  test('its number counts up, and so does the number a text begins with', async () => {
    expect(await dragged([[1, 'Desk lamp', '2 pcs', day('2026-01-15'), 'Q3 2026']])).toEqual([
      '2 | Desk lamp | 3 pcs | 2026-01-16 | Q4 2026',
      '3 | Desk lamp | 4 pcs | 2026-01-17 | Q1 2027',
      '4 | Desk lamp | 5 pcs | 2026-01-18 | Q2 2027',
    ])
  })

  test('to the right as well: a column of it', async () => {
    expect(await dragged([[7], ['Desk lamp'], ['2 pcs']], 2, 'right')).toEqual(['8 | Desk lamp | 3 pcs', '9 | Desk lamp | 4 pcs'])
  })

  test('numbers alone are copied, empty cells beside them or not', async () => {
    expect(await dragged([[5, 7]], 2)).toEqual(['5 | 7', '5 | 7'])
    expect(await dragged([[5, null, 7]], 2)).toEqual(['5 |  | 7', '5 |  | 7'])
    expect(await dragged([[5]], 2)).toEqual(['5', '5'])
  })

  test('a date or TRUE beside a number makes it count up, a formula does not', async () => {
    expect(await dragged([[5, { f: 'A1*2', v: 10 }]], 2)).toEqual(['5 | 10', '5 | 10'])
    expect(await dragged([[5, { f: 'A1*2', v: 10 }, 'Lamp']], 2)).toEqual(['6 | 12 | Lamp', '7 | 14 | Lamp'])
    expect(await dragged([[5, day('2026-01-15')]], 2)).toEqual(['6 | 2026-01-16', '7 | 2026-01-17'])
    expect(await dragged([[5, true]], 2)).toEqual(['6 | TRUE', '7 | TRUE'])
  })

  test('two rows go on at the step they have, whatever is beside them', async () => {
    expect(await dragged([[1, 'a'], [3, 'b']], 2)).toEqual(['5 | a', '7 | b'])
    expect(await dragged([[4, 'a'], [4, 'b']], 2)).toEqual(['4 | a', '4 | b'])
  })
})

describe('a text that begins with a number (#1589)', () => {
  const down = async (texts: string[], more = 2) => (await dragged(texts.map((t) => [t]), more)).join()
  test('counts up, at the step of several', async () => {
    expect(await down(['2 pcs'])).toBe('3 pcs,4 pcs')
    expect(await down(['2 pcs', '4 pcs'])).toBe('6 pcs,8 pcs')
    expect(await down(['09 boxes'])).toBe('10 boxes,11 boxes')
    expect(await down(['1 (new)'])).toBe('2 (new),3 (new)')
  })
  test('those with other words are series of their own', async () => {
    expect(await down(['2 pcs', '5 boxes'])).toBe('3 pcs,6 boxes')
  })
  test('a text that ends in a number too counts that one up', async () => {
    expect(await down(['2 pcs of 10'])).toBe('2 pcs of 11,2 pcs of 12')
    expect(await down(['1st'])).toBe('2nd,3rd')
  })
  test('what begins with no whole number, or with no word after it, is repeated', async () => {
    for (const t of ['2.5 kg', '1 1/2 cups', '2pcs', '1,000 kg', '-2 pcs', '1234567890123456 pcs', '10%-off sale']) expect([t, await down([t], 1)]).toEqual([t, t])
  })
  test('Fill Series counts it up as well', async () => {
    expect(await dragged([['2 pcs']], 2, 'down', 'series')).toEqual(['3 pcs', '4 pcs'])
  })
})

describe('dates at uneven steps (#1590)', () => {
  const column = async (dates: string[], more = 3, mode: Mode = 'auto', s = 1) => (await dragged(dates.map((d) => [day(d, s)]), more, 'down', mode)).join()
  test('are repeated by the drag, without a time of day', async () => {
    const dates = ['2026-01-15', '2026-02-15', '2026-04-15']
    expect(await column(dates)).toBe(dates.join())
    expect(await column(dates, 3, 'auto', 2)).toBe(dates.map((d) => d + ' 00:00').join())
    // (what a formula reads of the first one)
    const o = await openBook(await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows([...dates.map((d) => [day(d)]), [null, { f: 'HOUR(A4)', v: 0 }], [null, { f: 'A4=DATE(2026,1,15)', v: 0 }]]) }] }))
    await o.engine.call('xlsx.sheetOp', [0, op(dates.map((d) => [day(d)]), 3, 'down', 'auto')])
    expect([await o.shown(0, 3, 1), await o.shown(0, 4, 1)]).toEqual(['0', 'TRUE'])
  })
  test('and so are those with other cells among them', async () => {
    const lines = await dragged([[day('2026-01-15')], [day('2026-02-15')], [day('2026-04-15')], ['Total']], 4)
    expect(lines).toEqual(['2026-01-15', '2026-02-15', '2026-04-15', 'Total'])
  })
  test('those at even steps go on: days, weeks, months, years, and back', async () => {
    expect(await column(['2026-01-15', '2026-01-18'])).toBe('2026-01-21,2026-01-24,2026-01-27')
    expect(await column(['2026-01-15', '2026-01-22', '2026-01-29'])).toBe('2026-02-05,2026-02-12,2026-02-19')
    expect(await column(['2026-01-31', '2026-02-28'])).toBe('2026-03-31,2026-04-30,2026-05-31')
    expect(await column(['2024-02-29', '2025-02-28'], 1)).toMatch(/^2026-02-2[78]$/)
    expect(await column(['2026-01-15', '2026-01-14'])).toBe('2026-01-13,2026-01-12,2026-01-11')
    expect(await column(['2026-01-15T06:00', '2026-01-15T18:00'], 2, 'auto', 2)).toBe('2026-01-16 06:00,2026-01-16 18:00')
  })
  test('Fill Series goes through them, by whole days', async () => {
    const got = await column(['2026-01-15', '2026-02-15', '2026-04-15'], 3, 'series', 2)
    expect(got).toBe('2026-05-25 00:00,2026-07-09 00:00,2026-08-23 00:00')
    // (dates that have a time keep the line's)
    expect(await column(['2026-01-15T00:00', '2026-01-16T12:00', '2026-01-17T00:00'], 1, 'series', 2)).toBe('2026-01-18 04:00')
  })
  test('numbers at uneven steps go on along their line as before', async () => {
    expect((await dragged([[1], [2], [10]], 2)).join()).toBe('13.33333333,17.83333333')
  })
})

test('in a room both people see the same, and Undo takes it back', async () => {
  const file = await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows([[1, 'Desk lamp', '2 pcs', day('2026-01-15')]]) }] })
  const hub = new CollabHub()
  const people = await Promise.all(['Ann', 'Bob'].map(async (name) => {
    const client = await DocumentClient.open(file.slice(), { worker: false })
    await client.call('xlsx.load', 0)
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 0), room: 'fill', user: { name } }) }
  }))
  const settle = async () => { for (let i = 0; i < 40; i++) await new Promise((r) => setTimeout(r, 1)) }
  const row = (p: (typeof people)[number], r: number) => Promise.all([0, 1, 2].map(async (c) => ((await p.client.call('xlsx.cell', 0, r, c)) as { value?: unknown } | undefined)?.value ?? null))
  await settle()
  await people[0].client.call('xlsx.sheetOp', 0, op([[1, 'Desk lamp', '2 pcs', day('2026-01-15')]], 2, 'down', 'auto'))
  await settle()
  for (const p of people) expect(await row(p, 2)).toEqual(['3', 'Desk lamp', '4 pcs'])
  await people[0].client.call('xlsx.undo')
  await settle()
  for (const p of people) expect(await row(p, 2)).toEqual([null, null, null])
  for (const p of people) { p.collab.close(); p.client.destroy() }
})
