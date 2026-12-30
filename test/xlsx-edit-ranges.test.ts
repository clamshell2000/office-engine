/** The ranges a protected sheet lets everyone edit (Excel's Allow Edit Ranges, `<protectedRange>`) are not locked (#1284) */
import { describe, expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { movedCells } from '../src/core/xlsx/clip'
import type { Range, SheetOp, UnlockedRows, XlsxClip } from '../src/core/xlsx/types'
import { Rng } from './collab-fuzz-lib'
import { at, book, openBook, rows, type Opened } from './xlsx-builder'

const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>' +
  '<fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>'
const LIST = rows([['Item', 'Qty', 'Price'], ['Pens', 4, 12], ['Paper', 2, 30], ['Tape', 6, 9]])
const range = (sqref: string, more = '') => `<protectedRange sqref="${sqref}" name="P${sqref.length}"${more}/>`
const make = (list: string, flags = '', body = LIST) =>
  book({ styles: STYLES, sheets: [{ name: 'S', rows: body, tail: `<sheetProtection sheet="1"${flags}/>${list && `<protectedRanges>${list}</protectedRanges>`}` }, { name: 'T', rows: rows([[1, 2], [3, 4]]) }] })
const open = async (list: string, flags = '') => openBook(await make(list, flags))
const area = (text: string): Range => {
  const [a, b] = text.split(':')
  const [x, y] = [at(a), at(b ?? a)]
  return { r0: x.r, c0: x.c, r1: y.r, c1: y.c }
}
const op = (o: Opened, x: SheetOp, sheet = 0) => o.engine.call('xlsx.sheetOp', [sheet, x] as never) as Promise<unknown>
/** 'taken', or 'locked' where the edit was refused for a locked cell */
const does = (p: Promise<unknown>) => p.then(() => 'taken', (e: Error) => (/locked/.test(e.message) ? 'locked' : e.message))
const types = async (o: Opened, ...cells: string[]) => {
  const out: string[] = []
  for (const c of cells) out.push(`${c} ${await does(o.set(0, c, '5'))}`)
  return out
}
const unlocked = (o: Opened, sheet = 0) => o.engine.call('xlsx.unlocked', [sheet]) as Promise<UnlockedRows[]>
const sqref = async (o: Opened) => /<protectedRanges>.*<\/protectedRanges>/.exec(await (await o.save()).text('xl/worksheets/sheet1.xml'))?.[0].match(/sqref="([^"]*)"/)?.[1]

describe('a range a protected sheet lets everyone edit', () => {
  test('takes what is typed, the cells beside it do not', async () => {
    const o = await open(range('C2:C4'))
    expect(await types(o, 'C2', 'C4', 'C1', 'C5', 'B2', 'D3')).toEqual(['C2 taken', 'C4 taken', 'C1 locked', 'C5 locked', 'B2 locked', 'D3 locked'])
    expect(await o.shown(0, 1, 2)).toBe('5')
    expect(await unlocked(o)).toEqual([{ r0: 1, r1: 3, cols: [[2, 2]] }])
    expect(await sqref(o)).toBe('C2:C4')
  })

  test('several ranges, also in one element, on empty cells and whole columns, and beside unlocked cells', async () => {
    const o = await open(range('A2 C2:C3') + range('C3:E3') + range('H1:H1048576'))
    expect(await types(o, 'A2', 'A3', 'C2', 'C3', 'E3', 'F3', 'C4', 'H1', 'H900', 'G9')).toEqual(['A2 taken', 'A3 locked', 'C2 taken', 'C3 taken', 'E3 taken', 'F3 locked', 'C4 locked', 'H1 taken', 'H900 taken', 'G9 locked'])
    const mixed = await openBook(await make(range('B2:B3'), '', rows([['x', { s: 1, v: 1 }], [{ s: 1, v: 2 }, 3], [4, 5, { s: 1 }]])))
    expect(await unlocked(mixed)).toEqual([{ r0: 0, r1: 0, cols: [[1, 1]] }, { r0: 1, r1: 1, cols: [[0, 1]] }, { r0: 2, r1: 2, cols: [[1, 2]] }])
  })

  test('stays locked with a password or a list of who may edit it', async () => {
    const hash = ' algorithmName="SHA-512" hashValue="AA==" saltValue="AA==" spinCount="100000"'
    for (const more of [' password="CC1A"', hash, ' securityDescriptor="O:WDG:WDD:(A;;CC;;;WD)"']) {
      const o = await open(range('C2', more) + range('C3'))
      expect(await types(o, 'C2', 'C3')).toEqual(['C2 locked', 'C3 taken'])
    }
    const o = await open('<protectedRange sqref="C2" name="a"><securityDescriptor>O:WDG:WDD:(A;;CC;;;WD)</securityDescriptor></protectedRange>' + range('C3'))
    expect(await types(o, 'C2', 'C3')).toEqual(['C2 locked', 'C3 taken'])
  })

  test('cleared, filled, pasted, cut, sorted: only where all of it is inside', async () => {
    const o = await open(range('B2:C4'), ' sort="0"')
    const copied = ((await o.engine.call('xlsx.copy', [0, area('A2:B3')] as never)) as XlsxClip).cells
    const paste = (to: string, from = 'A2', moved?: boolean) => does(op(o, { op: 'paste', range: area(to), cells: copied, from: { sheet: 'xl/worksheets/sheet1.xml', ...(({ r, c }) => ({ r0: r, c0: c }))(at(from)) }, ...(moved ? { moved } : {}) }))
    expect(await paste('B2')).toBe('taken')
    expect([await paste('C2'), await paste('B4'), await paste('B2', 'A2', true)]).toEqual(['locked', 'locked', 'locked'])
    expect(await does(op(o, { op: 'fill', range: area('B2:B4'), dir: 'down' }))).toBe('taken')
    expect(await does(op(o, { op: 'fill', range: area('B2:B5'), dir: 'down' }))).toBe('locked')
    expect(await does(op(o, { op: 'sort', range: area('B2:C4'), col: 1 }))).toBe('taken')
    expect(await does(op(o, { op: 'sort', range: area('A2:C4'), col: 1 }))).toBe('locked')
    expect(await does(op(o, { op: 'clear', range: area('B3:C4') }))).toBe('taken')
    expect(await does(op(o, { op: 'clear', range: area('B1:C4') }))).toBe('locked')
    // (what the protection says of formats and rows is as it was)
    expect(await does(o.engine.call('xlsx.format', [0, area('B2'), { b: true }] as never))).toContain('protected')
    expect(await does(op(o, { op: 'insertRows', at: 2, n: 1 }))).toContain('inserting rows is not allowed')
  })

  test('a formula the sheet hides is moved by a cut there, and not told by a copy', async () => {
    const styles = STYLES.replace('<cellXfs count="2">', '<cellXfs count="3">').replace('</cellXfs>', '<xf applyProtection="1"><protection hidden="1"/></xf></cellXfs>')
    const body = '<row r="1"><c r="A1"><v>5</v></c><c r="B1" s="2"><f>A1*2</f><v>10</v></c><c r="E1" s="2"><f>A1*3</f><v>15</v></c></row>'
    const o = await openBook(await book({ styles, sheets: [{ name: 'S', rows: body, tail: `<sheetProtection sheet="1"/><protectedRanges>${range('A1:D4')}</protectedRanges>` }] }))
    const clip = async (cell: string, cut: boolean) => (await o.engine.call('xlsx.copy', [0, area(cell), cut] as never)) as XlsxClip
    expect(JSON.stringify([await clip('B1', false), await clip('E1', true)])).not.toContain('A1*')
    const cut = await clip('B1', true)
    expect(JSON.stringify(cut.cells)).not.toContain('A1*')
    const moved = (at: number, clip: XlsxClip) => does(op(o, { op: 'paste', range: area('C1'), cells: movedCells(clip), from: { sheet: 'xl/worksheets/sheet1.xml', r0: 0, c0: at }, moved: true, clears: true } as SheetOp))
    expect(await moved(4, await clip('E1', true))).toBe('locked')
    expect(await moved(1, cut)).toBe('taken')
    const xml = await (await o.save()).text('xl/worksheets/sheet1.xml')
    expect(xml).toMatch(/<c r="C1" s="2"><f>A1\*2<\/f><v>10<\/v><\/c>/)
    expect(xml).not.toMatch(/r="B1"[^>]*><f>/)
    // (still hidden where it is now)
    expect(await o.engine.call('xlsx.cell', [0, 0, 2] as never)).toMatchObject({ value: '', formula: undefined })
  })

  test('a range said to go past the last row goes to it, before and after rows are inserted or deleted', async () => {
    const o = await open(range('C2:C9999999'), ' insertRows="0" deleteRows="0"')
    expect(await types(o, 'C1', 'C2', 'C1048576')).toEqual(['C1 locked', 'C2 taken', 'C1048576 taken'])
    await o.engine.call('xlsx.undo', [])
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    expect(await types(o, 'C2', 'C3')).toEqual(['C2 locked', 'C3 taken'])
    const back = await open(range('C2:C9999999'), ' deleteRows="0"')
    await back.engine.call('xlsx.sheetOp', [0, { op: 'deleteRows', at: 0, n: 1 }] as never).catch(() => {})
    expect(await unlocked(back)).toHaveLength(1)
  })

  test('goes with rows and columns inserted and deleted, Undo and Redo, a duplicate, and in the saved file', async () => {
    const o = await open(range('C2:C4'), ' insertRows="0" insertColumns="0"')
    await op(o, { op: 'insertRows', at: 2, n: 1 })
    await op(o, { op: 'insertCols', at: 0, n: 1 })
    expect(await types(o, 'C2', 'D2', 'D5', 'D6')).toEqual(['C2 locked', 'D2 taken', 'D5 taken', 'D6 locked'])
    expect(await sqref(o)).toBe('D2:D5')
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }] as never)
    await o.load(1)
    expect(await unlocked(o, 1)).toEqual([{ r0: 1, r1: 4, cols: [[3, 3]] }])
    await op(o, { op: 'insertRows', at: 0, n: 1 })
    expect([await unlocked(o), await unlocked(o, 1)]).toEqual([[{ r0: 2, r1: 5, cols: [[3, 3]] }], [{ r0: 1, r1: 4, cols: [[3, 3]] }]])
    const back = await open(range('C2:C4'), ' insertRows="0"')
    await op(back, { op: 'insertRows', at: 1, n: 2 })
    await back.engine.call('xlsx.undo', [])
    expect(await types(back, 'C2', 'C5')).toEqual(['C2 taken', 'C5 locked'])
    const again = await openBook((await o.save()).blob)
    expect(await unlocked(again)).toEqual([{ r0: 2, r1: 5, cols: [[3, 3]] }])
  })

  test('a room: what is typed in it reaches the others, also after rows somebody inserted above', async () => {
    const hub = new CollabHub()
    const src = await make(range('C2:C4'), ' insertRows="0"')
    const people = await Promise.all(['Ann', 'Ben'].map(async (name) => {
      const client = await DocumentClient.open(src, { worker: false })
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } }) }
    }))
    const settled = async () => {
      for (let i = 0, still = 0; still < 5; i++) {
        if (i > 1000) throw new Error('the room did not settle')
        await new Promise((r) => setTimeout(r, 3))
        still = people.every((x) => x.collab.status === 'live' && x.collab.pending === 0) && people[0].collab.session.rev === people[1].collab.session.rev ? still + 1 : 0
      }
      const [a, b] = await Promise.all(people.map((p) => p.client.direct('collab.digest')))
      expect(a).toBe(b)
    }
    const [ann, ben] = people.map((p) => p.client)
    await settled()
    await Promise.all([ann.call('xlsx.sheetOp', 0, { op: 'insertRows', at: 0, n: 1 }), ben.call('xlsx.set', 0, [{ r: 3, c: 2, input: '77' }])])
    await settled()
    for (const c of [ann, ben]) expect((await c.call('xlsx.cell', 0, 4, 2))?.value).toBe('77')
    expect(await does(ben.call('xlsx.set', 0, [{ r: 4, c: 2, input: '78' }]))).toBe('taken')
    expect(await does(ben.call('xlsx.set', 0, [{ r: 1, c: 2, input: '78' }]))).toBe('locked')
    await settled()
    for (const p of people) p.collab.close()
  })

  test('random ranges and formats: every cell and block is refused as looked at cell by cell', async () => {
    const seen = new Set<string>()
    const tally = { taken: 0, locked: 0 }
    for (let seed = 1; seed <= 60; seed++) {
      const g = new Rng(seed)
      const block = (): Range => {
        const [r0, c0] = [g.int(9), g.int(7)]
        return { r0, c0, r1: Math.min(9, r0 + g.int(3)), c1: Math.min(7, c0 + g.int(3)) }
      }
      const styles = Array.from({ length: 6 }, () => Array.from({ length: 6 }, () => (g.chance(0.4) ? null : g.int(2))))
      let ranges = Array.from({ length: 1 + g.int(4) }, block)
      const name = (x: Range) => `${String.fromCharCode(65 + x.c0)}${x.r0 + 1}:${String.fromCharCode(65 + x.c1)}${x.r1 + 1}`
      const cut = g.int(ranges.length)
      const parts = [ranges.slice(0, cut), ranges.slice(cut)].filter((x) => x.length)
      const src = await make(parts.map((x) => range(x.map(name).join(' '))).join(''), ' insertRows="0"', rows(styles.map((row, r) => row.map((s, c) => (s === null ? null : { s, v: r * 10 + c })))))
      const o = await openBook(src)
      let first = 0
      if (g.chance(0.5)) {
        first = 1 + g.int(2)
        await op(o, { op: 'insertRows', at: 0, n: first })
        ranges = ranges.map((x) => ({ ...x, r0: x.r0 + first, r1: x.r1 + first }))
      }
      const free = (r: number, c: number) => styles[r - first]?.[c] === 1 || ranges.some((x) => r >= x.r0 && r <= x.r1 && c >= x.c0 && c <= x.c1)
      const list = await unlocked(o)
      for (let r = 0; r < 14; r++) for (let c = 0; c < 9; c++) expect([seed, r, c, list.some((x) => x.r0 <= r && r <= x.r1 && x.cols.some(([a, b]) => a <= c && c <= b))]).toEqual([seed, r, c, free(r, c)])
      for (let k = 0; k < 8; k++) {
        // (half of them inside a range)
        const y = g.pick(ranges)
        const [r0, c0] = [g.range(y.r0, y.r1), g.range(y.c0, y.c1)]
        const x = g.chance(0.5) ? block() : { r0, c0, r1: g.range(r0, y.r1), c1: g.range(c0, y.c1) }
        let all = true
        for (let r = x.r0; r <= x.r1; r++) for (let c = x.c0; c <= x.c1; c++) all &&= free(r, c)
        const got = await does(o.engine.call('xlsx.vet', [0, [{ op: 'clear', range: x }]] as never))
        expect([seed, x, got]).toEqual([seed, x, all ? 'taken' : 'locked'])
        tally[all ? 'taken' : 'locked']++
        seen.add(JSON.stringify([seed, x]))
      }
    }
    expect([seen.size > 400, tally.taken > 60, tally.locked > 80]).toEqual([true, true, true])
  })
})
