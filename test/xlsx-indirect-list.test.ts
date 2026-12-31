/** INDIRECT of a list of texts inside the functions that count or add up cells: SUM(SUMIF(INDIRECT({"Jan","Feb"}&"!B:B"),">0")) (#1530) */
import { describe, expect, test } from 'bun:test'
import { startCollab, type Collab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { at, book, openBook, rows, unzip, type Opened } from './xlsx-builder'

const names = '<definedName name="Months">{"Jan","Feb","Mar"}</definedName><definedName name="Listed">Sum!$A$1:$A$3</definedName>'
const inFile = (f: string) => f.replace(/\bRANK\./g, '_xlfn.RANK.')
const month = (k: number) => [['Pen', 10 * k], ['Ink', 20 * k], ['Pen', 30 * k]] as [string, number][]
/** the sheets Sum (the names of the others in A1:A3, `formulas` from C1 down), Jan (60 in all), Feb (6) and Mar (600) */
const year = (formulas: string[] = []) =>
  book({
    names,
    sheets: [
      { name: 'Sum', rows: rows(['Jan', 'Feb', 'Mar'].concat(Array(Math.max(0, formulas.length - 3)).fill('')).map((n, i) => [n, null, formulas[i] === undefined ? null : { f: inFile(formulas[i]) }])) },
      { name: 'Jan', rows: rows(month(1)) },
      { name: 'Feb', rows: rows(month(0.1)) },
      { name: 'Mar', rows: rows(month(10)) },
    ],
  })
const shown = (o: Opened, n: number, col: number) => Promise.all(Array.from({ length: n }, (_, i) => o.shown(0, i, col)))
/** opens a file whose formulas have no results yet, once they are computed */
const computed = async (blob: Blob) => {
  const o = await openBook(blob)
  while (!o.events.some((e) => e.event === 'xlsx:progress' && e.data.recalc)) await Bun.sleep(5)
  return o
}

/** what each gives, in a file without the array mark as when it is typed */
const same: [formula: string, value: string][] = [
  ['SUM(SUMIF(INDIRECT({"Jan","Feb","Mar"}&"!B:B"),">0"))', '666'],
  ['MAX(SUMIF(INDIRECT({"Jan","Mar"}&"!B:B"),">0"))', '600'],
  ['SUM(COUNTIF(INDIRECT({"Jan","Feb"}&"!A1:A3"),"Pen"))', '4'],
  ['SUM(SUBTOTAL(9,INDIRECT({"Jan!B1","Jan!B2","Jan!B3"})))', '60'],
  ['AVERAGE(SUMIF(INDIRECT({"Jan";"Feb"}&"!B:B"),">0"))', '33'],
  ['SUM(SUMIFS(INDIRECT({"Jan","Feb"}&"!B1:B3"),INDIRECT({"Jan","Feb"}&"!A1:A3"),"Pen"))', '44'],
  ['SUM(COUNTIFS(INDIRECT({"Jan","Feb"}&"!A:A"),{"Pen";"Ink"}))', '6'],
  ['SUM(SUMIF(INDIRECT(Months&"!B:B"),">0"))', '666'],
  // a name in the list that is no sheet: its error, which IFERROR catches for that one alone
  ['SUM(SUMIF(INDIRECT({"Jan","Nope"}&"!B:B"),">0"))', '#REF!'],
  // as before: SUMPRODUCT, a list of one, and the first of the list in SUM and RANK
  ['SUMPRODUCT(SUMIF(INDIRECT({"Jan","Feb","Mar"}&"!B:B"),">0"))', '666'],
  ['SUMPRODUCT(SUMIF(INDIRECT(Sum!A1:A3&"!B:B"),">0"))', '666'],
  ['SUM(SUMIF(INDIRECT({"Mar"}&"!B:B"),">0"))', '600'],
  ['SUM(INDIRECT({"Jan!B1","Jan!B2"}))', '10'],
  ['SUM(RANK(20,INDIRECT({"Jan","Feb"}&"!B1:B3"),1))', '2'],
  ['SUM(RANK.EQ(20,INDIRECT({"Jan","Feb"}&"!B1:B3")))', '2'],
  ['SUM(RANK.AVG(20,INDIRECT({"Jan","Feb"}&"!B1:B3")))', '2'],
  ['SUM(INDIRECT("Jan!B:B"))', '60'],
]

describe('INDIRECT of a list, inside the functions that count or add up cells', () => {
  test('a formula of a file is computed once for each text of the list', async () => {
    const o = await computed(await year(same.map(([f]) => f)))
    expect(await shown(o, same.length, 2)).toEqual(same.map(([, v]) => v))
    await o.load(3)
    await o.set(3, 'B1', '1100')
    expect(await shown(o, 2, 2)).toEqual(['1666', '1600'])
    await o.engine.call('xlsx.undo', [])
    expect(await shown(o, 2, 2)).toEqual(['666', '600'])
  })

  test('typed it gives the same, and one result needs no array mark in the file', async () => {
    const o = await openBook(await year())
    for (const [i, [f]] of same.entries()) await o.set(0, `C${i + 1}`, `=${f}`)
    expect(await shown(o, same.length, 2)).toEqual(same.map(([, v]) => v))
    const saved = await o.save()
    expect(await saved.text('xl/worksheets/sheet1.xml')).not.toContain(' cm="')
    const again = await openBook(saved.blob)
    expect(await shown(again, same.length, 2)).toEqual(same.map(([, v]) => v))
  })

  test('typed with names from cells, or caught one by one, it is an array formula; alone it fills a cell for each', async () => {
    const o = await openBook(await year())
    await o.set(0, 'C1', '=SUM(SUMIF(INDIRECT(A1:A3&"!B:B"),">0"))')
    await o.set(0, 'C2', '=SUM(SUMIF(INDIRECT(Listed&"!B:B"),">0"))')
    await o.set(0, 'C3', '=SUM(IFERROR(SUMIF(INDIRECT({"Jan","Nope"}&"!B:B"),">0"),1000))')
    await o.set(0, 'E1', '=SUMIF(INDIRECT({"Jan";"Feb";"Mar"}&"!B:B"),">0")')
    // (the addresses themselves in cells)
    await o.set(0, 'G1', 'Jan!B1')
    await o.set(0, 'G2', 'Mar!B2')
    await o.set(0, 'C4', '=SUM(COUNTIF(INDIRECT(G1:G2),">0"))')
    expect(await shown(o, 4, 2)).toEqual(['666', '666', '1060', '2'])
    expect(await shown(o, 3, 4)).toEqual(['60', '6', '600'])
  })

  test('in a file, what the older language takes one value of stays one: a range, the numbers ROW gives', async () => {
    const o = await computed(await year(['SUM(SUMIF(INDIRECT(A1:A3&"!B:B"),">0"))', 'SUM(SUMIF(INDIRECT(A1:A3&"!B:B"),">0"))', 'SUM(SUMIF(INDIRECT("Jan!B"&ROW(A1:A3)),">0"))']))
    expect(await shown(o, 3, 2)).toEqual(['60', '6', '10'])
  })

  test('lists made up at random give the total of the sheets named', async () => {
    const total: Record<string, number> = { Jan: 60, Feb: 6, Mar: 600 }
    let seed = 7
    const next = (n: number) => {
      seed = (seed + 0x6d2b79f5) | 0
      let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
      t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
      return ((t ^ (t >>> 14)) >>> 0) % n
    }
    const made = new Map<string, string>()
    while (made.size < 60) {
      const list = Array.from({ length: 1 + next(6) }, () => ['Jan', 'Feb', 'Mar'][next(3)])
      const sums = list.map((n) => total[n])
      const texts = `{${list.map((n) => `"${n}"`).join(',;'[next(2)])}}`
      const [fn, want] = [['SUM', sums.reduce((a, b) => a + b, 0)], ['MAX', Math.max(...sums)], ['MIN', Math.min(...sums)], ['COUNT', sums.length]][next(4)] as [string, number]
      const inner = ['SUMIF(INDIRECT(?),">0")', 'SUBTOTAL(9,INDIRECT(?))', 'SUMIFS(INDIRECT(?),INDIRECT(?),">0")'][next(3)]
      made.set(`${fn}(${inner.replaceAll('?', `${texts}&"!B1:B3"`)})`, String(want))
    }
    const o = await computed(await year([...made.keys()]))
    expect(await shown(o, made.size, 2)).toEqual([...made.values()])
  })

  test('in a room every copy has the total, and follows an edit of any of the sheets', async () => {
    const file = await year()
    const hub = new CollabHub()
    const copies: { client: DocumentClient; collab: Collab }[] = []
    for (const name of ['a', 'b']) {
      const client = await DocumentClient.open(file, { worker: false })
      const collab = startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } })
      while (collab.status !== 'live') await Bun.sleep(5)
      copies.push({ client, collab })
    }
    const settle = async (rev: number) => {
      while (copies.some((c) => c.collab.pending > 0 || c.collab.session.rev < rev)) await Bun.sleep(5)
      await Promise.all(copies.map((c) => c.collab.session.idle()))
    }
    const totals = () => Promise.all(copies.map(async (c) => /<c r="C1"[^>]*>.*?<v>([^<]*)<\/v>/.exec(await (await unzip(await c.client.call('save'))).text('xl/worksheets/sheet1.xml'))?.[1]))
    const [a, b] = copies.map((c) => c.client)
    await a.call('xlsx.set', 0, [{ ...at('C1'), input: '=SUM(SUMIF(INDIRECT({"Jan","Feb","Mar"}&"!B:B"),">0"))' }])
    await settle(1)
    expect(await totals()).toEqual(['666', '666'])
    await b.call('xlsx.set', 2, [{ ...at('B1'), input: '101' }])
    await settle(2)
    expect(await totals()).toEqual(['766', '766'])
    await b.call('xlsx.undo')
    await settle(3)
    expect(await totals()).toEqual(['666', '666'])
    const digests = await Promise.all(copies.map((c) => c.client.direct('collab.digest')))
    expect(digests[1]).toEqual(digests[0])
    expect(copies.map((c) => c.collab.status)).toEqual(['live', 'live'])
    copies.forEach((c) => c.client.destroy())
  })
})
