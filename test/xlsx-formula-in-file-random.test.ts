/**
 * Random formulas of the kinds a file writes in another way than a person does: tables named alone and with odd column
 * names, functions as arguments, parameters named like either, odd sheet names, unions, intersections and errors.
 * The generator says of each what the bar shows and what the file holds, by its own rules; the workbook opened again
 * has to be the same one, and compute the same. (#1526, #1528, #1529, #1575, #1591, #1592)
 *
 * ROUNDS=400 SEED=7 bun test ./test/xlsx-formula-in-file-random.test.ts
 */
import { describe, expect, test } from 'bun:test'
import { book, openBook, rows, type CellSpec } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const esc = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/"/g, '&quot;')

// the columns of the second table, as they are called and as a formula writes them
const ODD: [string, string][] = [['Qty', 'Qty'], ['a]b', "a']b"], ['Net #', "Net '#"], ["it's", "it''s"], ['Two words', 'Two words'], ['C[x]', "C'[x']"], ['R1C1', 'R1C1'], ['Sum', 'Sum']]
const SHEETS: [string, string][] = [['Data', 'Data'], ['Q1', "'Q1'"], ['My Sheet', "'My Sheet'"], ['TRUE', "'TRUE'"], ['2026', "'2026'"], ['Q4', "'Q4'"], ["Bob's", "'Bob''s'"]]
const num = (r: number, c: number) => (r * 7 + c * 3) % 11 + 1

const table = (id: number, name: string, ref: string, cols: string[]) =>
  `<table xmlns="${NS}" id="${id}" name="${name}" displayName="${name}" ref="${ref}"><autoFilter ref="${ref}"/><tableColumns count="${cols.length}">${cols.map((c, i) => `<tableColumn id="${i + 1}" name="${esc(c)}"/>`).join('')}</tableColumns></table>`

function workbook() {
  const stock: (CellSpec | null)[][] = [['Item', 'Qty', 'Price'], [1, 10, 2], [2, 20, 3], [3, 30, 9]]
  const odd: (CellSpec | null)[][] = [ODD.map(([n]) => n), ...[1, 2, 3].map((r) => ODD.map((_, c) => num(r, c)))]
  const cells = (s: number) => Array.from({ length: 6 }, (_, r) => Array.from({ length: 4 }, (_, c) => num(r + s, c)))
  const part = (n: number) => `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/table" Target="../tables/table${n}.xml"/></Relationships>`
  const tail = '<tableParts count="1"><tablePart r:id="rId1"/></tableParts>'
  return book({
    sheets: [{ name: 'Data', rows: rows(stock), tail }, { name: 'Q1', rows: rows(odd), tail }, ...SHEETS.slice(2).map(([name], i) => ({ name: esc(name), rows: rows(cells(i)) }))],
    names: '<definedName name="Costs">Data!$B$2:$B$4</definedName><definedName name="Twice">_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)</definedName>',
    types: [1, 2].map((n) => `<Override PartName="/xl/tables/table${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>`).join(''),
    parts: {
      'xl/worksheets/_rels/sheet1.xml.rels': part(1),
      'xl/worksheets/_rels/sheet2.xml.rels': part(2),
      'xl/tables/table1.xml': table(1, 'Stock', 'A1:C4', ['Item', 'Qty', 'Price']),
      'xl/tables/table2.xml': table(2, 'Odd', 'A1:H4', ODD.map(([n]) => n)),
    },
  })
}

/** a formula as typed, as the bar shows it, and as the file holds it */
type F = [typed: string, bar: string, file: string]

const PARAMS = ['x', 'Stock', 'SUM', 'max', 'Odd', 'qty_', 'Costs']
/** the ones among them that are the name of something else too */
const HIDES = new Set(['Stock', 'SUM', 'max', 'Odd', 'Costs'])
const ROWWISE = ['SUM', 'MAX', 'MIN', 'AVERAGE', 'COUNT', 'PRODUCT']

function generator(random: () => number) {
  const int = (n: number) => Math.floor(random() * n)
  const pick = <T>(a: readonly T[]): T => a[int(a.length)]
  const cat = (...parts: (F | string)[]): F => [0, 1, 2].map((i) => parts.map((p) => (typeof p === 'string' ? p : p[i])).join('')) as F
  const same = (s: string): F => [s, s, s]
  const has = (scope: string[], name: string) => scope.some((p) => p.toLowerCase() === name.toLowerCase())
  /** the names LET and LAMBDA may give in the formula being made: whatever else has one of them is hidden all over it */
  let params: string[] = []
  let given = new Set<string>()

  /** a table, alone or with a column */
  const tableRef = (): F => {
    const name = pick(['Stock', 'Odd'])
    const written = name === 'Odd' ? ODD.map(([, w]) => w) : ['Item', 'Qty', 'Price']
    switch (int(7)) {
      case 0:
        return same(`${name}[${pick(written)}]`)
      case 1: {
        const col = pick(written)
        // (a name with a space or a sign keeps its brackets in every way of writing it)
        const bare = /^\w+$/.test(col) ? pick([col, `[${col}]`]) : `[${col}]`
        const out = `${name}[[#All],[${col}]]`
        return [`${name}[[#All],${bare}]`, out, out]
      }
      case 2:
        return same(`${name}[[${written[0]}]:[${pick(written.slice(1))}]]`)
      case 3:
        return same(`${name}[${pick(['#All', '#Data', '#Headers'])}]`)
      case 4: {
        const col = pick(written)
        return [`[0]!${name}[${col}]`, `${name}[${col}]`, `${name}[${col}]`]
      }
      default:
        // a parameter of that name is nearer: only the brackets name the table there
        if (has(params, name)) return same(`${name}[]`)
        return [pick([name, `${name}[]`]), name, `${name}[]`]
    }
  }
  const sheetRef = (cells: string): F => {
    const [name, quoted] = pick(SHEETS)
    // (one like a cell may stay without: it reads as it is typed)
    const loose = /^[A-Za-z]\w*$|^\d+$/.test(name) ? pick([name, quoted]) : quoted
    const out = /^Q\d$/.test(name) && loose === name ? name : name === 'Data' ? loose : quoted
    return cat([loose, out, out], `!${cells}`)
  }
  const range = (): F => {
    switch (int(9)) {
      case 0:
        return same(pick(['A2:C4', '$B$2:$B$4', 'B2', 'B:B', '2:3']))
      case 1:
        return sheetRef(pick(['A1:B3', 'C2', '$A$1:$D$4']))
      case 2:
        return [pick(['Q1:Q4', "'Q1:Q4'"]), "'Q1:Q4'", "'Q1:Q4'"].map((s) => s + '!B2') as F
      case 3:
        return has(params, 'Costs') ? same('B2:B4') : same(pick(['Costs', '[0]!Costs']))
      case 4:
        return cat('(', same('A2:C4'), pick([',', ' ']), pick([same('B:B'), same('Stock[Qty]')]), ')')
      default:
        return tableRef()
    }
  }
  const lambda = (scope: string[], names: string[], depth: number): F => {
    for (const n of names) given.add(n)
    const body = value([...scope, ...names], depth - 1)
    return cat([`LAMBDA(${names.join(',')},`, `LAMBDA(${names.join(',')},`, `_xlfn.LAMBDA(${names.map((n) => `_xlpm.${n}`).join(',')},`], body, ')')
  }
  const fresh = (scope: string[]) => pick(params.filter((p) => !has(scope, p)))
  const param = (name: string): F => [name, name, `_xlpm.${name}`]
  /** a function handed over by its name */
  const eta = (): F => {
    const name = pick(ROWWISE)
    if (has(params, name)) return same(`_xleta.${name}`)
    return [pick([name, name.toLowerCase(), `_xleta.${name}`]), name, `_xleta.${name}`]
  }
  /** a call of a function by its name: none where a parameter is called so */
  const total = () => pick(ROWWISE.filter((n) => !has(params, n)))
  function value(scope: string[], depth: number): F {
    if (depth <= 0) return scope.length && int(2) ? param(pick(scope)) : pick([same(String(int(50))), same('B2'), same('1.5'), sheetRef('A1')])
    const next = () => value(scope, depth - 1)
    const spare = params.length - scope.length
    switch (int(13)) {
      case 0:
        return cat(next(), pick(['+', '-', '*', '&', '>', '=']), next())
      case 1:
      case 2:
        return cat(`${total()}(`, range(), ')')
      case 3:
        return cat('ROWS(', tableRef(), ')')
      case 4:
        return cat('IFERROR(INDEX(', tableRef(), `,${int(3) + 1},1),`, next(), ')')
      case 5: {
        if (!spare) return next()
        const name = fresh(scope)
        given.add(name)
        const [is, body] = [next(), value([...scope, name], depth - 1)]
        return cat([`LET(${name},`, `LET(${name},`, `_xlfn.LET(_xlpm.${name},`], is, ',', body, ')')
      }
      case 6:
        if (!spare) return next()
        return cat(lambda(scope, [fresh(scope)], depth), '(', next(), ')')
      case 7: {
        const by = pick(['BYROW', 'BYCOL'])
        // (of a whole column a row for each the sheet has: more of them once all the formulas are there)
        const cells = tableRef()
        return cat(`${total()}(`, [by, by, `_xlfn.${by}`], '(', cells, ',', eta(), '))')
      }
      case 8: {
        const [a, b] = params.filter((p) => !has(scope, p))
        return cat(['REDUCE', 'REDUCE', '_xlfn.REDUCE'], '(0,B2:B4,', spare < 2 || int(2) ? eta() : lambda(scope, [a, b], depth), ')')
      }
      case 9:
        return cat('IFERROR(', pick(['#N/A', '#REF!', '#DIV/0!', '#VALUE!', '#NAME?', '#NUM!', '#NULL!']), ',', next(), ')')
      case 10:
        return cat(`IFERROR(${total()}(`, pick([cat(range(), ' #REF!'), same('#REF! C:C')]), '),', next(), ')')
      case 11:
        return cat('IF(', next(), '>3,', next(), ',', next(), ')')
      default:
        return has(params, 'Twice') ? next() : cat('Twice(', next(), ')')
    }
  }
  return (): F => {
    // (made again where one of its names is not given after all: that one hides nothing)
    for (;;) {
      params = [...PARAMS].sort(() => random() - 0.5).slice(0, 2 + int(4))
      given = new Set()
      const made = value([], 1 + int(4))
      if (params.every((p) => given.has(p) || !HIDES.has(p))) return cat('=', made)
    }
  }
}

const seeded = (seed: number) => () => {
  seed = (seed + 0x6d2b79f5) | 0
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) / 4294967296
}
const ROUNDS = Number(process.env.ROUNDS ?? 6)
const SEED = Number(process.env.SEED ?? 1)
const EACH = 40

describe('random formulas come back from the file as they were typed', () => {
  test(`${ROUNDS * EACH} of them`, async () => {
    const src = await workbook()
    const plain = (s: string) => s.replace(/&gt;/g, '>').replace(/&lt;/g, '<').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&')
    for (let round = 0; round < ROUNDS; round++) {
      const make = generator(seeded(SEED * 1000 + round))
      const all = Array.from({ length: EACH }, make)
      const o = await openBook(src)
      // (below and beside the tables, far enough apart for what fills more than its cell)
      const place = (i: number) => ({ r: 9 + 6 * i, c: 9 })
      for (const [i, [typed]] of all.entries()) await o.engine.call('xlsx.set', [0, [{ ...place(i), input: typed }], { validate: true }]).catch((e: Error) => { throw new Error(`${typed} (round ${round}): ${e.message}`) })
      const read = async (w: typeof o) => Promise.all(all.map(async ([typed], i) => ({ typed, bar: await w.formula(0, place(i).r, place(i).c), shows: await w.shown(0, place(i).r, place(i).c) })))
      const before = await read(o)
      expect(before.map((x) => ({ typed: x.typed, bar: x.bar }))).toEqual(all.map(([typed, bar]) => ({ typed, bar })))
      const file = async (w: typeof o) => {
        const zip = await w.save()
        const xml = await zip.text('xl/worksheets/sheet1.xml')
        return { zip, f: all.map(([typed], i) => ({ typed, f: plain(new RegExp(`<c r="J${place(i).r + 1}"[^>]*><f[^>]*>([^<]*)</f>`).exec(xml)?.[1] ?? '') })) }
      }
      const first = await file(o)
      expect(first.f).toEqual(all.map(([typed, , f]) => ({ typed, f: f.slice(1) })))
      const again = await openBook(first.zip.blob)
      expect(await again.engine.call('collab.digest', [])).toBe(await o.engine.call('collab.digest', []))
      // (computed there, not read from the file)
      await again.set(0, 'B2', '11')
      await again.set(0, 'B2', '10')
      expect(await read(again)).toEqual(before)
      expect((await file(again)).f).toEqual(first.f)
    }
  }, 600_000)
})
