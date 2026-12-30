import { expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { carryCut, copiedBlock, pendingCut } from '../src/core/xlsx/clip'
import { DocumentClient } from '../src/core/worker/client'
import type { BlockOut, Range, XlsxClip } from '../src/core/xlsx/types'
import { Rng } from './collab-fuzz-lib'
import { book, openBook, rows, unzip, type Opened } from './xlsx-builder'
import { sales } from './xlsx-sales'

const NORTH = '<definedName name="Local" localSheetId="0">North!$B$2:$B$3</definedName><definedName name="Twice" localSheetId="0">LAMBDA(x,x*2)</definedName>'
const file = (names = '', tail = '') =>
  book({
    sheets: [
      { name: 'North', rows: rows([['', 'n', '', 'sum'], ['', 100], ['', 100]]), tail },
      { name: 'South', rows: rows([['', 'n', '', 'sum'], ['', 1], ['', 2]]) },
      { name: "It's far", rows: '' },
    ],
    names: NORTH + names,
  })
const at = (r: number, c: number, r1 = r, c1 = c): Range => ({ r0: r, c0: c, r1, c1 })

const formula = async (o: Opened, sheet: number) => ((await o.engine.call('xlsx.cell', [sheet, 1, 3])) as { formula?: string } | null)?.formula

/** what `input` in D2 of North says once it is copied (or cut) and pasted in D2 of another sheet: its formula and what it shows */
async function carried(o: Opened, input: string, { cut = false, from = 0, to = 1 } = {}) {
  await o.set(from, 'D2', input)
  const clip = (await o.engine.call('xlsx.copy', [from, at(1, 3)])) as XlsxClip
  await o.engine.call('xlsx.sheetOp', [to, { op: 'paste', range: at(1, 3), cells: clip.cells, from: { sheet: clip.sheet, r0: 1, c0: 3 }, ...(cut ? { moved: true, clears: true } : {}) }])
  return [await formula(o, to), await o.shown(to, 1, 3)]
}

test('a formula that uses a name of its own sheet goes on reading it from another sheet, copied or cut', async () => {
  const o = await openBook(await file())
  expect(await carried(o, '=SUM(Local)')).toEqual(['=SUM(North!Local)', '200'])
  expect(await carried(o, '=SUM(Local)', { cut: true })).toEqual(['=SUM(North!Local)', '200'])
  expect(await carried(o, '=sum( LOCAL )+B2')).toEqual(['=sum( North!LOCAL )+B2', '201'])
  expect(await carried(o, '=SUM(Local)+B2', { cut: true })).toEqual(['=SUM(North!Local)+North!B2', '300'])
  expect(await carried(o, '=Twice(4)')).toEqual(['=North!Twice(4)', '8'])
  // (a text is a text, and on its own sheet nothing is to be said)
  expect(await carried(o, '="Local"&COUNT(Local)')).toEqual(['="Local"&COUNT(North!Local)', 'Local2'])
  expect(await carried(o, '=SUM(Local)', { to: 0 })).toEqual(['=SUM(Local)', '200'])
  const z = await o.save()
  expect(await z.text('xl/worksheets/sheet2.xml')).toContain('<f>"Local"&amp;COUNT(North!Local)</f>')
  // (cut, then undone: it is back where it was, as it was)
  await carried(o, '=COUNT(Local)', { cut: true })
  await o.engine.call('xlsx.undo', [])
  expect([await formula(o, 0), await formula(o, 1)]).toEqual(['=COUNT(Local)', '="Local"&COUNT(North!Local)'])
})

test('a copied formula takes the name of the sheet it comes to, or of the workbook, where there is one; a cut one does not', async () => {
  for (const [names, sum] of [
    ['<definedName name="local" localSheetId="1">South!$B$2:$B$3</definedName>', '3'],
    ['<definedName name="Local">South!$B$3</definedName>', '2'],
  ]) {
    const o = await openBook(await file(names))
    expect(await carried(o, '=SUM(Local)')).toEqual(['=SUM(Local)', sum])
    expect(await carried(o, '=SUM(Local)', { cut: true })).toEqual(['=SUM(North!Local)', '200'])
    // (a name of the workbook is no name of a sheet)
    expect(await carried(o, '=SUM(Local)', { from: 1, to: 2, cut: true })).toEqual([sum === '3' ? '=SUM(South!Local)' : '=SUM(Local)', sum])
  }
})

test('a name that LET or LAMBDA gives in the formula is no name of the sheet', async () => {
  const o = await openBook(await file())
  for (const [typed, pasted, shown] of [
    ['=LET(Local,5,Local+1)', '=LET(Local,5,Local+1)', '6'],
    ['=LET(a,1,b,SUM(Local),a+b)', '=LET(a,1,b,SUM(North!Local),a+b)', '201'],
    ['=LAMBDA(Local,Local*3)(2)', '=LAMBDA(Local,Local*3)(2)', '6'],
    ['=SUM(MAP(Local,LAMBDA(twice,twice+1)))', '=SUM(MAP(North!Local,LAMBDA(twice,twice+1)))', '202'],
    ['=LET(Twice,LAMBDA(x,x*5),Twice(2))', '=LET(Twice,LAMBDA(x,x*5),Twice(2))', '10'],
  ]) expect(await carried(o, typed)).toEqual([pasted, shown])
})

test('only a name of the sheet can be called with the sheet before it', async () => {
  const o = await openBook(await file('<definedName name="Wide">LAMBDA(x,x*3)</definedName><definedName name="SUM" localSheetId="0">LAMBDA(x,x*2)</definedName>'))
  // (what Excel cannot read is a text, as typed: a formula it cannot read makes it repair the file)
  for (const typed of ['=North!B2(3)', '=North!SUM(1,2)', '=North!TRUE()', '=North!Nothing(3)', '=North!Local(3)', '=South!Twice(3)', '=South!Wide(3)', '=1+North!B2(3)', '=IF(1,North!SUM(1),2)']) {
    await o.set(1, 'D2', typed)
    expect([typed, await formula(o, 1), await o.shown(1, 1, 3)]).toEqual([typed, undefined, typed])
  }
  for (const [typed, shown] of [['=North!Twice(3)', '6'], ['=1+north!TWICE(B2)', '3'], ["=SUM(North!Twice({1,2}))", '6'], ['=North!Twice(North!Twice(3))', '12']]) {
    await o.set(1, 'D2', typed)
    expect([await formula(o, 1), await o.shown(1, 1, 3)]).toEqual([typed, shown])
  }
})

test('a name that is made of other names of its sheet gives the same from every sheet', async () => {
  const local = (name: string, text: string, sheet = 0) => `<definedName name="${name}" localSheetId="${sheet}">${text}</definedName>`
  const o = await openBook(await file(local('Pick', 'SUM(Local)') + local('Half', 'Pick/2') + local('Six', 'Twice(3)') + local('Steps', 'LAMBDA(n,IF(n&lt;2,1,n*Steps(n-1)))') + local('Hidden', 'LET(Local,5,Local)') + local('Local', 'South!$B$3', 1)))
  for (const [name, shown] of [['Pick', '200'], ['Half', '100'], ['Six', '6'], ['Steps(5)', '120'], ['Hidden', '5']]) {
    await o.set(0, 'D3', `=${name}`)
    await o.set(1, 'D3', `=North!${name}`)
    await o.set(2, 'D3', `=North!${name}`)
    expect([name, await o.shown(0, 2, 3), await o.shown(1, 2, 3), await o.shown(2, 2, 3)]).toEqual([name, shown, shown, shown])
  }
  // (and is computed again when a cell under it changes, or its sheet has another name)
  await o.set(1, 'D3', '=North!Half')
  await o.set(0, 'B2', '300')
  expect(await o.shown(1, 2, 3)).toBe('200')
  await o.engine.call('xlsx.bookOp', [{ op: 'rename', index: 0, name: 'Far north' }])
  await o.set(0, 'B2', '500')
  expect([((await o.engine.call('xlsx.cell', [1, 2, 3])) as { formula: string }).formula, await o.shown(1, 2, 3)]).toEqual(["='Far north'!Half", '300'])
})

test('a list that names a name of its sheet goes with cells cut to another sheet', async () => {
  const o = await openBook(await file('', '<dataValidations count="1"><dataValidation type="list" allowBlank="1" showErrorMessage="1" sqref="D2"><formula1>Local</formula1></dataValidation></dataValidations>'))
  await carried(o, 'x', { cut: true })
  expect(await (await o.save()).text('xl/worksheets/sheet2.xml')).toMatch(/sqref="D2"[^>]*><(?:\w+:)?formula1>North!Local</)
})

test('a table that goes with a cut: its column formula goes on using the name, in a new row too', async () => {
  const spec = sales()
  const own = (xml: unknown) => String(xml).replaceAll('*Sales[[#This Row],[Price]]', '*Rate')
  spec.sheets[0].rows = own(spec.sheets[0].rows)
  spec.parts!['xl/tables/table1.xml'] = own(spec.parts!['xl/tables/table1.xml'])
  const o = await openBook(await book({ ...spec, names: '<definedName name="Rate" localSheetId="0">2</definedName>' }))
  const clip = (await o.engine.call('xlsx.copy', [0, at(0, 0, 5, 3), true])) as XlsxClip
  await o.engine.call('xlsx.sheetOp', [1, { op: 'paste', range: at(9, 0, 14, 3), cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true }])
  await o.engine.call('xlsx.sheetOp', [1, { op: 'insertRows', at: 12, n: 1 }])
  await o.set(1, 'B13', '50')
  expect([await o.shown(1, 10, 3), await o.shown(1, 12, 3)]).toEqual(['4', '100'])
  expect(await (await o.save()).text('xl/tables/table1.xml')).toContain('<calculatedColumnFormula>Sales[[#This Row],[Qty]]*Data!Rate</calculatedColumnFormula>')
  for (let i = 0; i < 3; i++) await o.engine.call('xlsx.undo', [])
  expect(await o.shown(0, 1, 3)).toBe('4')
  expect(await (await o.save()).text('xl/tables/table1.xml')).toContain('<calculatedColumnFormula>Sales[[#This Row],[Qty]]*Rate</calculatedColumnFormula>')
})

test('a LAMBDA of the sheet, called with its sheet, fills a column of a table', async () => {
  const o = await openBook(await book({ ...sales(), names: '<definedName name="Twice" localSheetId="0">LAMBDA(x,x*2)</definedName>' }))
  await o.engine.call('xlsx.set', [0, [{ r: 0, c: 4, input: 'Double' }], { grow: true }])
  await o.engine.call('xlsx.set', [0, [{ r: 1, c: 4, input: '=Data!Twice(B2)' }], { grow: true }])
  expect(await Promise.all([1, 2, 5].map((r) => o.shown(0, r, 4)))).toEqual(['4', '6', '12'])
})

test('a conditional format that calls a LAMBDA of its sheet goes on applying when its cells are cut to another sheet', async () => {
  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
  const o = await openBook(
    await book({
      sheets: [
        { name: 'North', rows: rows([[30, 70]]), tail: '<conditionalFormatting sqref="A1:B1"><cfRule type="expression" priority="1" dxfId="0"><formula>Twice(A1)&gt;100</formula></cfRule></conditionalFormatting>' },
        { name: 'South', rows: '' },
      ],
      names: '<definedName name="Twice" localSheetId="0">LAMBDA(x,x*2)</definedName>',
      styles: `<styleSheet xmlns="${NS}"><fonts count="1"><font/></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>`,
    }),
  )
  const filled = async (sheet: number) => ((await o.engine.call('xlsx.block', [sheet, 0, 5, true])) as BlockOut).rows.flatMap((r) => (r.cf ?? []).filter((x) => x[2].css?.background).map((x) => [r.r, x[0], x[1]]))
  expect(await filled(0)).toEqual([[0, 1, 1]])
  const clip = (await o.engine.call('xlsx.copy', [0, at(0, 0, 0, 1), true])) as XlsxClip
  await o.engine.call('xlsx.sheetOp', [1, { op: 'paste', range: at(2, 0, 2, 1), cells: clip.cells, size: clip.size, from: { sheet: clip.sheet, r0: 0, c0: 0 }, moved: true, clears: true }])
  expect(await filled(1)).toEqual([[2, 1, 1]])
})

test('two people cut the cell at once, to two other sheets: both read the name of the sheet it was on', async () => {
  const src = await file()
  const hub = new CollabHub()
  const people = await Promise.all(['Ann', 'Ben'].map(async (name) => {
    const client = await DocumentClient.open(src, { worker: false })
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } }) }
  }))
  const settle = async () => {
    for (let i = 0, still = 0; still < 6; i++) {
      if (i > 2000) throw new Error('not settled')
      await new Promise((r) => setTimeout(r, 2))
      still = people.every((p) => p.collab.status === 'live' && p.collab.pending === 0) && people[0].collab.session.rev === people[1].collab.session.rev ? still + 1 : 0
    }
  }
  await settle()
  await people[0].client.call('xlsx.set', 0, [{ r: 1, c: 3, input: '=SUM(Local)+B2' }])
  await settle()
  await Promise.all(people.map(async ({ client }, i) => {
    const clip = await client.call('xlsx.copy', 0, at(1, 3))
    await client.call('xlsx.sheetOp', i + 1, { op: 'paste', range: at(3, 5), cells: clip.cells, from: { sheet: clip.sheet, r0: 1, c0: 3 }, moved: true, clears: true })
  }))
  await settle()
  for (const { client, collab } of people) {
    for (const sheet of [1, 2]) expect(await client.call('xlsx.cell', sheet, 3, 5)).toMatchObject({ formula: '=SUM(North!Local)+North!B2', value: '300' })
    collab.close()
  }
})

test('cells whose first sheet is deleted take no name of the next sheet that has its file name', async () => {
  for (const cut of [false, true]) {
    const o = await openBook(await file('<definedName name="Local" localSheetId="1">South!$B$2:$B$3</definedName>'))
    await o.set(0, 'D2', '=SUM(Local)')
    const clip = (await o.engine.call('xlsx.copy', [0, at(1, 3)])) as XlsxClip
    const [north, south] = [clip.sheet, ((await o.engine.call('xlsx.copy', [1, at(1, 3)])) as XlsxClip).sheet]
    const nameOf = (path: string) => (path === north ? 'North' : 'South')
    let c = cut ? pendingCut(clip.cells, north, 'North', 1, 3) : copiedBlock({ ...clip, sheet: north, range: at(1, 3), rows: [1] }, 'North')
    // (moved to South by somebody else, then North is deleted and South duplicated: the duplicate is sheet1.xml)
    c = carryCut(c, { kind: 'move', from: north, to: south, range: at(1, 3), dr: 3, dc: 0 }, nameOf)
    expect(c.names).toBe(north)
    c = carryCut(c, { kind: 'drop', sheet: north, order: ['North', 'South', "It's far"] }, nameOf)
    await o.engine.call('xlsx.bookOp', [{ op: 'delete', index: 0 }])
    await o.engine.call('xlsx.bookOp', [{ op: 'duplicate', index: 0 }])
    expect(((await o.engine.call('xlsx.copy', [1, at(1, 3)])) as XlsxClip).sheet).toBe(north)
    await o.engine.call('xlsx.sheetOp', [2, { op: 'paste', range: at(1, 3), cells: c.cells, from: { sheet: c.sheet, names: c.names, r0: 4, c0: 3 } }])
    expect([await formula(o, 2), await o.shown(2, 1, 3)]).toEqual(['=SUM(Local)', '#NAME?'])
  }
})

const ROUNDS = Number(process.env.OE_ROUNDS ?? 6)
test('random rooms: formulas with names copied, cut, undone while sheets are renamed end alike in every copy', async () => {
  let ran = 0
  let carried = 0
  for (let seed = 1; seed <= ROUNDS; seed++) {
    const g = new Rng(seed * 7919)
    const src = await file(g.chance(0.5) ? '<definedName name="Local" localSheetId="2">North!$B$2</definedName>' : '')
    const hub = new CollabHub()
    const people = await Promise.all(['Ann', 'Ben', 'Cem'].map(async (name) => {
      const client = await DocumentClient.open(src, { worker: false })
      return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => g.int(4)), room: 'r', user: { name } }) }
    }))
    const settle = async () => {
      for (let i = 0, still = 0; still < 4; i++) {
        if (i > 4000) throw new Error('not settled')
        await new Promise((r) => setTimeout(r, 2))
        still = people.every((p) => p.collab.status === 'live' && p.collab.pending === 0) && new Set(people.map((p) => p.collab.session.rev)).size === 1 ? still + 1 : 0
      }
    }
    await settle()
    await people[0].client.call('xlsx.set', 0, ['=SUM(Local)', '=Twice(3)', '=LET(a,2,a)+COUNT(Local)'].map((input, r) => ({ r, c: 3, input })))
    await settle()
    for (let k = 0; k < 5; k++) {
      await Promise.all(people.map(async ({ client: c }) => {
        const [a, b, w] = [g.int(3), g.int(3), g.next()]
        const [p, q] = [at(g.int(3), 3), at(g.int(3), 3)]
        const input = g.pick(['=SUM(Local)', '=Twice(3)', '=LET(a,2,a)+COUNT(Local)', '7'])
        const [cut, name, i] = [g.chance(0.4), g.pick(['Hills', 'Far off', 'North']), g.int(4)]
        try {
          // (the names are those of the first sheet: only there a formula is typed with them)
          if (w < 0.35) await c.call('xlsx.set', 0, [{ r: p.r0, c: 3, input }])
          else if (w < 0.7) {
            const clip = await c.call('xlsx.copy', a, p)
            await c.call('xlsx.sheetOp', b, { op: 'paste', range: q, cells: clip.cells, from: { sheet: clip.sheet, r0: p.r0, c0: 3 }, ...(cut ? { moved: true, clears: true } : {}) })
          } else if (w < 0.78) await c.call('xlsx.bookOp', { op: 'rename', index: a, name })
          else if (w < 0.84) await c.call('xlsx.sheetOp', a, { op: 'insertRows', at: i, n: 1 })
          else if (w < 0.94) await c.call('xlsx.undo')
          else await c.call('xlsx.redo')
        } catch (e) {
          // (a name of a sheet that is taken)
          if (!/already|name/i.test(String(e))) throw e
        }
      }))
      if (g.chance(0.5)) await settle()
    }
    await settle()
    const digests = await Promise.all(people.map((p) => p.client.direct('collab.digest')))
    expect([seed, new Set(digests).size]).toEqual([seed, 1])
    const z = await unzip((await people[0].client.call('save')) as Blob)
    const saved = await Promise.all([1, 2, 3].map((n) => z.text(`xl/worksheets/sheet${n}.xml`)))
    expect([seed, saved.join('').match(/<f>[^<]*<\/f><v>#[^<]*/g)]).toEqual([seed, null])
    carried += saved.slice(1).join('').match(/<f>[^<]*(?:Local|Twice)[^<]*<\/f>/g)?.length ?? 0
    for (const p of people) p.collab.close()
    ran++
  }
  expect(ran).toBeGreaterThan(0)
  expect(carried).toBeGreaterThan(0)
}, 60000)

test('a list, a conditional format and the Name box read a name that is called with its sheet before it', async () => {
  const names = '<definedName name="Pick" localSheetId="0">LAMBDA(n,North!$B$2:$B$3)</definedName>'
  const rule = (type: string, inner: string) => `<conditionalFormatting sqref="D2"><cfRule type="${type}" priority="1"${type === 'expression' ? ' dxfId="0"' : ''}>${inner}</cfRule></conditionalFormatting>`
  const list = '<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="D2"><formula1>Pick(1)</formula1></dataValidation></dataValidations>'
  const bar = '<dataBar><cfvo type="num" val="0"/><cfvo type="formula" val="Twice(100)"/><color rgb="FF0000FF"/></dataBar>'
  const styles =
    '<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills><borders count="1"><border/></borders><cellXfs count="1"><xf/></cellXfs><dxfs count="1"><dxf><font><b/></font></dxf></dxfs></styleSheet>'
  for (const [cond, look] of [[rule('expression', '<formula>Twice(D2)=200</formula>'), 'css'], [rule('dataBar', bar), 'bar']]) {
    const o = await openBook(
      await book({
        styles,
        sheets: [
          { name: 'North', rows: rows([['', 'n'], ['', 100], ['', 150]]), tail: cond + list },
          { name: 'South', rows: rows([['', 'n'], ['', 1], ['', 2]]) },
        ],
        names: NORTH + names,
      }),
    )
    await carried(o, '100', { cut: true })
    expect(((await o.engine.call('xlsx.listValues', [1, 1, 3])) as { values: unknown[] }).values).toEqual(['100', '150'])
    const b = (await o.engine.call('xlsx.block', [1, 1, 2, true])) as { rows: { cf?: [number, number, object][] }[] }
    expect(b.rows[0].cf?.flatMap(([, , l]) => Object.keys(l))).toContain(look)
    expect(await o.engine.call('xlsx.placeOf', [1, 'North!Pick(1)', { r: 0, c: 0 }])).toMatchObject({ sheet: 0, r0: 1, c0: 1, r1: 2, c1: 1 })
  }
})

test("a table's column filled with a formula that calls a name of another sheet, a link and a date such a name makes", async () => {
  const o = await openBook(await book({ ...sales(), names: '<definedName name="Twice" localSheetId="1">LAMBDA(x,x*2)</definedName>' }))
  const other = sales().sheets[1].name
  await o.engine.call('xlsx.set', [0, [{ r: 0, c: 4, input: 'New' }], { grow: true }])
  await o.engine.call('xlsx.set', [0, [{ r: 1, c: 4, input: `=${other}!Twice([@Qty])` }], { grow: true }])
  expect([await o.shown(0, 1, 4), await o.shown(0, 3, 4)]).toEqual(['4', '8'])
  await o.set(0, 'G1', `=HYPERLINK("#A"&${other}!Twice(2),"go")`)
  expect(await o.engine.call('xlsx.cell', [0, 0, 6])).toMatchObject({ links: [{ from: 'formula', location: 'A4' }] })
  // (a date and some days is shown as a date)
  await o.set(0, 'H1', '12/25/2026')
  await o.set(0, 'H2', `=H1+${other}!Twice(3)`)
  expect(await o.shown(0, 1, 7)).toBe('12/31/2026')
})
