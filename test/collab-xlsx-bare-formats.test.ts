/** Undo of a format in a room, in a file whose formats leave out the numbers of their font, fill and border (0) */
import { expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { book, rows } from './xlsx-builder'

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const STYLES =
  `<styleSheet xmlns="${NS}"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.000"/></numFmts><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
  '<fills count="1"><fill/></fills><borders count="1"><border/></borders><cellXfs count="2"><xf/><xf numFmtId="164" applyNumberFormat="1"/></cellXfs></styleSheet>'

for (const precise of [true, false]) {
  test(`the number format before comes back${precise ? '' : ', and with it the digits it had shown'}`, async () => {
    const src = await book({ styles: STYLES, calcPr: precise ? undefined : '<calcPr fullPrecision="0"/>', sheets: [{ name: 'S', rows: rows([[{ v: 1.234, s: 1 }, 2]]) }] })
    const hub = new CollabHub()
    const at = { r0: 0, c0: 0, r1: 0, c1: 0 }
    const copies = await Promise.all(
      ['A', 'B'].map(async (name) => {
        const client = await DocumentClient.open(src, { worker: false })
        await client.call('xlsx.load', 0)
        return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'x', user: { name } }) }
      }),
    )
    const settle = async () => {
      for (let i = 0; i < 1000; i++) {
        await new Promise((r) => setTimeout(r, 5))
        await Promise.all(copies.map((c) => c.collab.session.idle()))
        if (copies.every((c) => c.collab.pending === 0 && c.collab.status === 'live') && copies[0].collab.session.rev === copies[1].collab.session.rev) return
      }
      throw new Error('did not settle')
    }
    const cells = () => Promise.all(copies.map(async ({ client }) => (await client.call('xlsx.block', 0, 0, 1)).rows[0].cells[0].slice(1, 3)))
    await settle()
    const before = await cells()
    expect(before[0]).toEqual(['1.234', 1])
    await copies[0].client.call('xlsx.format', 0, at, { numFmt: '0.0' })
    await settle()
    expect((await cells()).map((x) => x[0])).toEqual(['1.2', '1.2'])
    await copies[0].client.call('xlsx.undo')
    await settle()
    expect(await cells()).toEqual(before)
  })
}
