import { expect, test } from 'bun:test'
import { startCollab } from '../src/collab'
import { CollabHub } from '../src/collab/hub'
import { MemoryTransport } from '../src/collab/transport'
import { DocumentClient } from '../src/core/worker/client'
import { at, book } from './xlsx-builder'

const styles = `<?xml version="1.0"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="2"><border/><border><left style="thin"/><right style="thin"/><top style="thin"/><bottom style="thin"/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="4" fontId="0" fillId="0" borderId="1" applyNumberFormat="1" applyBorder="1" applyProtection="1"><protection locked="0"/></xf></cellXfs></styleSheet>`

test('typed into a cell beside a cleared one, then that is undone: the cell keeps the format of its column', async () => {
  const hub = new CollabHub()
  const src = await book({ styles, sheets: [{ name: 'S', head: '<cols><col min="1" max="6" width="12" style="1" customWidth="1"/></cols>', rows: '' }] })
  const people = await Promise.all(['Ann', 'Ben'].map(async (name) => {
    const client = await DocumentClient.open(src, { worker: false })
    return { client, collab: startCollab(client, { transport: new MemoryTransport(hub, () => 1), room: 'r', user: { name } }) }
  }))
  const settled = async () => {
    for (let i = 0, still = 0; still < 5; i++) {
      if (i > 1000) throw new Error('the room did not settle')
      await new Promise((r) => setTimeout(r, 3))
      still = people.every((x) => x.collab.status === 'live' && x.collab.pending === 0 && x.collab.session.rev === people[0].collab.session.rev) ? still + 1 : 0
    }
  }
  const [ann, ben] = people.map((p) => p.client)
  await settled()
  await ann.call('xlsx.format', 0, { r0: 9, c0: 2, r1: 9, c1: 2 }, { border: 'none' })
  await settled()
  await ben.call('xlsx.set', 0, [{ ...at('D10'), input: '1234.5' }])
  await settled()
  await ann.call('xlsx.undo')
  await settled()
  const f = await ben.call('xlsx.formatOf', 0, { r0: 9, c0: 3, r1: 9, c1: 3 })
  expect(f.lines?.left?.style).toBe('thin')
  expect(f.locked).toBe(false)
  for (const p of people) p.collab.close()
})
