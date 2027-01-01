// bun save-after-change.ts stock.xlsx, from the root of the repository
import { DocumentClient } from './src/core'
import { CollabHub, MemoryTransport, startCollab } from './src/collab'

for (const room of [false, true]) {
  const doc = await DocumentClient.open(Bun.file(process.argv[2]) as unknown as Blob, { worker: false })
  await doc.call('xlsx.load', 0)
  const collab = room ? startCollab(doc, { transport: new MemoryTransport(new CollabHub()), room: 'r', user: { name: 'Ann' } }) : undefined
  while (collab && collab.status !== 'live') await Bun.sleep(5)

  void doc.call('xlsx.set', 0, [{ r: 1, c: 1, input: 'sold out' }]) // B2, not waited for
  const file = await doc.call('save')

  const saved = await DocumentClient.open(file, { worker: false })
  await saved.call('xlsx.load', 0)
  await Bun.sleep(100)
  const { rows } = await saved.call('xlsx.block', 0, 1, 2)
  console.log(room ? 'in a room:     ' : 'without a room:', rows[0].cells.map((c) => c[1]).join(', '))
  await Bun.write(room ? 'saved-in-a-room.xlsx' : 'saved-without-a-room.xlsx', file)
}
process.exit(0)
