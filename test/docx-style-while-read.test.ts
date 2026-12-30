/** A style changed while a long document is still being read: what the view is told at the end has it (its look, and the marks bold and italic are told off by) */
import { expect, test } from 'bun:test'
import { DocumentClient } from '../src/core/worker/client'
import type { DocxMeta } from '../src/core/docx/types'
import { bareDocx } from './docx-builder'

test('the last word of the meta has the styles changed while reading', async () => {
  const s = '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>'
  const body = Array.from({ length: 150_000 }, (_, i) => `<w:p><w:r><w:t>line ${i} of a long document with some words in it</w:t></w:r></w:p>`).join('')
  const client = await DocumentClient.open(await bareDocx(body, { styles: s }), { worker: false })
  let last: DocxMeta | undefined
  let changed: Promise<unknown> | undefined
  client.on('docx:meta', (m) => (last = m))
  client.on('docx:blocks', () => (changed ??= client.call('docx.styleSet', 'Normal', { b: true })))
  await client.call('docx.start')
  await changed
  expect(last?.final).toBe(true)
  expect(last?.marks?.Normal).toBe('b')
  expect(last?.styles?.find((x) => x.id === 'Normal')?.preview?.b).toBe(true)
  client.destroy()
})
