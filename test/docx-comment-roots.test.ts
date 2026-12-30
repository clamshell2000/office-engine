/**
 * A part written with a root of its own declares every prefix used in it (#1165): the comments part keeps what the one
 * read declared, however that is written, and the other comment parts are sound beside it
 */
import { describe, expect, test } from 'bun:test'
import { Engine } from '../src/core/worker/engine'
import { parseRaw, type RNode } from '../src/core/raw'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { rebuildZip } from '../src/core/zipwrite'
import { wordDocx } from './comments-builder'

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const STRICT = 'http://purl.oclc.org/ooxml/wordprocessingml/main'
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml'
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006'
const VML = 'urn:schemas-microsoft-com:vml'

/** what a parser that knows namespaces would refuse: a prefix no one declared, an attribute said twice */
function faults(xml: string): string[] {
  const out: string[] = []
  const walk = (n: RNode, outer: Map<string, string>) => {
    const attrs = [...n.a.matchAll(/([^\s=]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g)].map((m) => [m[1], m[2] ?? m[3]])
    const scope = new Map([...outer, ...attrs.filter(([k]) => k.startsWith('xmlns:')).map(([k, v]) => [k.slice(6), v] as const)])
    const seen = new Set<string>()
    for (const [name, i] of [[n.q, -1], ...attrs.map((a, i) => [a[0], i])] as [string, number][]) {
      const [prefix, local] = name.includes(':') ? name.split(':') : ['', name]
      if (prefix && prefix !== 'xmlns' && prefix !== 'xml' && !scope.has(prefix)) out.push(`${name} undeclared`)
      if (i < 0) continue
      const key = `{${prefix === 'xmlns' || !prefix ? prefix : scope.get(prefix)}}${local}`
      if (seen.has(key)) out.push(`${name} twice`)
      seen.add(key)
    }
    for (const c of n.c) if (typeof c !== 'string') walk(c, scope)
  }
  for (const n of parseRaw(xml)) if (typeof n !== 'string' && !n.q.startsWith('?')) walk(n, new Map())
  return out
}

/** the document of `wordDocx` with another root on its comments part, a comment of which holds a VML shape */
async function commented(root: string): Promise<Blob> {
  const src = await wordDocx()
  const zip = await ZipArchive.open(new BlobSource(src))
  const xml = (await zip.text('word/comments.xml'))
    .replace(/<w:comments\b[^>]*>/, root)
    .replace('<w:t>Yes</w:t>', '<w:t>Yes</w:t><w:pict><v:shape id="s"/></w:pict>')
  return rebuildZip(zip, new Map([['word/comments.xml', xml]]), src.type)
}

/** replies to the first thread, saves, and gives the comment parts of the save and the comments read from it */
async function answered(src: Blob) {
  const open = async (blob: Blob) => {
    const engine = new Engine(() => {})
    await engine.open(blob, {})
    await engine.call('docx.start', [])
    return engine
  }
  const engine = await open(src)
  await engine.call('comments.set', ['ABCDEF01', { id: 'ABCDEF01', parent: '1A2B3C01', author: { name: 'Dee' }, time: '2026-11-07T09:00:00Z', text: 'Agreed' }])
  const out = (await engine.call('save', [])) as Blob
  const zip = await ZipArchive.open(new BlobSource(out))
  const parts = new Map<string, string>()
  for (const name of ['comments', 'commentsExtended', 'commentsIds', 'commentsExtensible', 'people']) parts.set(name, await zip.text(`word/${name}.xml`))
  const list = (await (await open(out)).call('comments.list', [])) as { text: string }[]
  return { parts, texts: list.map((c) => c.text) }
}

const vml = `xmlns:v='${VML}'`
const roots: [string, string][] = [
  ['single quotes', `<w:comments xmlns:w='${W}' xmlns:w14='${W14}' xmlns:mc='${MC}' mc:Ignorable='w14' ${vml}>`],
  ['the Strict namespaces', `<w:comments xmlns:w="${STRICT}" xmlns:w14="${W14}" ${vml}>`],
  ['another prefix for mc', `<w:comments xmlns:w="${W}" xmlns:ve="${MC}" xmlns:w14="${W14}" ${vml} ve:Ignorable="w14">`],
  ['a > in a value of the root', `<w:comments xmlns:w="${W}" xmlns:q="urn:a" q:x="1>0" ${vml}>`],
  ['mc for something else', `<w:comments xmlns:w="${W}" xmlns:mc="urn:example:other" ${vml}>`],
]

describe('the comment parts of a saved document', () => {
  for (const [what, root] of roots)
    test(`a comments part with ${what} is well formed when written anew (#1165)`, async () => {
      const { parts, texts } = await answered(await commented(root))
      for (const [name, xml] of parts) {
        expect([name, faults(xml)]).toEqual([name, []])
        // and a parser of another make agrees, where there is one (its exit code says nothing of namespaces)
        if (Bun.which('xmllint')) expect([name, Bun.spawnSync(['xmllint', '--noout', '-'], { stdin: Buffer.from(xml) }).stderr.toString()]).toEqual([name, ''])
      }
      const xml = parts.get('comments')!
      expect(xml).toContain(vml)
      // what we name ignorable is named so to Markup Compatibility, by whatever prefix that has here
      expect(xml).toMatch(new RegExp(`xmlns:(\\w+)=["']${MC}["'][^>]* \\1:Ignorable=["'][^"']*w14`))
      expect(xml).toContain('<v:shape id="s"/>')
      if (root.includes(STRICT)) expect(xml).not.toContain(W)
      expect(texts).toContain('Agreed')
      expect(texts).toContain('Is this right?')
    })
})
