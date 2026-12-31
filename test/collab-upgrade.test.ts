/**
 * What an upgrade relies on: the reference server leaves no room with batches past its last snapshot when it is stopped,
 * names one it could not do, and `scripts/snapshot-rooms.ts` does with a release's editor what that server did not.
 */
import { afterAll, describe, expect, test } from 'bun:test'
import { mkdirSync, mkdtempSync, readdirSync, readFileSync, rmSync, symlinkSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { dirStore } from '../scripts/room-storage'
import { startCollab } from '../src/collab'
import { decode, encode } from '../src/collab/codec'
import { registerHost } from '../src/collab/hosts'
import { OPS_REV } from '../src/collab/protocol'
import { olderBatches, RoomStore } from '../src/collab/store'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor } from '../src/react/docx/DocxEditor'
import { opInsert } from '../src/react/edit/input'

const REPO = `${import.meta.dir}/..`
const SAMPLE = `${REPO}/playground/public/samples/sample.xlsx`
const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms))
const made: string[] = []
const started: ReturnType<typeof serve>[] = []

afterAll(async () => {
  for (const s of started) {
    s.process.kill('SIGKILL')
    await s.process.exited
  }
  for (const dir of made) rmSync(dir, { recursive: true, force: true })
})

function folder() {
  const dir = mkdtempSync(join(tmpdir(), 'oe-upgrade-'))
  made.push(dir)
  return dir
}

function serve(DATA: string, env: Record<string, string> = {}) {
  const port = 20_000 + Math.floor(Math.random() * 20_000)
  const child = Bun.spawn(['bun', 'scripts/collab-server.ts'], {
    cwd: REPO,
    env: { ...process.env, PORT: String(port), DATA, SNAPSHOT_EVERY: '1000', ...env },
    stdout: 'ignore',
    stderr: 'pipe',
  })
  const s = { process: child, http: `http://localhost:${port}`, said: new Response(child.stderr).text() }
  return s
}

async function start(DATA: string, env?: Record<string, string>) {
  const s = serve(DATA, env)
  started.push(s)
  for (let i = 0; i < 200; i++) {
    try {
      if ((await fetch(s.http)).ok) return s
    } catch {
      // not listening yet
    }
    await sleep(50)
  }
  throw new Error('collab server did not start')
}

/** the signal, then the exit code and what the server said */
async function stop(s: Awaited<ReturnType<typeof start>>, signal: 'SIGTERM' | 'SIGINT' | 'SIGKILL' = 'SIGTERM') {
  s.process.kill(signal)
  return { code: await s.process.exited, said: await s.said }
}

const url = (http: string, room: string) => `${http}/rooms/${encodeURIComponent(room)}`
const about = async (http: string, room: string) => (await (await fetch(url(http, room))).json()) as { seq: number; snapshot: number }

/** joins as a host does: the file of the latest snapshot, and the history after it */
async function enter(http: string, room: string) {
  const { snapshot } = await about(http, room)
  const client = await DocumentClient.open(`${url(http, room)}/file?base=${snapshot}`, { worker: false })
  await client.call('xlsx.load', 0)
  const collab = startCollab(client, { transport: http.replace('http', 'ws') + '/collab', room, user: { name: 'a' }, base: snapshot })
  for (let i = 0; i < 500 && collab.status !== 'live'; i++) await sleep(10)
  expect([collab.status, collab.session.error]).toEqual(['live', undefined])
  return { client, collab, snapshot }
}

const put = (http: string, room: string) => fetch(`${url(http, room)}/file`, { method: 'PUT', body: Bun.file(SAMPLE), headers: { 'X-File-Name': 'sample.xlsx' } })

async function column(client: DocumentClient) {
  const b = await client.call('xlsx.block', 0, 0, 5)
  return [0, 1, 2].map((r) => b.rows.find((x) => x.r === r)?.cells.find((c) => c[0] === 9)?.[1])
}

/** a room with three edits and no snapshot but its upload, its editor still connected */
async function edited(http: string, room: string) {
  await put(http, room)
  const a = await enter(http, room)
  for (const r of [0, 1, 2]) {
    await a.client.call('xlsx.set', 0, [{ r, c: 9, input: `v${r}` }])
    for (let i = 0; i < 500 && a.collab.pending; i++) await sleep(10)
  }
  expect(await about(http, room)).toMatchObject({ seq: 3, snapshot: 0 })
  return a
}

const close = (x: Awaited<ReturnType<typeof enter>>) => {
  x.collab.close()
  x.client.destroy()
}

/** the folder of the room's history */
const history = (DATA: string, room: string) => join(DATA, room, readdirSync(join(DATA, room), { withFileTypes: true }).find((e) => e.isDirectory())!.name)

describe('stopping the reference server', () => {
  for (const signal of ['SIGTERM', 'SIGINT'] as const) {
    test(`${signal}: a room being edited has a snapshot of all of it, and nothing is replayed after a restart`, async () => {
      const DATA = folder()
      const first = await start(DATA)
      const a = await edited(first.http, 'r')
      const b = await edited(first.http, 'other')
      const { code, said } = await stop(first, signal)
      expect([code, said]).toEqual([0, ''])
      close(a)
      close(b)
      const next = await start(DATA)
      for (const room of ['r', 'other']) {
        expect(await about(next.http, room)).toMatchObject({ seq: 3, snapshot: 3 })
        const c = await enter(next.http, room)
        expect(c.snapshot).toBe(3)
        expect(await column(c.client)).toEqual(['v0', 'v1', 'v2'])
        close(c)
      }
    }, 60_000)
  }

  test('a room whose snapshot fails is named and keeps its batches; the others are done', async () => {
    const DATA = folder()
    const first = await start(DATA)
    const a = await edited(first.http, 'broken')
    const b = await edited(first.http, 'fine')
    const file = join(history(DATA, 'broken'), 'snap', '000000000000.bin')
    const upload = new Uint8Array(await Bun.file(file).arrayBuffer())
    writeFileSync(file, 'not a workbook')
    const { code, said } = await stop(first)
    expect(code).toBe(1)
    expect(said).toContain('[stop] broken: no snapshot of its last batches')
    expect(said).not.toContain('[stop] fine')
    close(a)
    close(b)
    writeFileSync(file, upload)
    const next = await start(DATA)
    expect(await about(next.http, 'broken')).toMatchObject({ seq: 3, snapshot: 0 })
    expect(await about(next.http, 'fine')).toMatchObject({ seq: 3, snapshot: 3 })
    const c = await enter(next.http, 'broken')
    expect(await column(c.client)).toEqual(['v0', 'v1', 'v2'])
    close(c)
  }, 60_000)

  test('snapshots that take longer than STOP_TIMEOUT are given up, and the rooms named', async () => {
    const DATA = folder()
    const first = await start(DATA, { STOP_TIMEOUT: '0' })
    const a = await edited(first.http, 'slow')
    const { code, said } = await stop(first)
    expect(code).toBe(1)
    expect(said).toContain('[stop] slow: no snapshot of its last batches')
    close(a)
    expect((await new RoomStore(dirStore(DATA)).batches('slow', 0)).map((b) => b.seq)).toEqual([1, 2, 3])
  }, 60_000)
})

/** joins a DOCX room as a host does, with an editor that has no view; `text`: what its first paragraph holds */
async function enterDocument(http: string, room: string) {
  const { snapshot } = await about(http, room)
  // (under its name, which says what it is: a Markdown file is no plain text)
  const file = await fetch(`${url(http, room)}/file?base=${snapshot}`)
  const client = await DocumentClient.open(new File([await file.arrayBuffer()], decodeURIComponent(file.headers.get('x-file-name')!)), { worker: false })
  const st = { blocks: [] as any[], heights: new WeakMap<object, number>(), dirty: new Set<number>(), frontier: 0 }
  client.on('docx:blocks', (b: any[]) => st.blocks.push(...b))
  const done = new Promise<void>((r) => client.on('docx:done', () => r()))
  void client.call('docx.start')
  await done
  const editor = new DocxEditor(client, st as never, () => {})
  registerHost(client, 'docx', { editor, st: st as never })
  const collab = startCollab(client, { transport: http.replace('http', 'ws') + '/collab', room, user: { name: 'a' }, base: snapshot })
  for (let i = 0; i < 500 && collab.status !== 'live'; i++) await sleep(10)
  expect([collab.status, collab.session.error]).toEqual(['live', undefined])
  const text = () => st.blocks[0].runs.map((r: { text: string }) => r.text).join('') as string
  const type = async (s: string) => {
    opInsert(editor, { a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }, s)
    for (let i = 0; i < 500 && (collab.pending || editor.busy); i++) await sleep(10)
  }
  return { client, collab, text, type }
}

test('a DOCX room of a server with KEEP keeps the upload its snapshots are opened from', async () => {
  const DATA = folder()
  const first = await start(DATA, { KEEP: '1' })
  await fetch(`${url(first.http, 'd')}/file`, { method: 'PUT', body: Bun.file(`${REPO}/playground/public/samples/sample.docx`), headers: { 'X-File-Name': 'a.docx' } })
  for (const n of [1, 2, 3]) {
    const a = await enterDocument(first.http, 'd')
    await a.type(`edit${n} `)
    a.collab.close()
    a.client.destroy()
    for (let i = 0; i < 500 && (await about(first.http, 'd')).snapshot < n; i++) await sleep(10)
    expect(await about(first.http, 'd')).toMatchObject({ seq: n, snapshot: n })
  }
  await stop(first)
  const snap = join(history(DATA, 'd'), 'snap')
  // the upload and the one snapshot kept
  expect(readdirSync(snap).filter((f) => f.endsWith('.bin')).sort()).toEqual(['000000000000.bin', '000000000003.bin'])
  const next = await start(DATA, { KEEP: '1' })
  const b = await enterDocument(next.http, 'd')
  expect(b.text()).toStartWith('edit3 edit2 edit1 ')
  b.collab.close()
  b.client.destroy()
  await stop(next)

  // as a server before this left it
  const upload = new Uint8Array(await Bun.file(join(snap, '000000000000.bin')).arrayBuffer())
  rmSync(join(snap, '000000000000.bin'))
  const run = () => Bun.spawnSync(['bun', 'scripts/snapshot-rooms.ts', REPO], { cwd: REPO, env: { ...process.env, DATA } })
  const hit = run()
  expect(hit.exitCode).toBe(1)
  expect(hit.stderr.toString()).toContain('d: the upload this room is opened from is gone')
  expect(hit.stderr.toString()).toContain('/snap/000000000003.bin is the document at batch 3 of 3')
  writeFileSync(join(snap, '000000000000.bin'), upload)
  expect(run().exitCode).toBe(0)
}, 60_000)

/** a bucket, as S3 answers, whose writes can be made slow or never answered, and reads of one object slow */
function bucket() {
  const data = new Map<string, Uint8Array>()
  const writes = { delay: 0, hang: false }
  const reads = { slow: '' }
  const server = Bun.serve({
    port: 0,
    idleTimeout: 0,
    async fetch(req) {
      const u = new URL(req.url)
      const key = decodeURIComponent(u.pathname.replace(/^\/b\/?/, ''))
      if (req.method === 'PUT') {
        if (writes.hang) await new Promise(() => {})
        await sleep(writes.delay)
        data.set(key, new Uint8Array(await req.arrayBuffer()))
        return new Response(null, { headers: { ETag: '"x"' } })
      }
      if (req.method === 'DELETE') {
        data.delete(key)
        return new Response(null, { status: 204 })
      }
      if (u.searchParams.has('list-type')) {
        const keys = [...data.keys()].filter((k) => k.startsWith(u.searchParams.get('prefix') ?? ''))
        return new Response(`<?xml version="1.0"?><ListBucketResult><IsTruncated>false</IsTruncated>${keys.map((k) => `<Contents><Key>${k}</Key></Contents>`).join('')}</ListBucketResult>`, { headers: { 'content-type': 'application/xml' } })
      }
      if (reads.slow && key.endsWith(reads.slow)) await sleep(1000)
      const v = data.get(key)
      if (!v) return new Response('<Error><Code>NoSuchKey</Code><Message>no</Message></Error>', { status: 404, headers: { 'content-type': 'application/xml' } })
      return new Response(v as Uint8Array<ArrayBuffer>)
    },
  })
  const env = { DATA: '', S3_BUCKET: 'b', S3_ENDPOINT: `http://localhost:${server.port}`, S3_ACCESS_KEY_ID: 'k', S3_SECRET_ACCESS_KEY: 's', S3_REGION: 'us-east-1' }
  const head = (room: string) => (JSON.parse(new TextDecoder().decode(data.get(`${room}/head.json`))) as { seq: number }).seq
  return { env, writes, reads, head, stop: () => server.stop(true) }
}

/** an editor by hand: joins, and sends an edit of its own when told to */
async function byHand(http: string, room: string, rev = OPS_REV) {
  const socket = new WebSocket(http.replace('http', 'ws') + '/collab')
  const got: { t: string; seq?: number; b?: { seq: number } }[] = []
  socket.onmessage = (e) => got.push(decode(String(e.data)))
  await new Promise((r) => (socket.onopen = r))
  socket.send(encode({ t: 'hello', room, user: { name: 'x' }, rev }))
  const until = async (ok: () => boolean) => {
    for (let i = 0; i < 1000 && !ok(); i++) await sleep(5)
    expect(ok()).toBe(true)
  }
  await until(() => got.some((m) => m.t === 'welcome'))
  let n = 0
  const send = () => socket.send(encode({ t: 'ops', id: `x.${++n}`, base: n - 1, ops: [] }))
  const stored = () => until(() => got.some((m) => m.b?.seq === n))
  return { socket, got, send, stored }
}

describe('what a stop owes a snapshot is not only what is loaded', () => {
  test('an editor that leaves with its edit still being written', async () => {
    const s3 = bucket()
    const s = await start('', s3.env)
    await put(s.http, 'r')
    const x = await byHand(s.http, 'r')
    s3.writes.delay = 300
    x.send()
    x.socket.close()
    // (long enough for the write; the snapshot is slow too)
    await sleep(500)
    expect((await stop(s)).code).toBe(0)
    expect(s3.head('r')).toBe(1)
    s3.stop()
  }, 60_000)

  test('a snapshot asked for while one is being taken, as the last editor leaves', async () => {
    const s3 = bucket()
    const s = await start('', { ...s3.env, SNAPSHOT_EVERY: '1' })
    await put(s.http, 'r')
    const x = await byHand(s.http, 'r')
    s3.writes.delay = 100
    // (building a snapshot reads the document it starts from, slowly here: the editor has left before the first is
    // made, and the second, built from the first's file, is still being made when the server is stopped)
    s3.reads.slow = '.bin'
    x.send()
    await x.stored()
    x.send()
    await x.stored()
    x.socket.close()
    for (let i = 0; i < 1000 && s3.head('r') < 1; i++) await sleep(5)
    await sleep(200)
    expect((await stop(s)).code).toBe(0)
    expect(s3.head('r')).toBe(2)
    s3.stop()
  }, 60_000)

  test('a store that never answers does not hold the exit, and what it did not store is told apart', async () => {
    const s3 = bucket()
    const s = await start('', { ...s3.env, STOP_TIMEOUT: '1' })
    await put(s.http, 'r')
    const x = await byHand(s.http, 'r')
    s3.writes.hang = true
    x.send()
    await sleep(200)
    const t0 = Date.now()
    const { code, said } = await stop(s)
    expect(Date.now() - t0).toBeLessThan(10_000)
    expect(code).toBe(1)
    expect(said).toContain('[stop] r: 1 batches were not stored')
    expect(said).not.toContain('stay in its log')
    x.socket.close()
    s3.stop()
  }, 60_000)
})

test('a room a release leaves that this build does not open is named by the script', async () => {
  const DATA = folder()
  const first = await start(DATA)
  await fetch(`${url(first.http, 'd')}/file`, { method: 'PUT', body: Bun.file(`${REPO}/playground/public/samples/sample.docx`), headers: { 'X-File-Name': 'a.odt' } })
  const a = await enterDocument(first.http, 'd')
  await a.type('edit ')
  a.collab.close()
  a.client.destroy()
  for (let i = 0; i < 500 && (await about(first.http, 'd')).snapshot < 1; i++) await sleep(10)
  const b = await edited(first.http, 'holed')
  await stop(first, 'SIGKILL')
  close(b)
  const run = () => Bun.spawnSync(['bun', 'scripts/snapshot-rooms.ts', REPO], { cwd: REPO, env: { ...process.env, DATA } })
  // (a segment is lost: what follows it cannot be applied)
  const ops = join(history(DATA, 'holed'), 'ops')
  rmSync(join(ops, readdirSync(ops).sort()[1]))
  // (as when the upload is converted otherwise than the release did: the file is not the one the snapshot is of)
  const at = join(history(DATA, 'd'), 'snap', '000000000001.init')
  writeFileSync(at, (await Bun.file(at).text()).replace(/"origin":"[^"]*"/, '"origin":"0"'))
  const done = run()
  const said = done.stderr.toString()
  expect(done.exitCode).toBe(1)
  expect(said).toContain('holed: batch 2 is missing from its log, and the 1 after it cannot be applied')
  expect(said).toContain('d: The file opened is not the one this shared document starts from')
  expect(said).toContain('It cannot be rebuilt from its log: batch 2 is missing from the log.')
  expect(said).toContain('Its log reaches back to the upload: run this again with a folder as second argument')
  expect(done.stdout.toString()).toContain('2 rooms: 0 snapshots taken, 0 had one, 0 could not be done, 2 cannot be opened by the new release (')
}, 60_000)

/**
 * A checkout that stands in for an older release: this build, except that it applies what this build refuses (a
 * Markdown history of an earlier revision), and that an .odt is converted otherwise than by this build. `typed`: it
 * shows the HTML of a Markdown file as typed, as releases before revision 138 did.
 */
function olderRelease(typed = false) {
  const root = folder()
  const put = (path: string, text: string) => {
    mkdirSync(join(root, 'src', path, '..'), { recursive: true })
    writeFileSync(join(root, 'src', path), text)
  }
  const real = (path: string) => `export * from ${JSON.stringify(`${REPO}/src/${path}`)}\n`
  for (const path of ['collab/store.ts', 'collab/hub.ts', 'collab/docx-host.ts', 'core/worker/client.ts', 'core/markdown/save.ts', 'react/file/text.ts']) put(path, real(path))
  if (typed) {
    put(
      'core/worker/client.ts',
      `import { DocumentClient as Real } from ${JSON.stringify(`${REPO}/src/core/worker/client.ts`)}
export const DocumentClient = {
  async open(source, opts) {
    if (!source.name?.endsWith('.md')) return Real.open(source, opts)
    const text = await source.text()
    const client = await Real.open(new File([text.replaceAll('<', '&lt;')], source.name), opts)
    const call = client.call.bind(client)
    client.call = (method, ...args) => (method === 'plain.source' ? Promise.resolve(text) : call(method, ...args))
    return client
  },
}
`,
    )
    put(
      'core/markdown/save.ts',
      `import { saveMarkdown as real } from ${JSON.stringify(`${REPO}/src/core/markdown/save.ts`)}
export function saveMarkdown(source, blocks, images) {
  const saved = real(source.replaceAll('<', '&lt;'), blocks, images)
  return { ...saved, text: saved.text.replaceAll('&lt;', '<') }
}
`,
    )
  }
  put('core/worker/worker.ts', `import ${JSON.stringify(`${REPO}/src/core/worker/worker.ts`)}\n`)
  put(
    'collab/compact.ts',
    `import { compact as real } from ${JSON.stringify(`${REPO}/src/collab/compact.ts`)}
import { OPS_REV } from ${JSON.stringify(`${REPO}/src/collab/protocol.ts`)}
export async function compact(client, opts) {
  const rev = Math.max(opts.from?.rev ?? 0, ...opts.batches.map((b) => b.rev ?? 0))
  const snap = await real(client, { ...opts, ...(opts.from?.rev ? { from: { ...opts.from, rev: OPS_REV } } : {}), batches: opts.batches.map((b) => ({ ...b, rev: OPS_REV })) })
  return { ...snap, rev, ...(client.name?.endsWith('.odt') && snap.init ? { origin: '0' } : {}) }
}
`,
  )
  return root
}

/** the room's history, as an older release would have written it */
function age(DATA: string, room: string) {
  const at = history(DATA, room)
  for (const [dir, ext] of [['ops', '.jsonl'], ['snap', '.json']]) {
    for (const f of readdirSync(join(at, dir)).filter((f) => f.endsWith(ext))) {
      const path = join(at, dir, f)
      writeFileSync(path, readFileSync(path, 'utf8').replace(/"rev":\d+/g, '"rev":1'))
    }
  }
}

test('the script rebuilds, with the old release, what the new one cannot open', async () => {
  const DATA = folder()
  const first = await start(DATA)
  const release = olderRelease()
  const md = new Blob(['# Title\n\nfirst paragraph\n'])
  const odt = Bun.file(`${REPO}/playground/public/samples/sample.odt`)
  const rooms = ['md', 'md-snapshot', 'odt', 'odt-snapshot', 'holed', 'no-upload']
  const open: Awaited<ReturnType<typeof enterDocument>>[] = []
  for (const room of rooms) {
    const name = room.startsWith('odt') ? 'a.odt' : 'a.md'
    await fetch(`${url(first.http, room)}/file`, { method: 'PUT', body: room.startsWith('odt') ? odt : md, headers: { 'X-File-Name': name } })
    let a = await enterDocument(first.http, room)
    await a.type('one ')
    if (room.endsWith('snapshot') || room === 'holed') {
      // (everybody leaves: the server takes its snapshot; then more is typed past it)
      a.collab.close()
      a.client.destroy()
      for (let i = 0; i < 500 && (await about(first.http, room)).snapshot < 1; i++) await sleep(10)
      a = await enterDocument(first.http, room)
      await a.type('two ')
    }
    open.push(a)
  }
  await stop(first, 'SIGKILL')
  for (const a of open) {
    a.collab.close()
    a.client.destroy()
  }
  for (const room of ['md', 'md-snapshot', 'holed', 'no-upload']) age(DATA, room)
  rmSync(join(history(DATA, 'holed'), 'ops', readdirSync(join(history(DATA, 'holed'), 'ops')).sort()[0]))
  rmSync(join(history(DATA, 'no-upload'), 'snap', '000000000000.bin'))

  const out = folder()
  const run = (...more: string[]) => {
    const done = Bun.spawnSync(['bun', 'scripts/snapshot-rooms.ts', release, ...more], { cwd: REPO, env: { ...process.env, DATA } })
    const said = done.stderr.toString()
    return { code: done.exitCode, counted: done.stdout.toString(), of: (room: string) => said.split('\n').find((l) => l.startsWith(`${room}: `)) ?? '' }
  }
  const without = run()
  expect(without.of('md')).toContain('run this again with a folder as second argument')
  const done = run(out)
  expect(done.code).toBe(1)
  expect(done.counted).toContain('1 could not be done (no-upload), 5 cannot be opened by the new release')
  for (const room of ['md', 'md-snapshot']) {
    expect(done.of(room)).toContain(`${join(out, room, 'a.md')}. PUT it`)
    expect(done.of(room)).toContain('with the same words as that release showed, not spacing or layout')
  }
  for (const room of ['odt', 'odt-snapshot']) {
    expect(done.of(room)).toContain(`${join(out, room, 'a.docx')}. PUT it`)
    expect(done.of(room)).not.toContain('does not show it')
  }
  expect(done.of('holed')).toContain('It cannot be rebuilt from its log: batch 1 is missing from the log.')
  expect(done.of('holed')).toContain('/snap/000000000002.bin is what was saved at batch 2')
  expect(done.of('holed')).toContain('may show the Markdown source')
  expect(done.of('no-upload')).toContain('It cannot be rebuilt from its log: the upload is gone.')
  expect(readdirSync(out).sort()).toEqual(['md', 'md-snapshot', 'odt', 'odt-snapshot'])

  // PUT as the rooms' new files, they open in this build with what was typed
  const next = await start(DATA)
  for (const [room, name, typed] of [['md', 'a.md', 'one '], ['md-snapshot', 'a.md', 'two one '], ['odt', 'a.docx', 'one '], ['odt-snapshot', 'a.docx', 'two one ']]) {
    await fetch(`${url(next.http, room)}/file`, { method: 'PUT', body: Bun.file(join(out, room, name)), headers: { 'X-File-Name': name } })
    const b = await enterDocument(next.http, room)
    expect(b.text()).toStartWith(typed)
    b.collab.close()
    b.client.destroy()
  }
}, 120_000)

test('a Markdown room with HTML in it, which the old release showed as typed, goes over as Markdown', async () => {
  const DATA = folder()
  const first = await start(DATA)
  const release = olderRelease(true)
  const html = '\n<p align="center"><img src="https://a.example/x.png" width="80"></p>\n\nsome <b>bold</b> words<br>and <!-- hidden --> more\n'
  await fetch(`${url(first.http, 'readme')}/file`, { method: 'PUT', body: new Blob([`# Title\n${html}`]), headers: { 'X-File-Name': 'a.md' } })
  const a = await enterDocument(first.http, 'readme')
  await a.type('one ')
  await stop(first, 'SIGKILL')
  a.collab.close()
  a.client.destroy()
  age(DATA, 'readme')
  const out = folder()
  const done = Bun.spawnSync(['bun', 'scripts/snapshot-rooms.ts', release, out], { cwd: REPO, env: { ...process.env, DATA } })
  const said = done.stderr.toString()
  expect(said).toContain(`${join(out, 'readme', 'a.md')}. PUT it`)
  expect(said).toContain('with every word that release showed. The new release reads the HTML in it as HTML')
  expect(readdirSync(join(out, 'readme')).sort()).toEqual(['a.docx', 'a.md'])
  expect(readFileSync(join(out, 'readme', 'a.md'), 'utf8')).toBe(`# one Title\n${html}`)
}, 60_000)

test('rooms whose names differ only in case are written apart, never over a file, and PUT as printed', async () => {
  // (a bucket holds both rooms on any disk; the script runs beside this process, which answers for the bucket)
  const s3 = bucket()
  const first = await start('', s3.env)
  const release = olderRelease()
  const name = 'Báo cáo 100%.odt'
  const rooms = { Report: 'upper ', report: 'lower ' }
  for (const [room, typed] of Object.entries(rooms)) {
    await fetch(`${url(first.http, room)}/file`, { method: 'PUT', body: Bun.file(`${REPO}/playground/public/samples/sample.odt`), headers: { 'X-File-Name': encodeURIComponent(name) } })
    const a = await enterDocument(first.http, room)
    await a.type(typed)
    await stop(first, 'SIGKILL')
    a.collab.close()
    a.client.destroy()
    if (room === 'Report') Object.assign(first, await start('', s3.env))
  }
  const out = folder()
  const run = async () => {
    const child = Bun.spawn(['bun', 'scripts/snapshot-rooms.ts', release, out], { cwd: REPO, env: { ...process.env, ...s3.env }, stdout: 'ignore', stderr: 'pipe' })
    const said = await new Response(child.stderr).text()
    await child.exited
    return Object.keys(rooms).map((room) => {
      const line = said.split('\n').find((l) => l.startsWith(`${room}: `))!
      return { room, path: /of its log \(\d+\): (.+?)\. PUT it/.exec(line)![1], curl: line.slice(line.indexOf('curl ')) }
    })
  }
  const before = await run()
  // (compared as a disk that ignores case would, so the same is meant on one that does not)
  const folders = () => readdirSync(out).map((f) => f.toLowerCase()).sort()
  expect(folders()).toEqual(['report', 'report~2'])
  // run again, what is there stays as it is, and the message names the new files
  writeFileSync(before[0].path, 'kept')
  const written = await run()
  expect(readFileSync(before[0].path, 'utf8')).toBe('kept')
  expect(folders()).toEqual(['report', 'report~2', 'report~3', 'report~4'])
  for (const w of written) expect(before.map((b) => b.path)).not.toContain(w.path)

  const next = await start('', s3.env)
  for (const w of written) {
    const curl = Bun.spawn(['sh', '-c', w.curl.replace('http://SERVER', next.http)], { stdout: 'pipe', stderr: 'ignore' })
    expect(await new Response(curl.stdout).json()).toMatchObject({ room: w.room, seq: 0 })
    const b = await enterDocument(next.http, w.room)
    expect(b.text()).toStartWith(rooms[w.room as keyof typeof rooms])
    b.collab.close()
    b.client.destroy()
  }
  const bad = await fetch(`${url(next.http, 'x')}/file`, { method: 'PUT', body: 'x', headers: { 'X-File-Name': '100%.docx' } })
  expect([bad.status, await bad.text()]).toEqual([400, expect.stringContaining('percent-encoded')])
  s3.stop()
}, 120_000)

test('the directory store lists a file that is a link', async () => {
  const DATA = folder()
  const other = folder()
  writeFileSync(join(other, 'segment'), 'x')
  mkdirSync(join(DATA, 'r'))
  symlinkSync(join(other, 'segment'), join(DATA, 'r', '000000000001-000000000001.jsonl'))
  expect(await dirStore(DATA).list('r/')).toEqual(['r/000000000001-000000000001.jsonl'])
})

describe('a room left with batches past its snapshot', () => {
  test('`snapshot-rooms.ts` takes it with the editor it is given, once', async () => {
    const DATA = folder()
    const first = await start(DATA)
    const a = await edited(first.http, 'a.b/c')
    // (killed: no snapshot taken)
    await stop(first, 'SIGKILL')
    close(a)
    const run = () => Bun.spawnSync(['bun', 'scripts/snapshot-rooms.ts', REPO], { cwd: REPO, env: { ...process.env, DATA } })
    const done = run()
    expect(done.stderr.toString()).toBe('')
    expect(done.stdout.toString()).toContain('1 rooms: 1 snapshots taken, 0 had one, 0 could not be done')
    expect(done.exitCode).toBe(0)
    expect(run().stdout.toString()).toContain('1 rooms: 0 snapshots taken, 1 had one')
    const next = await start(DATA)
    expect(await about(next.http, 'a.b/c')).toMatchObject({ seq: 3, snapshot: 3 })
  }, 60_000)

  test('what an editor of an earlier revision sends after the upgrade is named when a newer one joins', async () => {
    const DATA = folder()
    const s = await start(DATA)
    await put(s.http, 'r')
    // an editor of revision 1 that stayed open: the room has nothing newer yet, so it is let in and its edit is taken
    const old = new WebSocket(s.http.replace('http', 'ws') + '/collab')
    const got: string[] = []
    old.onmessage = (e) => got.push(decode<{ t: string }>(String(e.data)).t)
    await new Promise((r) => (old.onopen = r))
    old.send(encode({ t: 'hello', room: 'r', user: { name: 'old' }, rev: 1 }))
    old.send(encode({ t: 'ops', id: 'old.1', base: 0, ops: [] }))
    for (let i = 0; i < 500 && !got.includes('batch'); i++) await sleep(10)
    expect(got).toContain('batch')
    const c = await enter(s.http, 'r')
    close(c)
    old.close()
    const { said } = await stop(s)
    expect(said).toContain('[upgrade] r: 1 batches past its snapshot were made by an older version (revision 1)')
    expect(said.split('[upgrade] r:')).toHaveLength(2)
  }, 60_000)

  test('a server that loads one made by an earlier revision says so', async () => {
    const DATA = folder()
    const store = new RoomStore(dirStore(DATA))
    await store.create('old', new Uint8Array(await Bun.file(SAMPLE).arrayBuffer()), { name: 'sample.xlsx', type: 'application/octet-stream' })
    for (const seq of [1, 2]) void store.append('old', { seq, site: 1, base: seq - 1, id: `1.${seq}.a`, rev: 1, ops: [] })
    await store.flush()
    const loaded = (await store.load('old'))!
    expect(olderBatches(loaded)).toEqual({ batches: 2, revs: [1] })
    expect(olderBatches({ ...loaded, snapshot: { seq: 2, ctx: [] } })).toBeNull()
    expect(olderBatches({ log: loaded.log.map((b) => ({ ...b, rev: OPS_REV })) })).toBeNull()
    const s = await start(DATA)
    const c = await enter(s.http, 'old')
    close(c)
    const { said } = await stop(s)
    expect(said).toContain('[upgrade] old: 2 batches past its snapshot were made by an older version (revision 1)')
  }, 60_000)
})
