// Run before every upgrade of the reference server, with the server stopped, **from a checkout of the new release**,
// given a checkout of the one that served the rooms. It takes a snapshot, with the old editor, of every room that has
// batches past its last one (a server that could not as it stopped, or was killed), then opens every room with the new
// editor, as a client that joins it would. For a room the new release cannot open, the old editor rebuilds the document
// from the upload and the log, and writes it into the folder given, to be PUT as the room's new file. See "Upgrading"
// in docs/collaboration.md.
//
//   git worktree add /tmp/release v0.23.1 && (cd /tmp/release && bun install)
//   DATA=./collab-data bun scripts/snapshot-rooms.ts /tmp/release [folder]    # or S3_BUCKET=…, PREFIX as the server has them
//
// Exit code 0: the new release opens every room (that it shows it as the old one did is not compared). 1: a room could not be done, or cannot be opened by the
// new release (each is named, with why and what there is of it; nothing in the store is changed for it).
import { existsSync, mkdirSync, readdirSync, writeFileSync } from 'node:fs'
import { basename, join, resolve } from 'node:path'
import { startCollab } from '../src/collab'
import { docxHost, docxWritten } from '../src/collab/docx-host'
import { CollabHub as NewHub } from '../src/collab/hub'
import type { Batch } from '../src/collab/protocol'
import type { Block } from '../src/core/docx/types'
import { RoomStore as NewStore } from '../src/collab/store'
import { MemoryTransport } from '../src/collab/transport'
import { isNode, local, parseRaw, rootEl, serialize, type RNode } from '../src/core/raw'
import { BlobSource } from '../src/core/source'
import { DocumentClient as NewClient } from '../src/core/worker/client'
import { ZipArchive } from '../src/core/zip'
import { dirStore, s3Store } from './room-storage'

const release = process.argv[2] && resolve(process.argv[2])
const DATA = process.env.DATA
const BUCKET = process.env.S3_BUCKET ?? process.env.AWS_BUCKET
const out = process.argv[3] && resolve(process.argv[3])
if (!release || (!DATA && !BUCKET)) throw new Error('usage: DATA=<folder> (or S3_BUCKET=<bucket>) bun scripts/snapshot-rooms.ts <checkout of the release that served the rooms> [folder for what cannot go over]')

// everything that reads or applies the history for a snapshot is the release's own (the check after is this build's)
const from = <T>(path: string) => import(`${release}/src/${path}`) as Promise<T>
const { RoomStore } = await from<typeof import('../src/collab/store')>('collab/store.ts')
const { CollabHub } = await from<typeof import('../src/collab/hub')>('collab/hub.ts')
const { compact } = await from<typeof import('../src/collab/compact')>('collab/compact.ts')
const { DocumentClient } = await from<typeof import('../src/core/worker/client')>('core/worker/client.ts')

const blobs = BUCKET ? s3Store(BUCKET) : dirStore(DATA!)
const prefix = process.env.PREFIX ?? ''
// (no `keep`: nothing is deleted here)
const store = new RoomStore(blobs, { prefix })
const worker = () => new Worker(`${release}/src/core/worker/worker.ts`, { type: 'module' })
/** as the server and the clients of its rooms open a CSV file: see there */
const dateOrder = (['dmy', 'mdy'] as const).find((o) => o === process.env.DATE_ORDER)
const ownWorker = () => new Worker(join(import.meta.dir, '../src/core/worker/worker.ts'), { type: 'module' })
const RUNNING = 'is a server still running'

/** false: the room had nothing past its snapshot */
async function take(room: string): Promise<boolean> {
  const hub = new CollabHub({ loadLog: (id) => store.load(id) })
  const r = await hub.room(room)
  const head = (await store.head(room))!
  const base = await store.snapshot(room, head.seq, head.epoch)
  const bytes = base && (await store.file(room, base.init ? 0 : head.seq, head.epoch))
  // (before anything else: such a room cannot be opened, whether or not it has batches past its snapshot)
  if (base?.init && !bytes) {
    const at = fileOf(room, head.epoch, head.seq)
    throw new Error(`the upload this room is opened from is gone (a server with KEEP deleted it, a fault since fixed): nobody can open the room. Putting that file back loses nothing; without it, ${at} is the document at batch ${head.seq} of ${r.seq}: see "Upgrading" in docs/collaboration.md`)
  }
  if (r.seq <= head.seq) return false
  if (!base || !bytes) throw new Error(`snapshot ${head.seq} is missing`)
  const batches: Batch[] = r.log.filter((b) => b.seq > head.seq)
  // (the upload keeps its name and type, which say what it is)
  const open = () => DocumentClient.open(base.init || head.seq === 0 ? new File([bytes as BlobPart], head.name, { type: head.type }) : new Blob([bytes as BlobPart]), { worker, dateOrder })
  const client = await open()
  try {
    const snap = await compact(client, { from: base, batches, fresh: open })
    const file = new Uint8Array(await (await client.call('save')).arrayBuffer())
    if (!(await store.save(room, head, { ...snap, sites: r.nextSite }, file))) throw new Error(`the room changed meanwhile: ${RUNNING}?`)
    console.log(`${room}: snapshot @${snap.seq} of ${batches.length} batches`)
    return true
  } finally {
    client.destroy()
  }
}

/** a room's name as one part of a path: no separators, no dots */
const safe = (room: string) => encodeURIComponent(room).replace(/\./g, '%2E')

/** where the store keeps the document of the room's snapshot `seq` */
const fileOf = (room: string, epoch: string, seq: number) => `${prefix}${safe(room)}/${epoch}/snap/${String(seq).padStart(12, '0')}.bin`

/** why this build cannot open the room as it is stored; null: it does, as a client that joins it would */
async function refusal(room: string): Promise<string | null> {
  // (a store of its own, of this build: what is read is what is stored now)
  const now = new NewStore(blobs, { prefix })
  const head = await now.head(room)
  if (!head) return null
  const after = await now.batches(room, head.seq)
  if (after.length) {
    const gap = after.findIndex((b, i) => b.seq !== head.seq + 1 + i)
    if (gap < 0) return `${after.length} batches came after its snapshot: ${RUNNING} on these rooms? Stop it and run this again`
    return `batch ${head.seq + 1 + gap} is missing from its log, and the ${after.length - gap} after it cannot be applied without it: restore it from a backup, or move those segments away and run this again`
  }
  // (nothing but the upload: nothing any build made is held)
  if (!head.seq) return null
  const snap = await now.snapshot(room, head.seq, head.epoch)
  const base = snap && (await now.file(room, snap.init ? 0 : head.seq, head.epoch))
  if (!base) return `snapshot ${head.seq} is missing`
  try {
    const client = await NewClient.open(new File([base as BlobPart], head.name, { type: head.type }), { worker: ownWorker, dateOrder })
    try {
      const host = client.kind === 'docx' ? await docxHost(client) : undefined
      const hub = new NewHub({ loadLog: (id) => now.load(id) })
      const collab = startCollab(client, { transport: new MemoryTransport(hub), room, user: { name: 'check' }, base: head.seq })
      try {
        await new Promise<void>((ok, fail) => {
          const look = () => {
            if (collab.status === 'live') ok()
            else if (collab.status === 'error') fail(new Error(collab.session.error))
          }
          collab.on('status', look)
          look()
        })
        return null
      } finally {
        // (refused, it may still be at work on the document: closed under it, that would be logged as a failed edit)
        await collab.session.idle()
        if (host) await docxWritten(host)
        collab.close()
      }
    } finally {
      client.destroy()
    }
  } catch (e) {
    return (e as Error).message
  }
}

// ---------------------------------------------------------------- what cannot go over

const kids = (n: RNode | undefined, name?: string) => (n?.c ?? []).filter((c): c is RNode => isNode(c) && (!name || local(c.q) === name))
const all = (n: RNode, name: string): RNode[] => kids(n).flatMap((c) => (local(c.q) === name ? [c] : all(c, name)))

/** the parts of a file that hold what it shows, by name */
async function content(file: Blob): Promise<Map<string, string>> {
  const zip = await ZipArchive.open(new BlobSource(file))
  const got = new Map<string, string>()
  for (const { name } of zip.list()) {
    if (/^(word\/document|ppt\/slides\/[^/]+|xl\/worksheets\/[^/]+|xl\/sharedStrings)\.xml$/.test(name)) got.set(name, new TextDecoder().decode(await zip.bytes(name)))
  }
  return got
}

/** null: the two files show the same (ids aside); else the part that differs and where */
async function differs(a: Blob, b: Blob): Promise<string | null> {
  const [x, y] = [await content(a), await content(b)]
  const lines = (s = '') => serialize(rootEl(parseRaw(s || '<a/>'))!).replace(/ w(14)?:(id|date|rsid\w*|paraId|textId)="[^"]*"/g, '').split('>')
  for (const name of new Set([...x.keys(), ...y.keys()])) {
    const [p, q] = [lines(x.get(name)), lines(y.get(name))]
    const at = p.findIndex((l, i) => l !== q[i])
    if (at >= 0 || p.length !== q.length) return `${name} differs at ${JSON.stringify(p.slice(at, at + 3).join('>').slice(0, 120))}`
  }
  return null
}

/** the words of a Word document in order, each with its emphasis (bold, italic, struck through, a link) */
async function words(file: Blob): Promise<[word: string, emphasis: string][]> {
  const xml = (await content(file)).get('word/document.xml')!
  const got: [string, string][] = []
  for (const p of all(rootEl(parseRaw(xml))!, 'p')) {
    let text = ''
    const marks: string[] = []
    const runs = (n: RNode, link: string) => {
      for (const c of kids(n)) {
        if (local(c.q) !== 'r') runs(c, local(c.q) === 'hyperlink' ? 'link ' : link)
        else {
          const on = kids(kids(c, 'rPr')[0]).map((m) => local(m.q))
          const mark = link + ['b', 'i', 'strike'].filter((m) => on.includes(m)).join(' ')
          for (const t of kids(c, 't')) for (const ch of (t.c ?? []).join('')) (text += ch), marks.push(mark.trim())
        }
      }
    }
    runs(p, '')
    let at = 0
    for (const word of text.match(/[\p{L}\p{N}]+/gu) ?? []) {
      const from = text.indexOf(word, at)
      at = from + word.length
      got.push([word, marks[[...text.slice(0, from)].length] ?? ''])
    }
  }
  return got
}

/** the document with every batch of the log applied by the old editor to the upload, as that release shows it */
interface Rebuilt {
  /** what to PUT first; the others beside it */
  files: { name: string; data: Blob }[]
  note: string
}

async function rebuild(head: { epoch: string; name: string; type: string }, upload: Uint8Array, batches: Batch[]): Promise<Rebuilt> {
  const client = await DocumentClient.open(new File([upload as BlobPart], head.name, { type: head.type }), { worker, dateOrder })
  try {
    await compact(client, { batches })
    const saved = await client.call('save')
    const stem = basename(head.name).replace(/\.[^.]*$/, '') || 'document'
    const own = { name: `${stem}.${client.kind}`, data: saved }
    const opened = async (file: { name: string; data: Blob }) => {
      const copy = await NewClient.open(new File([file.data], file.name), { worker: ownWorker, dateOrder })
      try {
        const host = copy.kind === 'docx' ? await docxHost(copy) : undefined
        if (host) await docxWritten(host)
        return { saved: await copy.call('save'), html: !!copy.info.readHtml }
      } finally {
        copy.destroy()
      }
    }
    // (a file that was only opened is saved as it is: what the new release reads of a converted one is its own to say)
    const check = async () => {
      const why = await differs(saved, (await opened(own)).saved)
      return why ? ` The new release does not show it as the old one did: ${why}.` : ''
    }
    if (client.info.imported !== 'markdown') return { files: [own], note: await check() }

    // a Markdown room stays one: the file the old release's own Save writes, when it keeps every word
    const { docxHost: hostOf, docxWritten: written } = await from<typeof import('../src/collab/docx-host')>('collab/docx-host.ts')
    const host = await hostOf(client)
    await written(host)
    const md = await markdownOf(client, host.st.blocks)
    const name = basename(head.name)
    const file = { name, data: new Blob([md]) }
    const now = await opened(file)
    const [shown, read] = [await words(saved), await words(now.saved)]
    const sameAs = (other: typeof read) => shown.length === other.length && shown.every(([w], i) => w === other[i][0])
    if (!sameAs(read)) {
      // (a release before revision 138 shows the HTML of the file as typed: its tags are words to it and none to this
      // one. That the file holds every word is then said by the old release, which reads what it saved)
      if (now.html) {
        const again = await DocumentClient.open(new File([md], name), { worker })
        try {
          await written(await hostOf(again))
          if (sameAs(await words(await again.call('save')))) {
            return {
              files: [file, own],
              note: ` It is Markdown, as the old release saves it, with every word that release showed. The new release reads the HTML in it as HTML, where the old one showed the tags as typed. ${own.name}, beside it, is exactly what was shown (a Word file).`,
            }
          }
        } finally {
          again.destroy()
        }
      }
      const i = shown.findIndex(([w], n) => w !== read[n]?.[0])
      return {
        files: [own, file],
        note: `${await check()} It is a Word file: saved as Markdown (${name}, beside it) the new release would not show the same words (from ${JSON.stringify(shown.slice(Math.max(0, i), i + 6).map(([w]) => w).join(' '))}).`,
      }
    }
    const marked = shown.filter(([, m], i) => m !== read[i][1]).map(([w]) => w)
    return {
      files: [file, own],
      note: ` It is Markdown, as the old release saves it, with the same words as that release showed, not spacing or layout${marked.length ? `; bold, italic or links differ at ${marked.length} (${marked.slice(0, 6).join(', ')})` : ''}. ${own.name}, beside it, is exactly what was shown (a Word file).`,
    }
  } finally {
    client.destroy()
  }
}

/** what the release's own Save writes for a Markdown file */
async function markdownOf(client: Awaited<ReturnType<typeof DocumentClient.open>>, blocks: Block[]): Promise<string> {
  const source = (await client.call('plain.source')) as string
  const { docxToMarkdown, pictureData } = await from<typeof import('../src/react/file/text')>('react/file/text.ts')
  const images = await pictureData(blocks, (t) => client.call('part', t) as Promise<Blob>)
  if (existsSync(`${release}/src/core/markdown/save.ts`)) {
    const { saveMarkdown } = await from<typeof import('../src/core/markdown/save')>('core/markdown/save.ts')
    // (what nobody edited is told by the document the file opens as, where the release's own Save does so)
    const opened = await (client.call('text.reread', source, 'a.md') as Promise<Block[]>).catch(() => undefined)
    return saveMarkdown(source, blocks, images, undefined, opened).text
  }
  // (0.23.1's way, which names the format)
  const { mergeSource } = await from<{ mergeSource: (source: string, format: 'markdown', blocks: Block[], write: (bs: Block[]) => string) => string | null }>('core/plainmerge.ts')
  const write = (bs: Block[]) => docxToMarkdown(bs, images)
  return mergeSource(source, 'markdown', blocks, write) ?? write(blocks)
}

/** the folders this run has written into, as a disk that ignores case tells them apart (the names are percent-encoded: ASCII) */
const used = new Set<string>()

/**
 * Writes a room's files into a folder of its own, and never over a file: two rooms "Report" and "report" are one folder
 * on macOS and Windows. Nor is a folder of an earlier run written into that holds a file of the same name. (Both by
 * the names alone, so the folders are the same on every disk, and can be copied from one to another.)
 */
async function write(room: string, files: Rebuilt['files']): Promise<string> {
  mkdirSync(out!, { recursive: true })
  const there = readdirSync(out!)
  for (let n = 1; ; n++) {
    const dir = safe(room) + (n > 1 ? `~${n}` : '')
    if (used.has(dir.toLowerCase())) continue
    const alike = there.filter((d) => d.toLowerCase() === dir.toLowerCase())
    if (alike.some((d) => files.some((f) => existsSync(join(out!, d, f.name))))) continue
    const paths = files.map((f) => join(out!, dir, f.name))
    mkdirSync(join(out!, dir), { recursive: true })
    for (const [i, f] of files.entries()) writeFileSync(paths[i], new Uint8Array(await f.data.arrayBuffer()), { flag: 'wx' })
    used.add(dir.toLowerCase())
    return paths[0]
  }
}

/** one word of a shell command */
const quoted = (s: string) => `'${s.replaceAll("'", `'\\''`)}'`

/**
 * What there is of a room that cannot go over: written into `out`, or said how to get. `built`: the document can be
 * had whole.
 */
async function rescue(room: string): Promise<{ built: boolean; said: string }> {
  const head = (await store.head(room))!
  const upload = await store.file(room, 0, head.epoch)
  const batches = await store.batches(room, 0, Infinity, head.epoch)
  const gap = batches.findIndex((b, i) => b.seq !== i + 1)
  const lack = !upload ? 'the upload is gone' : gap >= 0 ? `batch ${gap + 1} is missing from the log` : batches.length < head.seq ? 'the log no longer reaches its last snapshot' : ''
  if (lack) {
    if (!head.seq || !(await store.file(room, head.seq, head.epoch))) return { built: false, said: ` It cannot be rebuilt from its log: ${lack}.` }
    const md = /\.(md|markdown)$/i.test(head.name) ? ' A snapshot the old server took of a Markdown room may show the Markdown source, with the edits where that reading put them.' : ''
    return { built: false, said: ` It cannot be rebuilt from its log: ${lack}. ${fileOf(room, head.epoch, head.seq)} is what was saved at batch ${head.seq} (nothing after that batch is in it): look at it before you use it.${md}` }
  }
  try {
    const { files, note } = await rebuild(head, upload!, batches)
    const lost = `PUT it as the room's file once the new server runs, before anyone opens the room (the history of versions is lost)`
    if (!out) return { built: true, said: ` Its log reaches back to the upload: run this again with a folder as second argument to have the document written, with every batch of its log (${batches.length}).` }
    const path = await write(room, files)
    // (the server percent-decodes both names; -T sends no Content-Type, -g takes brackets in a path as they are)
    const curl = `curl -g -T ${quoted(path)} -H ${quoted(`X-File-Name: ${encodeURIComponent(files[0].name)}`)} ${quoted(`http://SERVER/rooms/${encodeURIComponent(room)}/file`)}`
    return { built: true, said: ` Written, with every batch of its log (${batches.length}): ${path}. ${lost}.${note} With the new server's address for SERVER: ${curl}` }
  } catch (e) {
    return { built: false, said: ` It could not be rebuilt from its log: ${(e as Error).message}` }
  }
}

const rooms = (await blobs.list(prefix)).filter((k) => k.endsWith('/head.json')).map((k) => decodeURIComponent(k.slice(prefix.length, -'/head.json'.length)))
let done = 0
const left: string[] = []
const refused: string[] = []
for (const room of rooms) {
  let taken = false
  let failed: string | undefined
  let why: string | null = null
  try {
    taken = await take(room)
    why = await refusal(room)
  } catch (e) {
    failed = (e as Error).message
  }
  if (failed === undefined && why === null) {
    done += taken ? 1 : 0
    continue
  }
  const reason = failed ?? why!
  // (a room that is being written to: nothing to say of it until the server is stopped)
  const got = reason.includes(RUNNING) ? undefined : await rescue(room).catch(() => undefined)
  ;(failed !== undefined && !got?.built ? left : refused).push(room)
  console.error(`${room}: ${reason}${got?.said ? `${/[.?]$/.test(reason) ? '' : '.'}${got.said}` : ''}`)
}
const named = (list: string[]) => (list.length ? ` (${list.join(', ')})` : '')
console.log(`${rooms.length} rooms: ${done} snapshots taken, ${rooms.length - done - left.length - refused.length} had one, ${left.length} could not be done${named(left)}, ${refused.length} cannot be opened by the new release${named(refused)}`)
process.exit(left.length || refused.length ? 1 : 0)
