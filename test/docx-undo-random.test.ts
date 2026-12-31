/**
 * One person's random edits in made-up documents of paragraphs, tables, fields, links, controls, breaks and tracked
 * changes: Undo of all of them gives back the text and the saved file, to the byte, and Redo what was there last, which
 * the file saved then shows too.
 * More of them: SEEDS=1000 STEPS=30 bun test test/docx-undo-random.test.ts
 */
import { afterEach, expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import type { DocxEditor } from '../src/react/docx/DocxEditor'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { plen, type Pos, type RRun, type Sel } from '../src/react/edit/rich'
import { docxToText } from '../src/react/file/text'
import { clients, commentParts, field, open, openBlob, p, rangeEnd, rangeStart, run, sdt } from './docx-holds'

afterEach(() => clients.splice(0).forEach((c) => c.destroy()))

/** numbers in [0, n), the same ones for a seed */
const numbers = (seed: number) => (n: number) => {
  seed = (seed + 0x6d2b79f5) | 0
  let t = Math.imul(seed ^ (seed >>> 15), 1 | seed)
  t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
  return ((t ^ (t >>> 14)) >>> 0) % n
}

/** `held`: with content controls around paragraphs, and fields of more than a letter to be cut */
function body(rnd: (n: number) => number, held = false) {
  let k = 0
  const words = () => Array.from({ length: 1 + rnd(4) }, () => ['some', 'text', 'later', 'name', 'city', 'of'][rnd(6)] + k++).join(' ')
  const changed = (tag: string, inner: string) => `<w:${tag} w:id="${++k + 900}" w:author="Ann" w:date="2026-01-01T00:00:00Z">${inner}</w:${tag}>`
  const piece = (): string => {
    const kind = rnd(14)
    if (kind < 4) return run(words() + ' ', ['', '<w:b/>', '<w:i/>', '<w:color w:val="FF0000"/>'][rnd(4)])
    if (kind === 4) return held ? field('DATE \\@ "d MMMM yyyy"', run(`${words()} 2026`)) : field('PAGE', run('3'))
    if (kind === 5) return `<w:hyperlink w:anchor="m1">${run(words())}</w:hyperlink>`
    if (kind === 6) return sdt(`<w:alias w:val="c${k++}"/><w:text/>`, run(words()))
    if (kind === 7) return `<w:bookmarkStart w:id="${++k + 50}" w:name="b${k}"/>${run(words())}<w:bookmarkEnd w:id="${k + 50}"/>`
    if (kind < 10) return `<w:r><w:${kind === 8 ? 'br' : 'tab'}/></w:r>${run(words())}`
    if (kind === 10) return changed('ins', run(words()))
    if (kind === 11) return changed('del', `<w:r><w:delText xml:space="preserve">${words()}</w:delText></w:r>`)
    if (kind === 12) return `<w:r><w:br w:type="page"/></w:r>${run(words())}`
    return `<w:smartTag w:uri="u" w:element="e">${run(words())}</w:smartTag>`
  }
  const par = () => p(['', '<w:pPr><w:jc w:val="center"/></w:pPr>'][rnd(2)], ...Array.from({ length: rnd(4) }, piece))
  const cell = () => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${par()}${rnd(3) ? '' : par()}</w:tc>`
  const table = () => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${Array.from({ length: 1 + rnd(3) }, () => `<w:tr>${cell()}${cell()}</w:tr>`).join('')}</w:tbl>`
  const n = 3 + rnd(6)
  const at = rnd(n)
  const blocks = Array.from({ length: n }, (_, i) => (i === at ? p(run('A '), rangeStart(), run(`word${k++}`), rangeEnd(), run(' more')) : rnd(5) ? par() : table()))
  // (one to three of them at a time)
  for (let i = 0; held && i < blocks.length; i++) if (!rnd(3)) blocks.splice(i, 0, sdt(`<w:id w:val="${++k}"/>${rnd(2) ? '<w:text w:multiLine="1"/>' : ''}`, blocks.splice(i, 1 + rnd(3)).join('')))
  return blocks.join('') + p(run('End'))
}

const clipboard = () => {
  const data = new Map<string, string>()
  return { files: [], items: [], types: [], setData: (k: string, v: string) => data.set(k, v), getData: (k: string) => data.get(k) ?? '' } as unknown as DataTransfer
}

/** the paragraphs that can be edited, those in cells too */
function places(ed: DocxEditor, blocks: Block[], pre = ''): string[] {
  return blocks.flatMap((b, i) => (b.t === 'p' ? (ed.para(pre + i) ? [pre + i] : []) : b.t === 'tbl' ? b.rows.flatMap((r, ri) => r.cells.flatMap((c, ci) => places(ed, c.blocks, `${pre}${i}.${ri}.${ci}.`))) : []))
}

async function check(seed: number, steps: number, held = false) {
  const rnd = numbers(seed)
  const { ed, st, client } = await open(body(rnd, held), commentParts())
  const settle = async () => {
    while (ed.busy) await new Promise((r) => setTimeout(r, 1))
    await new Promise((r) => setTimeout(r, 1))
  }
  const file = async () => (await client.call('save')) as Blob
  const xml = async () => (await ZipArchive.open(new BlobSource(await file()))).text('word/document.xml')
  const text = () => docxToText(st.blocks)
  const log = [`seed ${seed}${held ? ' held' : ''}`]
  const opened = { text: text(), xml: await xml() }
  if (!rnd(3)) {
    ed.tracking = true
    log.push('tracked')
  }
  /** a word letter by letter, as it is typed: each where the one before left the caret */
  const type = (sel: Sel, word: string) => {
    for (const c of word) {
      ed.input.lastSel = sel
      opInsert(ed, sel, c)
      const at = (ed as unknown as { pendingSel: Sel | null }).pendingSel?.f
      if (!at) return
      sel = { a: at, f: at }
    }
  }
  let clip: DataTransfer | undefined
  for (let i = 0; i < steps; i++) {
    const all = places(ed, st.blocks)
    const spot = (pa = all[rnd(all.length)]): Pos => ({ pa, o: rnd(plen(ed.para(pa)!.runs as RRun[]) + 1) })
    const a = spot()
    const b = rnd(3) ? spot(a.pa) : spot()
    const caret = { a, f: a }
    const sel = a.pa === b.pa && a.o > b.o ? { a: b, f: a } : { a, f: b }
    const [name, at, act] = (
      [
        ['type', caret, () => type(caret, 'zed ')],
        ['type over', sel, () => type(sel, 'over ')],
        ['type over', sel, () => type(sel, 'over ')],
        ['Enter', caret, () => opEnter(ed, caret)],
        ['Backspace', caret, () => opBackspace(ed, caret)],
        ['Delete', caret, () => opDeleteForward(ed, caret)],
        ['delete', sel, () => opDelete(ed, sel)],
        ['cut', sel, () => ed.copy(sel, (clip = clipboard()), true)],
        ['copy', sel, () => ed.copy(sel, (clip = clipboard()), false)],
        ['paste', caret, () => clip && ed.pasteRich(caret, clip)],
        ['paste over', sel, () => clip && ed.pasteRich(sel, clip)],
        ['Undo', undefined, () => ed.canUndo && ed.undo()],
      ] as [string, Sel | undefined, () => unknown][]
    )[rnd(12)]
    log.push(at ? `${name} ${at.a.pa}:${at.a.o}-${at.f.pa}:${at.f.o}` : name)
    act()
    await settle()
  }
  const all = async (way: 'undo' | 'redo') => {
    for (let n = 0; n < 500 && (way === 'undo' ? ed.canUndo : ed.canRedo); n++) {
      ed[way]()
      await settle()
    }
  }
  const what = log.join('; ')
  await all('redo')
  const last = text()
  await all('undo')
  expect(text(), what).toBe(opened.text)
  expect(await xml(), what).toBe(opened.xml)
  await all('redo')
  expect(text(), what).toBe(last)
  expect(docxToText((await openBlob(await file())).st.blocks), what).toBe(last)
  clients.splice(0).forEach((c) => c.destroy())
}

const SEEDS = Number(process.env.SEEDS ?? 60)
const STEPS = Number(process.env.STEPS ?? 10)
test(`${SEEDS} random documents: Undo of everything gives the file back, Redo the last text`, async () => {
  for (let seed = Number(process.env.FROM ?? 1), end = seed + SEEDS; seed < end; seed++) await check(seed, STEPS)
}, 600_000)

test(`${SEEDS} more with content controls around paragraphs`, async () => {
  for (let seed = Number(process.env.FROM ?? 1), end = seed + SEEDS; seed < end; seed++) await check(seed, STEPS, true)
}, 600_000)
