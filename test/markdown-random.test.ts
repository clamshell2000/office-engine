/**
 * Random edits of random Markdown files, saved and read back: what the saved file says otherwise than the page is named
 * in the message, a file saved unedited keeps its bytes, and undone it is the file again. `MD_SEEDS=5000` for a longer
 * hunt; a seed that fails is told with its file and its edits.
 */
import { describe, expect, test } from 'bun:test'
import { key, nothing, unitsOfDoc, unitsOfSource } from '../src/core/markdown/held'
import { saveMarkdown } from '../src/core/markdown/save'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { pictureData } from '../src/react/file/text'
import { load } from './docx-table-harness'

async function open(md: string) {
  const d = await load(new File([md], 'a.md'))
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  return d
}
type D = Awaited<ReturnType<typeof open>>

/** every paragraph with its path, in the cells of tables too */
const all = (d: D): [string, any][] =>
  d.st.blocks.flatMap((b: any, i: number): [string, any][] =>
    b.t === 'p' ? [[String(i), b]] : b.t === 'tbl' ? b.rows.flatMap((r: any, y: number) => r.cells.flatMap((c: any, x: number) => c.blocks.map((p: any, k: number) => [`${i}.${y}.${x}.${k}`, p]))) : [],
  )
const tx = (p: any) => runsText(p.runs as RRun[])
const sel = (d: D, pa: string, a: number, b = a): Sel => {
  const s = { a: { pa, o: a }, f: { pa, o: b } }
  d.ed.input.lastSel = s
  return s
}

async function save(md: string, d: D) {
  await d.settle()
  return saveMarkdown(md, d.st.blocks, await pictureData(d.st.blocks, (t) => d.client.call('part', t) as Promise<Blob>))
}

// ---------------------------------------------------------------- files

let seed = 1
const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
const pick = <T>(a: T[]) => a[rnd(a.length)]
let made = 0
const w = () => `w${(made++).toString(36)}`
const ws = () => Array.from({ length: 1 + rnd(3) }, w).join(' ')
const inline = () => pick([ws, ws, ws, () => `**${w()}** ${w()}`, () => `${w()} *${w()} ${w()}*`, () => `*${ws()} **${w()}** ${w()}*`, () => `\`${w()}\` ${w()}`, () => `$${w()}$ ${w()}`, () => `[${w()}](http://e.com/${w()})`, () => `![${w()}](p.png)`, () => `~~${w()}~~ ${w()}`, () => `[${w()}][r] ${w()}`, () => `${w()} <sub>${w()}</sub>`, () => `${w()}<sup>${w()}</sup> <kbd>${w()}</kbd>`, () => `${ws()}\n${ws()}\n${ws()}`, () => `${w()}[^n] ${w()}`, () => `<a href="x/${w()}">${w()}</a> ${w()}`])()
const list = (): string => {
  const kind = pick(['-', '*', '1.', '1)', '7.', 'task', 'all1'])
  const loose = !rnd(6)
  const item = (i: number, depth: number): string => {
    const mark = kind === 'task' ? '-' : kind === 'all1' ? '1.' : /\d/.test(kind) ? `${parseInt(kind) + i}${kind.slice(-1)}` : kind
    const c = ' '.repeat(mark.length + 1)
    const sub = depth < 2 && !rnd(3) ? '\n' + Array.from({ length: 1 + rnd(2) }, (_, j) => item(j, depth + 1)).join('\n').replace(/^/gm, c) : ''
    const more = pick(['', '', '', `\n${c}${ws()}`, `\n\n${c}${ws()}`, `\n\n${c}\`\`\`\n${c}${w()}\n${c}\`\`\``, `\n\n${c}| ${w()} |\n${c}|---|\n${c}| ${w()} |`, `\n\n${c}$$\n${c}${w()}\n${c}$$`, `\n\n${c}> ${ws()}`])
    return `${mark} ${kind === 'task' ? `[${pick([' ', 'x'])}] ` : ''}${inline()}${more}${sub}`
  }
  return Array.from({ length: 1 + rnd(3) }, (_, i) => item(i, 0)).join(loose ? '\n\n' : '\n')
}
const block = () =>
  pick([
    list, list, list, inline, inline,
    () => `${ws()}\n${ws()}`,
    () => `${'#'.repeat(1 + rnd(6))} ${inline()}`,
    () => `${ws()}\n===`,
    () => `> ${inline()}`,
    () => `> ${ws()}\n${ws()}`,
    () => `> ${list().replace(/\n/g, '\n> ')}`,
    () => `| ${w()} | ${w()} |\n|---|--:|\n| ${inline()} | ${w()} |`,
    () => '```js\n' + ws() + '\n```',
    () => `    ${ws()}`,
    () => `$$\n${w()}\n$$`,
    () => `${ws()}\n$$\n${w()}\n$$\n${ws()}`,
    () => '---',
    () => '---',
    () => '***',
    () => `<!-- ${w()} -->`,
    () => `<div>\n${ws()}\n</div>`,
    () => `<div align="center">\n\n${ws()}\n\n</div>`,
    () => `<img src="a.png" alt="${w()}">`,
    () => `[x]: ${ws()}`,
    () => `- - ${inline()}\n  - ${w()}`,
  ])()
function file(): string {
  const front = !rnd(6) ? '---\ntitle: x\n---\n\n' : ''
  let md = front + Array.from({ length: 1 + rnd(6) }, block).join('\n\n') + '\n'
  if (md.includes('][r]')) md += '\n[r]: http://e.com/r "R"\n'
  if (md.includes('[^n]')) md += '\n[^n]: note\n'
  if (!rnd(5)) md = md.replace(/\n/g, '\r\n')
  if (!rnd(8)) md = md.replace(/\r?\n$/, '')
  if (!rnd(12)) md = '\uFEFF' + md
  return md
}


// ---------------------------------------------------------------- edits

const data = () => { const h = new Map<string, string>(); return { setData: (k: string, v: string) => void h.set(k, v), getData: (k: string) => h.get(k) ?? '', clearData: () => h.clear(), get types() { return [...h.keys()] }, files: [], items: [] } as unknown as DataTransfer }
const clips: DataTransfer[] = []
async function fragments() {
  for (const src of ['---\n\nx\n', '$$\nE\n$$\n', '```\ncode\n```\n', '- a\n  - b\n', '# h\n\npara\nmore\n', '> q\n', '<div>\nhi\n</div>\n', '***see** it*\n', '| a |\n|---|\n| b |\n']) {
    const d = await open(src)
    const c = data()
    const a = all(d)
    const s = { a: { pa: String(0), o: 0 }, f: { pa: a.at(-1)![0], o: tx(a.at(-1)![1]).length } }
    if (d.st.blocks[0].t === 'p') { d.ed.input.lastSel = s; d.ed.copy(s, c, false); clips.push(c) }
    d.close()
  }
}

type Log = string[]
async function op(d: D, log: Log) {
  const paras = all(d)
  if (!paras.length) return
  const [pa, p] = pick(paras)
  const text = tx(p)
  const o = rnd(3) === 0 ? 0 : rnd(3) === 0 ? text.length : rnd(text.length + 1)
  const o2 = o + rnd(text.length - o + 1)
  const kind = pick(['type', 'type', 'type', 'enter', 'enter', 'bksp', 'bksp', 'del', 'delsel', 'mark', 'mark', 'link', 'table', 'paste', 'paste', 'cut', ...(rnd(4) ? [] : ['look'])])
  const caretAt = (a: number, b = a, pp = pa) => sel(d, pp, a, b)
  if (kind === 'type') {
    const t = pick(['x', ' more', '*', '**', '_', '`', '# ', '- ', '1. ', '[a](b)', '$', '|', '<b>', '---', '===', '2. ', '> ', '    ', '[x]: y', '<div>', '\\'])
    log.push(`type ${pa}@${o} ${JSON.stringify(t)}`)
    opInsert(d.ed, caretAt(o), t)
  } else if (kind === 'enter') { log.push(`enter ${pa}@${o}`); opEnter(d.ed, caretAt(o)) }
  else if (kind === 'bksp') { const at_ = rnd(3) ? 0 : o; log.push(`bksp ${pa}@${at_}`); opBackspace(d.ed, caretAt(at_)) }
  else if (kind === 'del') { const at_ = rnd(2) ? text.length : o; log.push(`del ${pa}@${at_}`); opDeleteForward(d.ed, caretAt(at_)) }
  else if (kind === 'delsel' || kind === 'cut') {
    const j = Math.min(paras.length - 1, paras.findIndex((x) => x[0] === pa) + rnd(3))
    const [pb, q] = paras[j]
    const b = pb === pa ? o2 : rnd(tx(q).length + 1)
    const s = { a: { pa, o }, f: { pa: pb, o: b } }
    d.ed.input.lastSel = s
    if (kind === 'delsel') { log.push(`delete ${pa}@${o}..${pb}@${b}`); opDelete(d.ed, s) }
    else {
      const c = data()
      if (!d.ed.copy(s, c, true)) return
      await d.settle()
      const [to, t] = pick(all(d))
      const at_ = rnd(tx(t).length + 1)
      log.push(`cut ${pa}@${o}..${pb}@${b} paste ${to}@${at_}`)
      d.ed.pasteRich(sel(d, to, at_), c)
      await Bun.sleep(1)
    }
  } else if (kind === 'mark') {
    if (o === o2) return
    const m = pick(['b', 'b', 'i', 'i', 'strike'])
    log.push(`mark ${m} ${pa}@${o}..${o2}`)
    caretAt(o, o2)
    d.ed.toggle(m as 'b')
  } else if (kind === 'link') {
    if (o === o2) return
    log.push(`link ${pa}@${o}..${o2}`)
    await d.ed.setLink('https://e.com/y', caretAt(o, o2))
  } else if (kind === 'table') {
    if (pa.includes('.')) return
    log.push(`table ${pa}@${o}`)
    caretAt(o)
    d.ed.insertTable(2, 2)
  } else if (kind === 'paste') {
    const n = rnd(clips.length)
    log.push(`paste#${n} ${pa}@${o}`)
    d.ed.pasteRich(caretAt(o), clips[n])
    await Bun.sleep(1)
  } else {
    const l = pick(['underline', 'color', 'align'])
    if (o === o2) return
    log.push(`${l} ${pa}@${o}..${o2}`)
    caretAt(o, o2)
    if (l === 'underline') d.ed.toggle('u')
    else if (l === 'color') d.ed.setColor('#ff0000')
    else d.ed.setPara({ align: 'center' }, { align: 'center' })
  }
  await d.settle()
}

// ---------------------------------------------------------------- the two pages

const norm = (units: any[]) => units.filter((u) => !nothing(u)).flatMap((u) => {
  const flat = (rs: any[]) => rs.map((r) => (r.pic !== undefined ? { ...r, pic: 1 } : r))
  const v = u.k === 'text' ? { ...u, runs: flat(u.runs) } : u.k === 'table' ? { ...u, rows: u.rows.map((r: any) => r.map(flat)) } : u
  return u.ruled ? [key(v), key({ k: 'rule', q: u.q, depth: u.depth } as any)] : [key(v)]
})

/** what each paragraph says, a character at a time: its text, and what of its look a file holds */
const says = (d: D) =>
  all(d)
    .map(([, p]) =>
      (p.runs as any[])
        .map((r) => (r.t === 'text' ? [...r.text].map((c: string) => (/\s/.test(c) ? ' ' : `${c}${+!!r.s.i}${+!!r.s.strike}${r.href ?? ''}`)).join('') : '\uFFFC'))
        .join('')
        // (a header's cells and a heading are bold by their style, and no space stands beside a formula on its own lines)
        .replace(/ *(\uFFFC) */g, '$1')
        .trim(),
    )
    .filter(Boolean)

/** what is wrong with seed `s`; undefined: nothing */
async function run(s: number): Promise<string | undefined> {
  seed = s * 7919 + 13
  made = 0
  rnd(10)
  const md = file()
  const log: Log = []
  const told = (what: string, out: string) => `seed ${s}, ${what}: ${JSON.stringify(md)} ${log.join(' ; ')} -> ${JSON.stringify(out)}`
  const d = await open(md)
  try {
    const clean = await save(md, d)
    if (clean.text !== md) return told('unedited, other bytes', clean.text)
    for (let i = 1 + rnd(4); i > 0; i--) await op(d, log)
    const { text, lost } = await save(md, d)
    const read = unitsOfSource(md)
    const want = norm(unitsOfDoc(d.st.blocks, new Map(), new Map(), read.notes))
    const got = unitsOfSource(text).units
    // (a block of HTML is one thing of a file, whose paragraphs the units of the document do not tell apart: those are
    // compared with the document the saved text opens as)
    if ([...read.units, ...got].some((u) => u.k === 'html')) {
      const again = await open(text)
      const differs = JSON.stringify(says(again)) !== JSON.stringify(says(d))
      again.close()
      if (!lost.length && differs) return told('a loss not named', text)
    } else if (!lost.length && JSON.stringify(want) !== JSON.stringify(norm(got))) return told('a loss not named', text)
    if ((await save(md, d)).text !== text) return told('saved twice, two texts', text)
    for (let i = 0; i < 20; i++) {
      d.ed.undo()
      await d.settle()
    }
    const undone = await save(md, d)
    if (undone.text !== md) return told('undone, other bytes', undone.text)
    return undefined
  } catch (e) {
    return told('threw', String((e as Error).stack).slice(0, 600))
  } finally {
    d.close()
  }
}

describe('random edits of random files', () => {
  test('what a save does not keep is named', async () => {
    await fragments()
    const bad: string[] = []
    const seeds = Number(process.env.MD_SEEDS ?? 250)
    for (let s = 1; s <= seeds; s++) {
      const found = await run(s)
      if (found) bad.push(found)
    }
    expect(bad.slice(0, 5)).toEqual([])
  }, 600_000)
})
