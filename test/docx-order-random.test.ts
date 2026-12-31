/**
 * The saved file holds the text in the order the page shows it, whatever was typed, broken over pages, deleted and
 * decided on in documents with tables and page breaks (#1535).
 * More of them: SEEDS=2000 bun test test/docx-order-random.test.ts
 */
import { expect, test } from 'bun:test'
import type { Block } from '../src/core/docx/types'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { plen, type RRun, type Sel } from '../src/react/edit/rich'
import { Rng } from './collab-fuzz-lib'
import { bareDocx } from './docx-builder'
import { load } from './docx-table-harness'

type Doc = Awaited<ReturnType<typeof load>>

const p = (...texts: string[]) => `<w:p>${texts.map((x) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`).join('<w:r><w:br w:type="page"/></w:r>')}</w:p>`

/** the text of the paragraphs, `|` between the parts of one that a page break cuts */
function said(blocks: Block[]): string {
  let out = ''
  let pid: number | undefined
  for (const b of blocks) {
    if (b.t === 'p') out += (b.pid !== undefined && b.pid === pid ? '|' : '\n') + b.runs.map((r) => (r.t === 'text' ? r.text : '^')).join('')
    else if (b.t === 'tbl') out += `\n[${b.rows.map((r) => r.cells.map((c) => said(c.blocks)).join(' ; ')).join(' / ')}]`
    pid = b.t === 'p' ? b.pid : undefined
  }
  return out
}

const places = (blocks: Block[], at = ''): { pa: string; n: number }[] =>
  blocks.flatMap((b, i) =>
    b.t === 'tbl' ? b.rows.flatMap((r, ri) => r.cells.flatMap((c, ci) => places(c.blocks, `${at}${i}.${ri}.${ci}.`))) : b.t === 'p' ? [{ pa: at + i, n: plen(b.runs as RRun[]) }] : [],
  )

const ACTS: Record<string, (d: Doc, sel: Sel, caret: Sel, rng: Rng) => unknown> = {
  type: (d, _, caret) => opInsert(d.ed, caret, 'NEW'),
  enter: (d, _, caret) => opEnter(d.ed, caret),
  break: (d, _, caret) => ((d.ed.input.lastSel = caret), d.ed.insertPageBreak()),
  backspace: (d, _, caret) => opBackspace(d.ed, caret),
  forward: (d, _, caret) => opDeleteForward(d.ed, caret),
  delete: (d, sel) => opDelete(d.ed, sel),
  accept: (d) => d.ed.review(true),
  reject: (d) => d.ed.review(false),
  undo: (d) => d.ed.undo(),
  track: (d, _s, _c, rng) => d.ed.setTracking(rng.chance(0.7)),
}
/** (page breaks and decisions twice as often) */
const NAMES = ['type', 'enter', 'break', 'break', 'backspace', 'forward', 'delete', 'accept', 'reject', 'accept', 'reject', 'undo', 'track']

async function check(seed: number): Promise<string | undefined> {
  const rng = new Rng(seed)
  const words = () => rng.pick(['alpha', 'beta gamma', 'delta', 'one two three', 'x'])
  let body = ''
  for (let i = rng.range(2, 5); i--; ) {
    if (!rng.chance(0.3)) body += rng.chance(0.3) ? p(words(), words()) : p(words())
    else body += `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${`<w:tr>${`<w:tc><w:tcPr/>${p(words())}</w:tc>`.repeat(2)}</w:tr>`.repeat(rng.range(1, 2))}</w:tbl>`
  }
  const d = await load(await bareDocx(body + p('end')))
  d.ed.setTracking(true)
  const steps: string[] = []
  try {
    for (let k = 0; k < 12; k++) {
      const all = places(d.blocks).filter((x) => d.ed.para(x.pa))
      const i = rng.int(all.length)
      const j = Math.min(all.length - 1, i + (rng.chance(0.5) ? 0 : rng.range(1, 4)))
      const at = (x: { pa: string; n: number }) => ({ pa: x.pa, o: rng.chance(0.4) ? 0 : rng.chance(0.4) ? x.n : rng.int(x.n + 1) })
      const [a, f] = [at(all[i]), at(all[j])]
      const sel = i === j && a.o > f.o ? { a: f, f: a } : { a, f }
      const name = rng.pick(NAMES)
      steps.push(`${name} ${JSON.stringify(sel)}`)
      d.ed.input.lastSel = sel
      ACTS[name](d, sel, { a, f: a }, rng)
      await d.settle()
      const page = said(d.blocks)
      const again = await d.reopen()
      const file = said(again.blocks)
      again.close()
      if (file !== page) return `seed ${seed}, step ${k + 1}\npage ${JSON.stringify(page)}\nfile ${JSON.stringify(file)}\n${steps.join('\n')}`
    }
  } finally {
    d.close()
  }
}

test('the saved file has the text in the order of the page', async () => {
  // (those around one that failed)
  const [from, to] = process.env.SEEDS ? [1, Number(process.env.SEEDS)] : [541, 600]
  for (let seed = from; seed <= to; seed++) expect(await check(seed)).toBeUndefined()
}, 600_000)
