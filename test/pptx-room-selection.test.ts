/** What is selected in the text of a slide while others write in it (#1457): it stays on its text, and theirs is no part of it */
import { describe, expect, test } from 'bun:test'
import { readFileSync } from 'node:fs'
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate'
import type { SlideModel } from '../src/core/pptx/types'
import type { DocumentClient } from '../src/core/worker/client'
import { Engine } from '../src/core/worker/engine'
import type { Sel } from '../src/react/edit/rich'
import { PptxEditor } from '../src/react/pptx/PptxEditor'
import { Rng } from './collab-fuzz-lib'

const SAMPLE = unzipSync(new Uint8Array(readFileSync(`${import.meta.dir}/../playground/public/samples/sample.pptx`)))

/** an editor in a box of these lines; `theirs(lines)`: the box as a collaborator left it */
async function open(lines: string[]) {
  const z = { ...SAMPLE }
  const shape = `<p:sp><p:nvSpPr><p:cNvPr id="900" name="L"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="5000000" cy="4000000"/></a:xfrm></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/>${lines.map((l) => `<a:p>${l && `<a:r><a:rPr lang="en-US"/><a:t>${l}</a:t></a:r>`}</a:p>`).join('')}</p:txBody></p:sp>`
  z['ppt/slides/slide1.xml'] = strToU8(strFromU8(z['ppt/slides/slide1.xml']).replace('</p:spTree>', shape + '</p:spTree>'))
  const engine = new Engine(() => {})
  await engine.open(new Blob([zipSync(z) as BlobPart]), { name: 'a.pptx' })
  const editor = new PptxEditor({ call: (m: string, ...a: unknown[]) => engine.call(m as 'save', a) } as unknown as DocumentClient)
  const model = (await engine.call('pptx.slide', [0])) as SlideModel
  const textIn = (m: SlideModel) => m.els.flatMap((e) => (e.t === 'shape' && e.sid === 900 && e.text ? [e.text] : []))[0]
  const look = textIn(model).paras.find((p) => p.runs.length)!
  editor.begin(0, 900, textIn(model))
  const theirs = (now: string[]) => {
    const m = structuredClone(model)
    textIn(m).paras = now.map((text) => ({ ...structuredClone(look), runs: text ? [{ ...look.runs[0], text }] : [] }))
    editor.incoming(m)
  }
  return { editor, theirs }
}

/** lines with the selection in them: from `[` to `]`, with the caret at `|` when that is its start; a caret: `|` alone */
function read(marked: string): { lines: string[]; sel: Sel } {
  const at = (sign: string) => {
    const before = marked.slice(0, marked.indexOf(sign)).replace(/[[\]|]/g, '').split('\n')
    return { pa: String(before.length - 1), o: before.at(-1)!.length }
  }
  const [a, b] = marked.includes('[') ? [at('['), at(']')] : [at('|'), at('|')]
  return { lines: marked.replace(/[[\]|]/g, '').split('\n'), sel: marked.includes('[|') ? { a: b, f: a } : { a, f: b } }
}
function shown(lines: string[], { a, f }: Sel): string {
  const place = (p: Sel['a']) => lines.slice(0, Number(p.pa)).reduce((n, l) => n + l.length + 1, 0) + p.o
  const text = lines.join('\n')
  const [p, q] = [place(a), place(f)]
  if (p === q) return `${text.slice(0, p)}|${text.slice(p)}`
  const [from, to] = [Math.min(p, q), Math.max(p, q)]
  return `${text.slice(0, from)}[${q < p ? '|' : ''}${text.slice(from, to)}]${text.slice(to)}`
}

// what is selected at first, then the box after each thing another person did, with the selection it must have
const cases: Record<string, string[]> = {
  'a line added right above it': ['One\n[Two]\nThree', 'One\n\n[Two]\nThree', 'One\nabove\n[Two]\nThree'],
  'the line and its text at once': ['One\n[Two]\nThree', 'One\nabove\n[Two]\nThree'],
  'selected backwards': ['One\n[|Two]\nThree', 'One\nabove\n[|Two]\nThree'],
  'a line added right below it': ['One\n[Two]\nThree', 'One\n[Two]\n\nThree', 'One\n[Two]\nbelow\nThree'],
  'the line break after it is selected too, and a line is added below': ['One\n[Two\n]Three', 'One\n[Two\n]below\nThree'],
  'words at its start and at its end': ['One\n[Two]\nThree', 'One\nnew [Two]\nThree', 'One\nnew [Two] more\nThree'],
  'a line above and a line below at once': ['One\n[Two]\nThree', 'One\nabove\n[Two]\nbelow\nThree'],
  'a line above it and a word changed in it, at once': ['One\n[Two old words]\nThree', 'One\nabove\n[Two new words]\nThree'],
  'a word changed in it and a line below, at once': ['One\n[Two old words]\nThree', 'One\n[Two new words]\nbelow\nThree'],
  'its first letter deleted and a line added below, at once': ['One\n[Second]\nThree', 'One\n[econd]\nbelow\nThree'],
  'letters of it deleted, and a line above, at once': ['One\n[Second 😀 words]', 'One\nnew\n[Secon 😀 words]'],
  'words in it': ['One\n[Two words]\nThree', 'One\n[Two more words]\nThree'],
  'Enter in it': ['One\n[Two words]\nThree', 'One\n[Two\n words]\nThree'],
  'the first line, and one above it': ['[One]\nTwo', 'zero\n[One]\nTwo'],
  'all of it, and lines above and below': ['[One\nTwo]', 'zero\n[One\nTwo]', 'zero\n[One\nTwo]\nthree'],
  'a line above that begins as it does': ['One\n[Two]\nThree', 'One\nTwice\n[Two]\nThree'],
  'a line break alone': ['One[\n]Two', 'Zero\nOne[\n]Two'],
  'the first half of it deleted with what is before': ['One two [three four] five', 'One [four] five'],
  'the end of it written over with what is after': ['One abc[def]ghi', 'One abc[d]XYi'],
  // (none of it is left: what stands there now is theirs)
  'its line deleted': ['One\n[Two]\nThree', 'One\n|Three'],
  'its text written over': ['One\n[Two]\nThree', 'One\n|N\nThree', 'One\n|New\nThree'],
  'a caret at the start of a line, and one added above': ['One\n|Two', 'One\n\n|Two', 'One\nabove\n|Two'],
  'a caret at the start of the first line': ['|One', 'zero\n|One'],
  'a caret at the start of a line, and a word typed there': ['One\n|Two', 'One\n|new Two'],
  'a caret at the end of a line, and one added below': ['One|\nTwo', 'One|\nbelow\nTwo'],
  'a caret in an empty line, and one added below': ['One\n|\nTwo', 'One\n|\n\nTwo', 'One\n|\nbelow\nTwo'],
  'a caret within a word': ['One\nTw|o', 'One\nabove\nTw|o'],
}
describe('another person writes in the box', () => {
  for (const [name, [first, ...then]] of Object.entries(cases))
    test(name, async () => {
      const { lines, sel } = read(first)
      const { editor, theirs } = await open(lines)
      editor.input.lastSel = sel
      for (const next of then) {
        const to = read(next).lines
        theirs(to)
        expect(shown(to, editor.input.lastSel!)).toBe(next)
      }
      editor.end()
    })
})

test('random edits of others, one or two at a time: the same letters stay selected, and what is put in beside them is not', async () => {
  let next = 0x4e00
  // (each letter once: the text tells where each went)
  const fresh = (n: number) => String.fromCharCode(...Array.from({ length: n }, () => next++))
  const { editor, theirs } = await open(['x'])
  const seen = new Set<string>()
  const rounds = Number(process.env.OE_ROUNDS ?? 400)
  for (let seed = 1; seed <= rounds; seed++) {
    // (words of letters; or signs, each a word of its own, where two changes at once can be told apart)
    const signs = seed % 2 === 0
    next = signs ? 0x2500 : 0x4e00
    const rng = new Rng(seed * 7919 + 3)
    let text = Array.from({ length: 1 + rng.int(4) }, () => fresh(1 + rng.int(6))).join('\n')
    // (as often as not a whole line or more: its ends are where lines are put in)
    const starts = [0, ...[...text].flatMap((c, i) => (c === '\n' ? [i + 1] : []))]
    const ends = [...[...text].flatMap((c, i) => (c === '\n' ? [i] : [])), text.length]
    let [a, b] = rng.chance(0.5) ? [starts[rng.int(starts.length)], ends[rng.int(ends.length)]] : [rng.int(text.length), 1 + rng.int(text.length)]
    if (a >= b) continue
    const back = rng.chance(0.3)
    const place = (o: number) => ({ pa: String(text.slice(0, o).split('\n').length - 1), o: o - (text.lastIndexOf('\n', o - 1) + 1) })
    theirs(text.split('\n'))
    editor.input.lastSel = editor.pendingSel = back ? { a: place(b), f: place(a) } : { a: place(a), f: place(b) }
    const told = [text]
    // (a line break at its end: a line put in there can be before or after it)
    for (let step = 0; step < 4 && a < b && text[a] !== '\n' && text[b - 1] !== '\n'; step++) {
      // (letters taken out and others put in at one place are one that is written over)
      const two = signs && rng.chance(0.6)
      for (let k = two ? 2 : 1; k > 0; k--) {
        const from = rng.int(text.length + 1)
        const to = two || rng.chance(0.5) ? from : Math.min(text.length, from + 1 + rng.int(4))
        const put = to > from ? '' : rng.chance(0.4) ? fresh(1 + rng.int(3)) + '\n' : rng.chance(0.4) ? '\n' + fresh(1 + rng.int(3)) : fresh(1 + rng.int(3))
        // (within it is what stands between two of its letters; a line break has no letter to know it by, so none is
        // taken out, and nothing is put in between two that would then look the same)
        if (text.slice(from, to).includes('\n')) continue
        if (from <= a) a += put.length - (Math.min(to, a) - from)
        if (from < b) b += put.length - (Math.min(to, b) - from)
        text = text.slice(0, from) + put + text.slice(to)
      }
      if (a < b && (text[a] === '\n' || text[b - 1] === '\n')) break
      theirs(text.split('\n'))
      told.push(text)
      const { a: p, f: q } = editor.input.lastSel!
      const letters = (s: string) => s.replaceAll('\n', '')
      const at = (p: Sel['a']) => text.split('\n').slice(0, Number(p.pa)).reduce((n, l) => n + l.length + 1, 0) + p.o
      const [from, to] = back && at(p) > at(q) ? [at(q), at(p)] : [at(p), at(q)]
      expect(letters(text.slice(from, to)), `seed ${seed}: ${JSON.stringify(told)}`).toBe(letters(text.slice(a, b)))
      seen.add(told.join('|') + a + ',' + b)
    }
  }
  expect(seen.size).toBeGreaterThan(rounds / 2)
  editor.end()
}, 60_000)
