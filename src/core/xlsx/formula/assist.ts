/**
 * Editing helpers for a formula being typed (text starting with '='): tolerant tokenizing,
 * caret context (word to autocomplete, enclosing call, whether a reference can be pointed in),
 * reference spans for highlighting and paren auto-closing. Pure / UI independent.
 */
import type { BookName } from '../types'
import { suggestFunctions, type FnInfo } from './catalog'
import { FormulaSyntaxError, tokenize, type Token } from './lexer'
import { colName, quoteSheet, type RefAddr } from './refs'
import { MAX_COL, MAX_ROW } from './types'

export interface FormulaRef {
  /** span in the full text (including the leading '=') */
  s: number
  e: number
  text: string
  ref: RefAddr
}

export interface FormulaContext {
  /** identifier right before the caret (to autocomplete); span in the full text */
  word?: {
    s: number
    e: number
    text: string
    call: boolean
    /** it is a reference as it stands (`Q1`): the start of a function (`LOG10`), but not of a name */
    ref?: true
  }
  /** innermost function call around the caret; arg is 0-based */
  call?: { name: string; arg: number }
  /** a reference can be inserted at the caret */
  pointable: boolean
  refs: FormulaRef[]
}

interface Scan {
  toks: Token[]
  /** offset (in src) where tokenizing failed, the rest is unknown */
  tail: number
  /** the failure was an unterminated string */
  openString: boolean
}

function scan(src: string): Scan {
  try {
    return { toks: tokenize(src), tail: src.length, openString: false }
  } catch (e) {
    if (!(e instanceof FormulaSyntaxError)) return { toks: [], tail: 0, openString: false }
    const pos = Math.max(0, Math.min(e.pos, src.length))
    // (a failure at the very end, `Sheet1!` with nothing behind it, is looked for one character short: asked of the
    // same text again it would fail the same way for ever)
    const head = pos > 0 ? scan(src.slice(0, Math.min(pos, src.length - 1))) : { toks: [], tail: 0, openString: false }
    if (head.tail < pos) return head
    return { toks: head.toks, tail: pos, openString: e.message === 'unterminated string' }
  }
}

export const isFormula = (text: string) => text.startsWith('=') && text.length > 0

/** what a function or a name of the workbook looks like, or the start of one */
const WORD = /^[\p{L}_\\][\p{L}\p{M}\p{N}_.\\?]*$/u

const POINT_BEFORE = new Set(['(', ',', ';', '{'])
const POINT_AFTER = new Set([')', ',', ';', '}'])

/** Context of the caret inside formula `text` (full cell text, starting with '='). */
export function formulaContext(text: string, caret: number): FormulaContext {
  const out: FormulaContext = { pointable: false, refs: [] }
  if (!isFormula(text)) return out
  const src = text.slice(1)
  const q = caret - 1
  const { toks, tail } = scan(src)
  for (const t of toks) if (t.t === 'ref') out.refs.push({ s: t.s + 1, e: t.e + 1, text: src.slice(t.s, t.e), ref: t.ref })
  if (q < 0) return out
  /** caret inside an unterminated string / unparseable tail */
  const lost = q > tail

  // enclosing calls
  const stack: { name: string; arg: number }[] = []
  let prev: Token | undefined
  let inside: Token | undefined
  let next: Token | undefined
  for (let i = 0; i < toks.length; i++) {
    const t = toks[i]
    if (t.e <= q) {
      if (t.t === 'punc') {
        if (t.v === '(') stack.push({ name: toks[i - 1]?.t === 'func' && toks[i - 1].e === t.s ? (toks[i - 1] as { v: string }).v : '', arg: 0 })
        else if (t.v === '{') stack.push({ name: '', arg: 0 })
        else if (t.v === ')' || t.v === '}') stack.pop()
        else if ((t.v === ',' || t.v === ';') && stack.length) stack[stack.length - 1].arg++
      }
      if (t.t !== 'ws') prev = t
    } else if (t.s < q) inside = t
    else if (!next && t.t !== 'ws') next = t
  }
  for (let i = stack.length - 1; i >= 0; i--)
    if (stack[i].name) {
      out.call = stack[i]
      break
    }
  if (lost) return out

  // word to autocomplete: identifier ending at the caret
  const wordTok = inside ?? (prev && prev.e === q ? prev : undefined)
  if (wordTok && (wordTok.t === 'name' || wordTok.t === 'func' || wordTok.t === 'ref' || wordTok.t === 'bool')) {
    const typed = src.slice(wordTok.s, q)
    const sheetPrefixed = (wordTok.t === 'ref' && wordTok.ref.sheet !== undefined) || (wordTok.t === 'name' && wordTok.sheet !== undefined)
    // (what is chosen takes the place of the whole of it: not of an area, nor of a table's name with its [column])
    if (!sheetPrefixed && WORD.test(typed) && WORD.test(src.slice(wordTok.s, wordTok.e))) {
      const callTok = wordTok.t === 'func' || src[wordTok.e] === '('
      out.word = { s: wordTok.s + 1, e: wordTok.e + 1, text: typed, call: callTok, ...(wordTok.t === 'ref' ? { ref: true } : {}) }
    }
  }

  // point mode: caret between tokens, after an operator / separator, before an end
  if (!inside) {
    const okBefore = !prev || (prev.t === 'punc' && POINT_BEFORE.has(prev.v)) || (prev.t === 'op' && prev.v !== '%')
    const okAfter = !next || (next.t === 'punc' && POINT_AFTER.has(next.v)) || (next.t === 'op' && next.v !== ':')
    out.pointable = okBefore && okAfter
  }
  return out
}

/**
 * A formula being typed, or a reference in a box, after rows, columns or cells moved or something was renamed: what is
 * finished of it is rewritten by `rewrite`, as a cell's formula is (unfinished brackets are no hindrance), and what
 * cannot be read yet is left as typed. `body` is without the `=`. `at`: places in it (the caret, a selection), each
 * returned where the same letters are now.
 */
export function followTyped(body: string, rewrite: (formula: string) => string, at: readonly number[] = []): { text: string; at: number[] } {
  // (a sheet's name and `!` with no cell after them yet: kept apart, as nothing can be read with them at the end)
  const sheet = /(?:'(?:[^']|'')*'|[\p{L}_][\p{L}\p{N}_.]*)!$/u.exec(body)?.[0] ?? ''
  const { toks, tail } = scan(body.slice(0, body.length - sheet.length))
  const head = body.slice(0, tail)
  let rest = body.slice(tail)
  let next = head && rewrite(head)
  // (it follows a rename: asked about with a cell put behind it)
  if (sheet && rest === sheet) {
    const probed = rewrite(sheet + 'A1')
    // (A1 itself may be gone: `#REF!` has a `!` of its own)
    rest = probed.replace(/(?:#REF!|\$?[A-Z]+\$?\d+)$/, '')
  }
  const text = next + rest
  if (text === body) return { text, at: [...at] }
  const now = scan(next).toks
  const old = head ? toks : []
  const move = (p: number): number => {
    // (past what was rewritten: as far from the end as before)
    if (p >= tail) return next.length + Math.min(p - tail, rest.length)
    if (old.length === now.length) {
      for (let i = 0; i < old.length; i++) {
        if (p > old[i].e) continue
        const off = p - old[i].s
        return p === old[i].e ? now[i].e : now[i].s + Math.min(off, now[i].e - now[i].s)
      }
      return next.length
    }
    let pre = 0
    while (pre < head.length && head[pre] === next[pre]) pre++
    let suf = 0
    while (suf < head.length - pre && head[head.length - 1 - suf] === next[next.length - 1 - suf]) suf++
    return p <= pre ? p : p >= head.length - suf ? p + next.length - head.length : next.length - suf
  }
  return { text, at: at.map(move) }
}

/** Names of the functions formula `text` calls: upper case, each once, in the order written (as far as the text can be read). */
export function formulaFunctions(text: string): string[] {
  const out: string[] = []
  if (!isFormula(text)) return out
  for (const t of scan(text.slice(1)).toks) {
    const name = t.t === 'func' ? t.v.toUpperCase() : ''
    if (name && !out.includes(name)) out.push(name)
  }
  return out
}

/** Reference text for a selected block (`A1`, `A1:B3`, `A:A`, `1:1`), sheet-qualified when `sheet` is given. */
export function rangeText(r0: number, c0: number, r1: number, c1: number, sheet?: string): string {
  const pre = sheet !== undefined ? quoteSheet(sheet) + '!' : ''
  if (r0 > r1) [r0, r1] = [r1, r0]
  if (c0 > c1) [c0, c1] = [c1, c0]
  if (r0 === 0 && r1 >= MAX_ROW) return `${pre}${colName(c0)}:${colName(c1)}`
  if (c0 === 0 && c1 >= MAX_COL) return `${pre}${r0 + 1}:${r1 + 1}`
  const a = `${colName(c0)}${r0 + 1}`
  return r0 === r1 && c0 === c1 ? pre + a : `${pre}${a}:${colName(c1)}${r1 + 1}`
}

/**
 * What Excel does on Enter: upper-cases function names, references and booleans,
 * closes an unterminated string and open parentheses.
 */
export function closeFormula(text: string): string {
  if (!isFormula(text)) return text
  const src = text.slice(1)
  const { toks, tail, openString } = scan(src)
  if (tail < src.length && !openString) return text
  let depth = 0
  let out = ''
  let at = 0
  for (const t of toks) {
    if (t.t === 'func' || t.t === 'bool' || (t.t === 'ref' && t.ref.sheet === undefined)) {
      out += src.slice(at, t.s) + src.slice(t.s, t.e).toUpperCase()
      at = t.e
    } else if (t.t === 'ref') {
      const bang = src.lastIndexOf('!', t.e)
      out += src.slice(at, bang + 1) + src.slice(bang + 1, t.e).toUpperCase()
      at = t.e
    }
    if (t.t !== 'punc') continue
    if (t.v === '(') depth++
    else if (t.v === ')') depth = Math.max(0, depth - 1)
  }
  out += src.slice(at)
  return '=' + out + (openString ? '"' : '') + ')'.repeat(depth)
}

/** something a word of a formula being typed can be completed to: a function, or a name of the workbook (`of`) */
export interface Suggestion extends FnInfo {
  /** what a defined name or a table stands for */
  of?: string
}

/** at most so many names of the workbook are offered while there are functions to offer too */
const NAMES_SHOWN = 4

/** the first of `names` (by the alphabet, as `xlsx.names` gives them: there may be thousands) that is not before `low` */
function firstName(names: readonly BookName[], low: string): number {
  let [a, b] = [0, names.length]
  while (a < b) {
    const mid = (a + b) >> 1
    if (names[mid].name.toLowerCase() < low) a = mid + 1
    else b = mid
  }
  return a
}

/** what the word `typed` may become: the name or function it is, then the names of the workbook that start with it, then the functions */
export function suggestWords(typed: string, names: readonly BookName[], limit: number): Suggestion[] {
  const low = typed.toLowerCase()
  if (!low) return []
  const fns = suggestFunctions(typed, limit)
  const is = (x: { name: string }) => Number(x.name.toLowerCase() === low)
  const from = firstName(names, low)
  const own = names.slice(from, from + Math.max(NAMES_SHOWN, limit - fns.length)).filter((n) => n.name.toLowerCase().startsWith(low))
  const shown: Suggestion[] = own.map((n) => ({ name: n.name, args: [], variadic: false, desc: n.of, of: n.of }))
  // (a sort keeps the order of what is alike: an exact name, an exact function, the other names, the other functions)
  return [...shown, ...fns].sort((a, b) => is(b) - is(a)).slice(0, limit)
}

/** whether `typed` is a name of the workbook as it stands */
export const isBookName = (typed: string, names: readonly BookName[]): boolean => names[firstName(names, typed.toLowerCase())]?.name.toLowerCase() === typed.toLowerCase()
