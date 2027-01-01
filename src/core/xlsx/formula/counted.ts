/**
 * COUNTIF, SUMIF and AVERAGEIF over values that are worked out first: `COUNTIF(YEAR(A1:A9),2026)`. A file of Excel has
 * no such formula (they take cells only), so what was typed is written as one that it has and that gives the same:
 * `SUM(IFERROR(--(YEAR(A1:A9)=2026),0))`. Only where it is known to be the same in every case: which kind of values are
 * counted, and what the criterion asks of them. The rest stays as typed, and is refused.
 */
import type { Ast } from './parser'
import type { RefAddr } from './refs'
import { MAX_COL, MAX_ROW } from './types'
import { parseNumberText } from './values'

type Kind = 'number' | 'text' | 'logical'

const names = (s: string) => new Set(s.split(' '))
/** the functions that give a number, a text or TRUE and FALSE for each value they are given, or an error, and nothing else */
const KINDS: [Kind, Set<string>][] = [
  ['number', names('ABS CEILING DATE DATEVALUE DAY DAYS EXP FIND FLOOR HOUR INT ISOWEEKNUM LEN LN LOG LOG10 MINUTE MOD MONTH POWER ROUND ROUNDDOWN ROUNDUP SEARCH SECOND SIGN SQRT TIME TIMEVALUE TRUNC VALUE WEEKDAY YEAR')],
  ['text', names('CONCATENATE LEFT LOWER MID PROPER REPLACE REPT RIGHT SUBSTITUTE TEXT TRIM UPPER')],
  ['logical', names('EXACT ISBLANK ISERR ISERROR ISLOGICAL ISNA ISNONTEXT ISNUMBER ISTEXT')],
]
/** the functions that give one number, whatever they are given */
const ONE_NUMBER = names('AVERAGE COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS MAX MEDIAN MIN NOW PI PRODUCT SUM SUMIF SUMIFS SUMPRODUCT TODAY')

const COMPARES = names('= <> < > <= >=')

/** the kind of every value of `a` that is no error; undefined: not known, or several */
function kindOf(a: Ast): Kind | undefined {
  switch (a.type) {
    case 'num':
    case 'percent':
      return 'number'
    case 'str':
      return 'text'
    case 'bool':
      return 'logical'
    case 'unary':
      return a.op === '-' ? 'number' : kindOf(a.arg)
    case 'binary':
      return a.op === '&' ? 'text' : COMPARES.has(a.op) ? 'logical' : 'number'
    case 'call': {
      const kind = KINDS.find(([, of]) => of.has(a.name))?.[0] ?? (ONE_NUMBER.has(a.name) ? 'number' : undefined)
      if (kind || a.args.length < 2) return kind
      const [x, y] = a.name === 'IF' && a.args.length === 3 ? [a.args[1], a.args[2]] : a.name === 'IFERROR' || a.name === 'IFNA' ? a.args : []
      const same = x && kindOf(x)
      return same && y && kindOf(y) === same ? same : undefined
    }
    default:
      return undefined
  }
}

const isCell = (r: RefAddr) => r.kind === 'cell' || (r.r0 === r.r1 && r.c0 === r.c1)

/** whether `a` gives one value, not one for each cell of a range or of an array */
function one(a: Ast): boolean {
  switch (a.type) {
    case 'num':
    case 'str':
    case 'bool':
      return true
    case 'ref':
      return isCell(a.ref)
    case 'unary':
    case 'percent':
      return one(a.arg)
    case 'binary':
      return one(a.left) && one(a.right)
    case 'call':
      return ONE_NUMBER.has(a.name) || (KINDS.some(([, of]) => of.has(a.name)) && a.args.every(one))
    default:
      return false
  }
}

/** rows × columns of the ranges `a` works through, where they are all alike; undefined: of none, of several sizes, or not known */
function size(a: Ast): string | undefined {
  const seen = new Set<string>()
  const go = (x: Ast): void => {
    switch (x.type) {
      case 'ref':
        if (!isCell(x.ref)) seen.add(`${x.ref.r1 - x.ref.r0}x${x.ref.c1 - x.ref.c0}`)
        break
      case 'unary':
      case 'percent':
        return go(x.arg)
      case 'binary':
        go(x.left)
        return go(x.right)
      case 'call':
        if (!ONE_NUMBER.has(x.name)) x.args.forEach(go)
        break
      case 'num':
      case 'str':
      case 'bool':
        break
      default:
        seen.add('?').add('??')
    }
  }
  go(a)
  return seen.size === 1 ? [...seen][0] : undefined
}

/** whether `a` works through whole columns or rows, or to the last one there can be */
function whole(a: Ast): boolean {
  switch (a.type) {
    case 'ref':
      return a.ref.r1 >= MAX_ROW || a.ref.c1 >= MAX_COL
    case 'unary':
    case 'percent':
      return whole(a.arg)
    case 'binary':
      return whole(a.left) || whole(a.right)
    case 'call':
      return !ONE_NUMBER.has(a.name) && a.args.some(whole)
    default:
      return false
  }
}

/** what these give for an empty cell (a year and a day: in each of the two date systems) */
const OF_EMPTY: [(number | string | boolean)[], Set<string>][] = [
  [[1900, 1904], names('YEAR')],
  [[1], names('MONTH')],
  [[0, 1], names('DAY')],
  [[0], names('ABS HOUR INT LEN MINUTE ROUND SECOND TRUNC')],
  [[''], names('LEFT LOWER PROPER RIGHT TRIM UPPER')],
  [[false], names('ISERR ISERROR ISLOGICAL ISNA ISNUMBER ISTEXT')],
]

/**
 * Whether no empty cell of the whole columns or rows in `a` is counted by `ask`. (Formulas work through these as far
 * as the sheet has cells; Excel counts the empty ones below too.)
 */
function skipsEmpty(a: Ast, c: Ast, ask: Asked): boolean {
  const call = a.type === 'call' && (a.name === 'IFERROR' || a.name === 'IFNA') ? a.args[0] : a
  const of = call.type === 'call' && call.args[0]?.type === 'ref' && !call.args.slice(1).some(whole) && OF_EMPTY.find(([, of]) => of.has(call.name))?.[0]
  if (!of || (c.type !== 'num' && c.type !== 'str' && c.type !== 'bool')) return false
  if (ask.kind !== 'number') return ask.op === '=' && (ask.kind === 'text' ? ask.text !== '' : ask.to === 'TRUE')
  const to = Number(ask.to)
  return of.every((v) => typeof v !== 'number' || !(ask.op === '=' ? v === to : ask.op === '<>' ? v !== to : ask.op === '<' ? v < to : ask.op === '>' ? v > to : ask.op === '<=' ? v <= to : v >= to))
}

interface Asked {
  op: string
  /** what it is compared to, as it stands in the formula */
  to: string
  kind: Kind
  /** a text written in the formula, without its quotes */
  text?: string
}

const OPERATOR = /^(?:<>|<=|>=|=|<|>)/
/** a number as it is written in a formula too */
const PLAIN = /^-?\d+(?:\.\d+)?$/

/** what the criterion `c` (written `src`) asks; undefined: not known before it is worked out. `number`: whether a cell holds a number */
function asked(c: Ast, src: string, number?: (r: RefAddr) => boolean): Asked | undefined {
  const numeric = (x: Ast) => (x.type === 'ref' ? isCell(x.ref) && !!number?.(x.ref) : kindOf(x) === 'number' && one(x))
  if (c.type === 'bool') return { op: '=', to: src, kind: 'logical' }
  if (numeric(c)) return { op: '=', to: src, kind: 'number' }
  // (`">="&D1`)
  if (c.type === 'binary' && c.op === '&' && c.left.type === 'str' && OPERATOR.exec(c.left.value)?.[0] === c.left.value && numeric(c.right)) {
    const right = src.slice(/^\s*"[^"]*"\s*&/.exec(src)?.[0].length)
    return right.length < src.length ? { op: c.left.value, to: c.right.type === 'binary' ? `(${right})` : right, kind: 'number' } : undefined
  }
  if (c.type !== 'str') return undefined
  const op = OPERATOR.exec(c.value)?.[0] ?? '='
  const text = c.value.slice(OPERATOR.exec(c.value)?.[0].length ?? 0)
  if (PLAIN.test(text)) return { op, to: text, kind: 'number' }
  if (/^(?:true|false)$/i.test(text)) return { op, to: text.toUpperCase(), kind: 'logical' }
  // (an empty text asks for empty cells, a pattern for many texts, and `#N/A` for errors)
  return text === '' || /[*?~]|^#/.test(text) ? undefined : { op, to: `"${text.replace(/"/g, '""')}"`, kind: 'text', text }
}

/**
 * The call `name` of `args` (`src`: as each is written) as a formula that works the values out itself; undefined where
 * that is not known to give the same.
 */
export function countedCall(name: string, args: Ast[], src: string[], number?: (r: RefAddr) => boolean): string | undefined {
  if (!(name === 'COUNTIF' ? args.length === 2 : (name === 'SUMIF' || name === 'AVERAGEIF') && (args.length === 2 || args.length === 3))) return undefined
  const kind = kindOf(args[0])
  const ask = kind && asked(args[1], src[1], number)
  if (!ask) return undefined
  // (an empty cell adds nothing to a sum of cells)
  if (args.length === 2 && whole(args[0]) && !skipsEmpty(args[0], args[1], ask)) return undefined
  const equal = ask.op === '=' || ask.op === '<>'
  let values = args[0].type === 'binary' && COMPARES.has(args[0].op) ? `(${src[0]})` : src[0]
  if (kind !== ask.kind) {
    // (a text that reads as a number is one to a number asked for, but is none to `>5`, and is counted by `<>5`)
    if (kind !== 'text' || ask.kind !== 'number' || ask.op !== '=') return undefined
    values = `--${args[0].type === 'binary' ? `(${src[0]})` : src[0]}`
  } else if (kind !== 'number' && !equal) return undefined
  // (a text that reads as a date is equal to all that read as the same day: to itself only where all are written alike)
  else if (ask.text !== undefined && parseNumberText(ask.text) !== null && !(args[0].type === 'call' && args[0].name === 'TEXT' && args[0].args[1]?.type === 'str')) return undefined
  const fits = `${values}${ask.op}${ask.to}`
  // (an error is not equal to anything)
  const each = (what: string) => `SUM(IFERROR(${what},${ask.op === '<>' ? 1 : 0}))`
  if (name === 'COUNTIF') return each(`--(${fits})`)
  if (ask.op === '<>') return undefined
  const cells = args[2]
  if (!cells) return kind !== 'number' ? undefined : name === 'SUMIF' ? each(`(${fits})*${args[0].type === 'binary' ? `(${src[0]})` : src[0]}`) : `${each(`(${fits})*${args[0].type === 'binary' ? `(${src[0]})` : src[0]}`)}/${each(`--(${fits})`)}`
  // (they take as many cells from there on as there are values)
  if (cells.type !== 'ref' || size(cells) === undefined || size(cells) !== size(args[0])) return undefined
  const sum = `SUM(IF(IFERROR(${fits},FALSE),${src[2]}))`
  return name === 'SUMIF' ? sum : `${sum}/${each(`(${fits})*ISNUMBER(${src[2]})`)}`
}
