/**
 * Presentation MathML → TeX, the form a formula of a document has here: what a web page shows as MathML and says no TeX
 * of (Chrome leaves the `annotation` out of what it copies, as it is not drawn). The TeX is written in the commands
 * `tex.ts` reads.
 */
import { dict } from '../dict'
import { BIG, DELIM, FUNC, FUNC_LIMITS, OP, ORD, UPRIGHT } from './symbols'
import { MAX_TEX } from './tex'

/** an element of the DOM a paste or an HTML file is read into */
export interface MathElement {
  nodeType: number
  tagName?: string
  textContent?: string | null
  childNodes: ArrayLike<unknown>
  getAttribute?(name: string): string | null
}

/** how much of a formula is read as one: what is larger or deeper is left as its text */
const MAX_DEPTH = 40
const MAX_NODES = 5000
class TooLarge extends Error {}

/** character → command: the first name a table has for it, but for those people write otherwise */
const commands = (...tables: Record<string, string>[]) => {
  const out: Record<string, string> = dict({})
  for (const t of tables) for (const [name, c] of Object.entries(t)) out[c] ??= '\\' + name
  return out
}
const NAMES: Record<string, string> = Object.assign(
  commands(ORD, UPRIGHT, OP, BIG),
  dict({ '≤': '\\leq', '≥': '\\geq', '≠': '\\neq', '⋅': '\\cdot', '∞': '\\infty', '→': '\\to', '∈': '\\in', '∅': '\\emptyset', '∙': '\\bullet', '¬': '\\neg', '∧': '\\wedge', '∨': '\\vee', '…': '\\ldots', 'ϵ': '\\epsilon', 'ε': '\\varepsilon' }),
  // (letters TeX writes as they are)
  dict({ S: 'S', P: 'P', '.': '.', '<': '<', '>': '>', '|': '|', ':': ':' }),
)
const PLAIN: Record<string, string> = dict({
  '{': '\\{', '}': '\\}', '#': '\\#', $: '\\$', '%': '\\%', '&': '\\&', _: '\\_', '\\': '\\backslash', '^': '\\text{^}', '~': '\\sim',
  '−': '-', '∗': '*', '′': "'", '\u00a0': '~',
})
/** what is not seen: function application, invisible times, separator and plus, zero-width spaces */
const UNSEEN = /[\u2061-\u2064\u200b-\u200d\ufeff]/g
const FONTS: Record<string, string> = dict({
  bold: 'mathbf', italic: 'mathit', 'bold-italic': 'boldsymbol', 'double-struck': 'mathbb', script: 'mathcal', 'bold-script': 'mathcal',
  fraktur: 'mathfrak', 'bold-fraktur': 'mathfrak', 'sans-serif': 'mathsf', monospace: 'mathtt', normal: 'mathrm',
})
const OPEN = '([{⟨⌈⌊|‖'
const CLOSE = ')]}⟩⌉⌋|‖'
/** the environment of a table between two brackets */
const MATRIX: Record<string, string> = dict({ '()': 'pmatrix', '[]': 'bmatrix', '{}': 'Bmatrix', '||': 'vmatrix', '‖‖': 'Vmatrix', '{': 'cases' })
/** accents over (`[not stretched, stretched]`) and under */
const OVER: Record<string, [string, string]> = dict({
  '^': ['hat', 'widehat'], 'ˆ': ['hat', 'widehat'], '\u0302': ['hat', 'widehat'], '~': ['tilde', 'widetilde'], '˜': ['tilde', 'widetilde'], '∼': ['tilde', 'widetilde'],
  '¯': ['bar', 'overline'], 'ˉ': ['bar', 'overline'], '‾': ['overline', 'overline'], '→': ['vec', 'overrightarrow'], '⃗': ['vec', 'overrightarrow'],
  '←': ['overleftarrow', 'overleftarrow'], '↔': ['overleftrightarrow', 'overleftrightarrow'], '˙': ['dot', 'dot'], '¨': ['ddot', 'ddot'], '\u20db': ['dddot', 'dddot'],
  'ˇ': ['check', 'widecheck'], '´': ['acute', 'acute'], '`': ['grave', 'grave'], '˘': ['breve', 'breve'], '˚': ['mathring', 'mathring'],
  '⏞': ['overbrace', 'overbrace'], '⏠': ['overgroup', 'overgroup'],
})
const UNDER: Record<string, string> = dict({
  _: 'underline', '‾': 'underline', '¯': 'underline', '→': 'underrightarrow', '←': 'underleftarrow', '↔': 'underleftrightarrow', '⏟': 'underbrace', '⏡': 'undergroup', '~': 'utilde',
})
const ARROWS: Record<string, string> = dict({ '→': 'xrightarrow', '←': 'xleftarrow', '↔': 'xleftrightarrow', '⇒': 'xRightarrow', '⇐': 'xLeftarrow', '⇔': 'xLeftrightarrow', '↦': 'xmapsto' })

const tagOf = (e: MathElement) => (e.tagName ?? '').toLowerCase().replace(/^(m|mml|math):/, '')
const elements = (e: MathElement) => (Array.from(e.childNodes) as MathElement[]).filter((k) => k.nodeType === 1 && !/^annotation/.test(tagOf(k)))
const attr = (e: MathElement, name: string) => e.getAttribute?.(name)?.trim() ?? null
/** the text in a node (an element of the light parser has no `textContent`) */
const raw = (n: MathElement): string => (n.nodeType === 3 ? (n.textContent ?? '') : (Array.from(n.childNodes) as MathElement[]).map(raw).join(''))
const stacked = (e: MathElement) => /^0([a-z%]*)$/.test(attr(e, 'linethickness') ?? '')
const textOf = (e: MathElement) => raw(e).replace(UNSEEN, '').replace(/[ \t\r\n\f]+/g, ' ').trim()

/** pieces of TeX in a row: a space where a command would run into a letter */
const join = (parts: string[]) => {
  let out = ''
  // (the last piece alone is looked at: a test of all of the output at every piece takes the square of its length)
  let last = ''
  for (const p of parts) {
    if (!p) continue
    out += (/\\[a-zA-Z]+$/.test(last) && /^[a-zA-Z]/.test(p) ? ' ' : '') + p
    last = p
  }
  return out
}
const chars = (s: string) => join(Array.from(s, (c) => PLAIN[c] ?? NAMES[c] ?? c))
const textArg = (s: string) => s.replace(/[\\{}$%&#_]/g, (c) => (c === '\\' ? '\\textbackslash ' : '\\' + c))
/** one letter, digit or command needs no braces to be a base or a script */
const single = (s: string) => /^(\\[a-zA-Z]+|\\.|.)$/u.test(s)
const group = (s: string) => (single(s) ? s : `{${s}}`)

/** the operator a script or limit goes on: a sum, an integral, `lim` */
const isBig = (tex: string) => /^\\(sum|prod|coprod|[io]*int|oiint|oiiint|big[a-z]+)$/.test(tex) || (tex.startsWith('\\') && FUNC_LIMITS.has(tex.slice(1)))

class Reader {
  private count = 0
  private length = 0
  constructor(private display: boolean) {}

  node(e: MathElement, depth: number, font: string | null): string {
    if (++this.count > MAX_NODES || depth > MAX_DEPTH) throw new TooLarge()
    const tag = tagOf(e)
    const variant = attr(e, 'mathvariant') ?? font
    const sub = (k: MathElement) => this.node(k, depth + 1, variant)
    const k = () => elements(e)
    const all = () => join(k().map(sub))
    switch (tag) {
      case 'mi':
      case 'mn':
      case 'mo':
        return this.token(tag, textOf(e), variant)
      case 'mtext':
      case 'ms': {
        const words = this.spend(raw(e).replace(UNSEEN, '').replace(/[ \t\r\n\f]+/g, ' '))
        if (!words.trim()) return words ? '~' : ''
        const text = textArg(tag === 'ms' ? `"${words.trim()}"` : words)
        return variant === 'bold' ? `\\textbf{${text}}` : variant === 'italic' ? `\\textit{${text}}` : `\\text{${text}}`
      }
      case 'mspace': {
        const w = /^(-?[\d.]+)em$/.exec(attr(e, 'width') ?? '')
        const em = w ? Number(w[1]) : 0
        return em >= 1.9 ? '\\qquad ' : em >= 0.9 ? '\\quad ' : em >= 0.27 ? '\\;' : em >= 0.2 ? '\\:' : em >= 0.1 ? '\\,' : em < 0 ? '\\!' : ''
      }
      case 'mrow':
        return this.row(k(), depth, variant)
      case 'semantics':
      case 'maction': {
        const first = k()[0]
        return first ? sub(first) : ''
      }
      case 'mfrac': {
        const [a = '', b = ''] = k().map(sub)
        if (attr(e, 'bevelled') === 'true') return `${group(a)}/${group(b)}`
        return stacked(e) ? `\\begin{matrix}${a}\\\\${b}\\end{matrix}` : `\\frac{${a}}{${b}}`
      }
      case 'msqrt':
        return `\\sqrt{${this.row(k(), depth, variant)}}`
      case 'mroot': {
        const [a = '', b = ''] = k().map(sub)
        return `\\sqrt[${b.includes(']') ? `{${b}}` : b}]{${a}}`
      }
      case 'msub':
      case 'msup':
      case 'msubsup': {
        const [base = '', x = '', y = ''] = k().map(sub)
        return this.scripts(base, tag === 'msup' ? undefined : x, tag === 'msub' ? undefined : tag === 'msup' ? x : y)
      }
      case 'munder':
      case 'mover':
      case 'munderover':
        return this.limits(e, tag, depth, variant)
      case 'mtable':
        return this.table(e, depth, variant, 'matrix')
      case 'mfenced': {
        const separators = [...(attr(e, 'separators') ?? ',').replace(/\s/g, '')]
        const inner = k().flatMap((x, i) => [...(i && separators.length ? [chars(separators[Math.min(i - 1, separators.length - 1)])] : []), sub(x)])
        return this.fenced(attr(e, 'open') ?? '(', attr(e, 'close') ?? ')', join(inner))
      }
      case 'mphantom':
        return `\\phantom{${all()}}`
      case 'menclose': {
        const notation = attr(e, 'notation') ?? ''
        const inner = this.row(k(), depth, variant)
        const command = /\bbox\b|roundedbox/.test(notation) ? 'boxed' : /updiagonalstrike.*downdiagonalstrike|downdiagonalstrike.*updiagonalstrike/.test(notation) ? 'xcancel' : /updiagonalstrike/.test(notation) ? 'cancel' : /downdiagonalstrike/.test(notation) ? 'bcancel' : /horizontalstrike/.test(notation) ? 'sout' : ''
        return command ? `\\${command}{${inner}}` : inner
      }
      case 'mmultiscripts': {
        const [base, ...rest] = k()
        let out = base ? sub(base) : ''
        let before = false
        let pre = ''
        const script = (x: MathElement | undefined) => (x && tagOf(x) !== 'none' ? sub(x) : '')
        for (let i = 0; i < rest.length; i++) {
          if (tagOf(rest[i]) === 'mprescripts') {
            before = true
            continue
          }
          const [low, high] = [script(rest[i]), script(rest[++i])]
          if (before) pre += this.scripts('{}', low || undefined, high || undefined)
          else out = this.scripts(out, low || undefined, high || undefined)
        }
        return join([pre, out])
      }
      case 'none':
        return ''
      default:
        // (math, mstyle, mpadded, mtd, merror and what is not MathML: what is in it; bare text is text)
        if (k().length) return this.row(k(), depth, variant)
        return textOf(e) ? `\\text{${textArg(textOf(e))}}` : ''
    }
  }

  /** text that is more than a formula may be long is not worked on */
  private spend(text: string): string {
    if ((this.length += text.length) > MAX_TEX) throw new TooLarge()
    return text
  }

  private token(tag: 'mi' | 'mn' | 'mo', x: string, variant: string | null): string {
    if (!x) return ''
    this.spend(x)
    if (tag === 'mo') {
      if (x.length > 1 && /^[a-zA-Z]+$/.test(x)) return FUNC.has(x) || FUNC_LIMITS.has(x) ? `\\${x}` : `\\operatorname{${x}}`
      return chars(x)
    }
    const letters = Array.from(x)
    if (tag === 'mi' && letters.length > 1) {
      if (!variant || variant === 'normal') {
        if (FUNC.has(x) || FUNC_LIMITS.has(x)) return `\\${x}`
        return /^[\p{L}\p{N} ]+$/u.test(x) ? `\\operatorname{${x}}` : `\\text{${textArg(x)}}`
      }
    }
    const tex = chars(x)
    const command = variant && FONTS[variant]
    // (a number is upright already, and only Latin letters need saying so)
    if (!command || (variant === 'normal' && (tag === 'mn' || !/^[a-zA-Z]+$/.test(x))) || (variant === 'italic' && tag === 'mi' && letters.length === 1)) return tex
    return `\\${command}{${tex}}`
  }

  private scripts(base: string, sub: string | undefined, sup: string | undefined): string {
    // (primes are written after their letter)
    const primes = sup !== undefined && /^'+$/.test(sup.replace(/[{}]/g, ''))
    let out = base === '' ? '{}' : isBig(base) || /^\\[a-zA-Z]+$/.test(base) ? base : group(base)
    if (primes) out += sup.replace(/[{}]/g, '')
    if (sub !== undefined) out += `_${group(sub)}`
    if (sup !== undefined && !primes) out += `^${group(sup)}`
    return out
  }

  private limits(e: MathElement, tag: string, depth: number, variant: string | null): string {
    const kids = elements(e)
    const [base = '', a = '', b = ''] = kids.map((k) => this.node(k, depth + 1, variant))
    const under = tag === 'mover' ? undefined : a
    let over = tag === 'mover' ? a : tag === 'munderover' ? b : undefined
    if (isBig(base)) {
      // (inline TeX sets limits beside: these are under and over)
      return `${base}${this.display ? '' : '\\limits'}${under !== undefined ? `_${group(under)}` : ''}${over !== undefined ? `^${group(over)}` : ''}`
    }
    const markOf = (i: number) => (kids[i] && tagOf(kids[i]) === 'mo' ? textOf(kids[i]) : '')
    let out = base
    if (tag === 'mover' && /^\\(over|under)(brace|group)\{/.test(base)) return `${base}^${group(a)}`
    if (tag === 'munder' && /^\\(over|under)(brace|group)\{/.test(base)) return `${base}_${group(a)}`
    const arrow = ARROWS[markOf(0)]
    if (arrow) return under !== undefined ? `\\${arrow}[${under}]{${over ?? ''}}` : `\\${arrow}{${over ?? ''}}`
    if (under !== undefined) {
      const mark = UNDER[markOf(1)]
      out = mark ? `\\${mark}{${out}}` : `\\underset{${under}}{${out}}`
    }
    if (over !== undefined) {
      const at = tag === 'mover' ? 1 : 2
      const mark = OVER[markOf(at)]
      const wide = mark && (attr(kids[at], 'stretchy') === 'true' || (attr(kids[at], 'stretchy') !== 'false' && Array.from(base).length > 1 && !single(base)))
      over = mark ? `\\${mark[wide ? 1 : 0]}{${out}}` : `\\overset{${over}}{${out}}`
      out = over
    }
    return out
  }

  /** a row; brackets that stretch around it, or hold a table, are written as one */
  private row(kids: MathElement[], depth: number, variant: string | null): string {
    if (kids.length === 1) return this.node(kids[0], depth + 1, variant)
    const bracket = (k: MathElement | undefined, set: string): string | undefined => {
      if (!k || tagOf(k) !== 'mo') return undefined
      const x = textOf(k)
      // (an empty fence is the side TeX's `\left.` has)
      if (!x) return attr(k, 'fence') === 'true' ? '' : undefined
      return x.length === 1 && set.includes(x) ? x : undefined
    }
    const fence = (k: MathElement | undefined) => !!k && attr(k, 'fence') === 'true'
    const [first, last] = [kids[0], kids[kids.length - 1]]
    const stretches = (k: MathElement) => attr(k, 'stretchy') !== 'false'
    const open = kids.length > 1 ? bracket(first, OPEN) : undefined
    const close = kids.length > 1 ? bracket(last, CLOSE) : undefined
    const inner = kids.slice(open === undefined ? 0 : 1, close === undefined ? kids.length : -1)
    const table = inner.length === 1 ? this.tableIn(inner[0]) : undefined
    if (table && open !== undefined && stretches(first)) {
      const env = MATRIX[open + (close ?? '')]
      if (env) return this.table(table, depth + 1, variant, env)
    }
    // (round brackets around two with no line between them: a binomial coefficient)
    if (open === '(' && close === ')' && inner.length === 1 && tagOf(inner[0]) === 'mfrac' && stacked(inner[0])) {
      const [a = '', b = ''] = elements(inner[0]).map((k) => this.node(k, depth + 2, variant))
      return `\\binom{${a}}{${b}}`
    }
    const stretched = (open !== undefined && close !== undefined && stretches(first) && (fence(first) || fence(last) || attr(first, 'stretchy') === 'true')) || (open && close === undefined && fence(first))
    if (!stretched) return join(kids.map((k) => this.node(k, depth + 1, variant)))
    return this.fenced(open!, close ?? '', join(inner.map((k) => this.node(k, depth + 1, variant))))
  }

  /** the table `e` is, maybe in rows and styles of its own */
  private tableIn(e: MathElement): MathElement | undefined {
    for (let n = 0; n < MAX_DEPTH; n++) {
      if (tagOf(e) === 'mtable') return e
      const k = elements(e)
      if (!/^(mrow|mstyle|mpadded)$/.test(tagOf(e)) || k.length !== 1) return undefined
      e = k[0]
    }
    return undefined
  }

  private fenced(open: string, close: string, inner: string): string {
    const delim = (c: string) => {
      if (!c) return '.'
      if ('()[]|/'.includes(c)) return c
      const name = Object.entries(DELIM).find(([, d]) => d === c)?.[0]
      return name ? (name === '{' || name === '}' ? `\\${name}` : `\\${name}`) : '.'
    }
    return join(['\\left', delim(open), inner, '\\right', delim(close)])
  }

  private table(e: MathElement, depth: number, variant: string | null, env: string): string {
    const rows = elements(e).map((tr) => {
      const cells = tagOf(tr) === 'mtr' || tagOf(tr) === 'mlabeledtr' ? elements(tr).slice(tagOf(tr) === 'mlabeledtr' ? 1 : 0) : [tr]
      return cells.map((td) => this.node(td, depth + 1, variant)).join(' & ')
    })
    // (equations lined up at their signs)
    const name = env === 'matrix' && /^right left\b/.test(attr(e, 'columnalign') ?? '') ? 'aligned' : env
    return `\\begin{${name}}${rows.join(' \\\\ ')}\\end{${name}}`
  }
}

/** the TeX of a `math` element of presentation MathML; null: nothing to make a formula of, or too much of it */
export function mathmlTex(math: MathElement, display: boolean): string | null {
  try {
    const tex = new Reader(display).node(math, 0, null).trim()
    return tex && tex.length <= MAX_TEX ? tex : null
  } catch (e) {
    if (e instanceof TooLarge) return null
    throw e
  }
}
