/**
 * Raw HTML in the text of a Markdown file, as the viewer reads it (CommonMark says where a tag or a comment is; what it
 * does is GitHub's): a comment shows nothing, `<br>` breaks the line, an element around text gives it its look and is
 * not shown itself, and what has no matching end stays as typed. Nothing here is ever put into a page as markup.
 */
import { unescapeAttribute } from './inline'

/** the marks of a run (see `Run.m` in held.ts) */
export const BOLD = 1
export const ITALIC = 2
export const STRIKE = 4
export const CODE = 8
export const SUP = 16
export const SUB = 32
export const UNDER = 64
export const HIGHLIGHT = 128
export const SMALL = 256

const LOOKS: Record<string, number> = {
  b: BOLD, strong: BOLD, i: ITALIC, em: ITALIC, cite: ITALIC, var: ITALIC, dfn: ITALIC, s: STRIKE, strike: STRIKE, del: STRIKE,
  code: CODE, kbd: CODE, samp: CODE, tt: CODE, sup: SUP, sub: SUB, u: UNDER, ins: UNDER, mark: HIGHLIGHT, small: SMALL,
}

/** elements that hold no text: nothing ends them */
const VOID = new Set(['wbr', 'input', 'meta', 'link', 'source', 'track', 'area', 'base', 'param', 'embed', 'col', 'keygen'])

/** elements around text at most this deep are read; a tag deeper in stays as typed */
export const MAX_WRAPS = 32

export type Tag =
  | { t: 'br' }
  | { t: 'img'; src: string; alt: string; width: number; height: number }
  | { t: 'point' }
  | { t: 'open'; name: string; bits: number; href?: string }
  | { t: 'close'; name: string }
  | { t: 'typed' }

const ATTRIBUTE = /([a-zA-Z_:][\w.:-]*)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+)))?/g

function attributes(lit: string, from: number): Map<string, string> {
  const out = new Map<string, string>()
  ATTRIBUTE.lastIndex = from
  for (let m = ATTRIBUTE.exec(lit); m; m = ATTRIBUTE.exec(lit)) {
    const name = m[1].toLowerCase()
    // (the first of two of one name is the one, as in a browser)
    if (!out.has(name)) out.set(name, unescapeAttribute(m[2] ?? m[3] ?? m[4] ?? ''))
  }
  return out
}

/** a width or a height in px (0: none that says a size) */
const length = (v: string | undefined) => (/^\s*\d{1,5}(?:px)?\s*$/i.test(v ?? '') ? parseInt(v!, 10) : 0)

/** what the piece of HTML `lit` is */
export function readTag(lit: string): Tag {
  // (comments, declarations, instructions)
  if (lit[1] === '!' || lit[1] === '?') return { t: 'point' }
  const m = /^<(\/?)([a-zA-Z][a-zA-Z0-9-]*)/.exec(lit)
  if (!m) return { t: 'typed' }
  const name = m[2].toLowerCase()
  if (name === 'br') return { t: 'br' }
  if (m[1]) return VOID.has(name) || name === 'img' || name === 'hr' ? { t: 'typed' } : { t: 'close', name }
  // (a script or a style read whole, with its end tag: see parseInline)
  if (lit.toLowerCase().endsWith(`</${name}>`) || /<\/[a-zA-Z]+\s+>$/.test(lit)) return { t: 'point' }
  if (name === 'hr') return { t: 'typed' }
  if (name === 'img') {
    const a = attributes(lit, m[0].length)
    const src = a.get('src')?.trim()
    return src ? { t: 'img', src, alt: a.get('alt') ?? '', width: length(a.get('width')), height: length(a.get('height')) } : { t: 'point' }
  }
  if (VOID.has(name)) return { t: 'point' }
  return { t: 'open', name, bits: LOOKS[name] ?? 0, ...(name === 'a' ? { href: attributes(lit, m[0].length).get('href') } : {}) }
}

/** how an element that holds blocks of Markdown aligns them ('left': as they come); undefined: it says nothing */
export type Aligned = 'left' | 'center' | 'right' | 'justify' | undefined

/** the elements around blocks of a Markdown file that are still open, the innermost last */
export type Around = { name: string; align: Aligned }[]

// (comments and what is read whole first: a tag in one is none. No "<" in a tag, so that many with no end cost their length)
const AROUND = /<!--[\s\S]*?(?:-->|$)|<(script|style|textarea)(?=[\s/>])[\s\S]*?(?:<\/\1\s*>|$)|<(\/?)(div|center)(?=[\s/>])((?:[^<>"']|"[^"<>]*"|'[^'<>]*')*)>/gi

/**
 * The tags of a block of HTML that go on around the blocks behind it, taken in: `<div align>`, `<div style="text-align">`
 * and `<center>` align them until their end, as a page does (a `<p>` does not: the paragraph of a Markdown block ends it).
 */
export function takeAround(html: string, open: Around): void {
  for (const [, , close, name, rest] of html.matchAll(AROUND)) {
    if (!name) continue
    const tag = name.toLowerCase()
    if (close) {
      let k = open.length - 1
      while (k >= 0 && open[k].name !== tag) k--
      if (k >= 0) open.length = k
      continue
    }
    const a = attributes(rest, 0)
    const said = (/(?:^|;)\s*text-align\s*:\s*([a-z]+)/i.exec(a.get('style') ?? '')?.[1] ?? a.get('align') ?? (tag === 'center' ? 'center' : '')).toLowerCase()
    open.push({ name: tag, align: said === 'middle' ? 'center' : said === 'left' || said === 'center' || said === 'right' || said === 'justify' ? said : undefined })
  }
}

/** how what stands there is aligned: the innermost that says it; '': as it comes */
export function alignmentIn(open: Around, outer: string): 'center' | 'right' | 'justify' | undefined {
  let said = outer
  for (let k = open.length - 1; k >= 0; k--)
    if (open[k].align) {
      said = open[k].align!
      break
    }
  return said === 'center' || said === 'right' || said === 'justify' ? said : undefined
}

/** the marks of runs that the elements their constructs name give them (see `wrapId`) */
export function grantedBits(mk: string | undefined): number {
  let bits = 0
  if (mk) for (const m of mk.matchAll(/(?:^| )h([\da-z]+)-/g)) bits |= parseInt(m[1], 36)
  return bits
}

/** the mark of an element around text says what marks it gives (`bits`): the document alone does not say where its underline is from */
export const wrapId = (id: string, bits: number): string => (bits ? `h${bits.toString(36)}-${id}` : id)
