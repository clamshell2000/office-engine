/**
 * What a block of a document IS, asked by everything that says it to a reader: the view (roles for screen readers), the
 * web page and Markdown downloads, the PDF (bookmarks and tags) and the outline panel. None of them has a rule of its own.
 */
import { dict } from '../dict'
import { formatNumber } from './numbering'
import type { Block, ListMarker, Paragraph, RunLangs, RunStyle } from './types'

/** the level of a heading, 1 to 9 (outline levels 0-8; 9 is body text); undefined: no heading. An output caps it. */
export function headingLevel(p: Paragraph): number | undefined {
  const o = p.ps.outline
  return o !== undefined && o >= 0 && o <= 8 ? o + 1 : undefined
}

export interface ListItem {
  bullet: boolean
  depth: number
  label: string
  /** the number HTML and Markdown can give the item (undefined: its marker is one they cannot number by) */
  n?: number
  type?: string
  delim: '.' | ')'
}

const TYPES: Record<string, string> = dict({ decimal: '1', lowerLetter: 'a', upperLetter: 'A', lowerRoman: 'i', upperRoman: 'I' })

/** the paragraph as a list item: its marker. How deep it is, its neighbours say: see `ListLevels` */
export function listItem(p: Paragraph): Omit<ListItem, 'depth'> | null {
  if (!p.marker) return null
  const label = p.marker.text.trim()
  const m = /^([\da-zA-Z]+)([.)])$/.exec(label)
  const bullet = !label || (p.lst ? p.lst === 'bullet' : !/^[\da-zA-Z]{1,4}[.)]$/.test(label))
  const item: Omit<ListItem, 'depth'> = { bullet, label, delim: m?.[2] === ')' ? ')' : '.' }
  if (bullet || !m) return item
  const num = p.marker.num
  if (num) {
    if (TYPES[num.fmt] && formatNumber(num.n, num.fmt) === m[1]) return { ...item, n: num.n, type: TYPES[num.fmt] }
  } else if (/^\d+$/.test(m[1])) return { ...item, n: Number(m[1]), type: '1' }
  return item
}

/** a list item that later ones may stand in */
interface Above {
  list: string
  /** its level in its list (w:ilvl) */
  ilvl: number
  indent: number
  /** the levels its indent makes, 36 pt each */
  steps: number
  depth: number
}

/** a list whose items stand this much further in (pt) than those right above it is in them: less than a level of any of Word's own lists */
const DEEPER = 12

/**
 * How deep the list items of a body, a cell, a header stand, asked block by block in their order. Within one list
 * (w:numId) the level the file gives an item says it: Word's own 1. / 1.1. / 1.1.1. goes in by 21.6 pt a level, others by
 * other steps. Of two lists the indents say it, and so they do for an item set further in by hand.
 */
export class ListLevels {
  private open: Above[] = []
  /** the block before is a list item too */
  private near = false

  /** something else stands between the item before and the next */
  apart() {
    this.near = false
  }

  /** the block as a list item, with its depth (0: the top); null: it is none. `headings`: a heading with a number is one too */
  item(b: Block, headings = false): ListItem | null {
    const item = b.t === 'p' && (headings || !headingLevel(b)) ? listItem(b) : null
    if (!item) {
      this.apart()
      return null
    }
    const p = b as Paragraph
    const indent = p.ps.indL ?? 36
    // (a depth beyond Word's nine levels says nothing: a file cannot nest what is made of it without end)
    const steps = Math.min(8, Math.max(0, Math.round((indent - 36) / 36)))
    const q: Above = { list: p.marker!.list ?? '', ilvl: Math.min(8, Math.max(0, p.ilvl ?? 0)), indent, steps, depth: 0 }
    q.depth = Math.min(8, this.depthOf(q))
    this.open.push(q)
    this.near = true
    return { ...item, depth: q.depth }
  }

  private depthOf(q: Above): number {
    for (let top = this.open.at(-1); top; top = this.open.at(-1)) {
      const same = top.list === q.list
      if (same ? q.ilvl > top.ilvl || (q.ilvl === top.ilvl && q.steps > top.steps) : this.near && (q.steps > top.steps || q.indent - top.indent >= DEEPER))
        // (a level of the list may be left out, and is counted)
        return same ? top.depth + Math.max(1, q.ilvl - top.ilvl) : Math.max(top.depth + 1, q.steps, q.ilvl)
      this.open.pop()
      if (same && q.ilvl === top.ilvl && q.steps === top.steps) return top.depth
    }
    return Math.max(q.ilvl, q.steps)
  }
}

/** an item's place: its level (1 the top), and which of how many items of its list at that level it is */
export interface ListPlace {
  level: number
  pos: number
  size: number
}

/**
 * The places of the list items among `blocks` (a body, a cell, a header: a table's cells are asked for on their own),
 * by marker (a paragraph copied to show a note's number keeps it). A heading with a number is a heading, not an item.
 * Items of one list (w:numId) stay one set across what stands between them, until an item of a level above, or, of a
 * numbered list, a number that starts over; a heading ends the sets of bullets.
 */
export function listPlaces(blocks: Block[]): Map<ListMarker, ListPlace> {
  const places = new Map<ListMarker, ListPlace>()
  interface Set_ {
    level: number
    bullet: boolean
    items: ListMarker[]
  }
  /** the open sets of each list, the outermost first, and how many headings there were when it was last looked at */
  const lists = new Map<string, { open: Set_[]; headings: number }>()
  let headings = 0
  const levels = new ListLevels()
  const close = (s: Set_) => s.items.forEach((m, i) => places.set(m, { level: s.level, pos: i + 1, size: s.items.length }))
  for (const b of blocks) {
    const item = levels.item(b)
    if (b.t !== 'p') continue
    if (headingLevel(b)) {
      // (the bullet sets it ends are closed when their list is next looked at: nothing joins them until then, and to
      // visit every list at every heading takes the square of their number)
      headings++
      continue
    }
    if (!item) continue
    const id = b.marker!.list ?? ''
    let of = lists.get(id)
    if (!of) lists.set(id, (of = { open: [], headings }))
    const open = of.open
    if (of.headings !== headings) {
      of.headings = headings
      while (open.length && open[open.length - 1].bullet) close(open.pop()!)
    }
    const level = item.depth + 1
    while (open.length && open[open.length - 1].level > level) close(open.pop()!)
    let set = open[open.length - 1]
    if (set?.level === level) {
      const last = set.items[set.items.length - 1].num
      if (b.marker!.num && last && b.marker!.num.n <= last.n) {
        close(open.pop()!)
        set = undefined!
      }
    }
    if (set?.level !== level) open.push((set = { level, bullet: item.bullet, items: [] }))
    set.items.push(b.marker!)
  }
  for (const { open } of lists.values()) open.forEach(close)
  return places
}

/** the leading rows marked as header rows (w:tblHeader): repeated on each page, and the column headers of the rest */
export function headerRows(rows: { header?: boolean }[]): number {
  let n = 0
  while (n < rows.length && rows[n].header) n++
  return n
}

/** a language tag as it may go into a `lang` attribute or a PDF: the shape of BCP 47, else nothing */
export const cleanLang = (tag: string | undefined): string | undefined => (tag && /^[A-Za-z]{2,8}(-[A-Za-z0-9]{1,8})*$/.test(tag) ? tag : undefined)

const EAST_ASIAN = /[\u1100-\u11ff\u2e80-\u9fff\ua960-\ua97f\uac00-\ud7ff\uf900-\ufaff\uff00-\uffef]/
const RIGHT_TO_LEFT = /[\u0590-\u08ff\ufb1d-\ufdff\ufe70-\ufefc]/

/**
 * A text run's style as it says its language: `lang` alone, the one of the script its `text` is written in, and only
 * where it differs from the document's (`doc`: that of its default text).
 */
export function spoken(s: RunStyle, text: string, doc: RunLangs): RunStyle {
  if (s.lang === undefined && s.langEa === undefined && s.langBidi === undefined) return s
  const { lang, langEa, langBidi, ...rest } = s
  const own = cleanLang(RIGHT_TO_LEFT.test(text) ? langBidi : EAST_ASIAN.test(text) ? langEa : lang)
  return own && own.toLowerCase() !== doc.lang?.toLowerCase() ? { ...rest, lang: own } : rest
}
