/**
 * The lists of an HTML file that is saved: how deep each item stands. The merge (plainmerge.ts) writes an item that is new,
 * or was set in or out, beside the one before it. Here the `<ul>` and `<ol>` around the items are made what the document
 * says: only what stands between two items is written again, and only where the document has them otherwise than the source;
 * what an item holds stays where it is, byte for byte.
 */
import { kindOf as numbersOf, numberIn, type LElement, type LNode, type LText } from './html'

export interface ListSplice {
  from: number
  to: number
  text: string
}

/** what the document says of an item of the source */
export interface WantedItem {
  /** how deep it stands, 0: the top */
  level: number
  /** 1: bulleted, 2: numbered */
  kind: number
  /** the number it has on the page, and its kind (a `w:numFmt`) */
  num?: number
  fmt?: string
  /** it is new, or not what it was: its number, and those after it, are looked at too */
  touched: boolean
}

/** what writes the tags of the file */
export interface ListTags {
  name(tag: string): string
  /** the start tag of an element without these attributes, and what says it is the one of its kind */
  without(el: LElement, ...drop: string[]): string
}

const LISTS = new Set(['UL', 'OL'])

const TYPES = new Map([['lowerLetter', 'a'], ['upperLetter', 'A'], ['lowerRoman', 'i'], ['upperRoman', 'I']])
/** what the start tag of an `<ol>` made here says: the number it begins at, and the kind of its numbers */
export const olSays = (num: number | undefined, fmt: string | undefined) => (num !== undefined && num !== 1 ? ` start="${num}"` : '') + (fmt && TYPES.has(fmt) ? ` type="${TYPES.get(fmt)}"` : '')


/** whether the `<ol>` numbers its items as `fmt` says (not said: any does) */
const numbers = (list: LElement, fmt: string | undefined) => fmt === undefined || (numbersOf(list, list.style) ?? 'decimal') === fmt
/** its start tag, made to number them so */
function retyped(tag: string, fmt: string | undefined): string {
  const text = tag
    .replace(/\s+type\s*=\s*(?:"[^"]*"|'[^']*'|[^\s"'>]+)/i, '')
    .replace(/(\sstyle\s*=\s*["']?)([^"'>]*)/i, (_, name: string, css: string) => name + css.split(';').filter((d) => !/^\s*list-style(?:-type)?\s*:/i.test(d)).join(';'))
    .replace(/\sstyle\s*=\s*(?:""|''|(?=[\s>]))/i, '')
  return text.replace(/^<[a-z]+/i, (t) => t + olSays(undefined, fmt))
}

const isList = (n: LNode): boolean => n.nodeType === 1 && LISTS.has((n as LElement).tagName)
const isItem = (n: LNode): boolean => n.nodeType === 1 && (n as LElement).tagName === 'LI'
const blank = (n: LNode): n is LText => n.nodeType === 3 && /^[ \t\r\n\f]*$/.test((n as LText).textContent)
const kindOf = (list: LElement) => (list.tagName === 'OL' ? 2 : 1)
const startOf = (n: LNode) => (n.nodeType === 3 ? (n as LText).segs[0] : (n as LElement).from)

/** a `<ul>`, an `<ol>` or an `<li>` of the source, or one made here */
interface Box {
  el?: LElement
  list: boolean
  kind: number
  /** its start tag, where it is not the one of `el` */
  open?: string
  /** of a list, the number its last item has by itself; of an item, the list it is in */
  last?: number
  /** of a numbered list, the kind of its numbers */
  fmt?: string
  /** where its tags stand on lines of their own: what goes before them */
  pad: string
}

/** a stretch of the source that stays as it is: an item with its start tag, or what an item holds behind a list in it */
interface Part {
  from: number
  to: number
  li: LElement
  /** the item begins here (else: more of it) */
  first: boolean
  /** the lists and items of the source it stands in, the outermost first; of an item, itself last */
  path: LElement[]
  want?: WantedItem
  /** how deep it stood in these lists, and does now */
  was: number
  level: number
  kind: number
}

/** the changes to `src` that give its items the levels of `wanted`. `shown`: the elements around what the document shows */
export function nestLists(src: string, root: LElement, wanted: Map<LElement, WantedItem>, shown: Set<LElement>, tags: ListTags, eol: string): ListSplice[] {
  const out: ListSplice[] = []
  const todo: [LElement, number][] = [[root, 0]]
  while (todo.length) {
    const [el, depth] = todo.pop()!
    const kids = el.childNodes
    for (let i = 0; i < kids.length; i++) {
      const k = kids[i]
      if (k.nodeType !== 1) continue
      // (the lists of a cell count from its own edge, as they are read)
      const within = /^(?:TD|TH|CAPTION)$/.test((k as LElement).tagName) ? 0 : depth
      if (!isList(k)) {
        todo.push([k as LElement, within])
        continue
      }
      // lists one after another: an item can go from one into the other
      const row = [k as LElement]
      let end = i
      for (let n = i + 1; n < kids.length && (isList(kids[n]) || blank(kids[n])); n++) if (isList(kids[n])) row.push(kids[(end = n)] as LElement)
      i = end
      const run = new Run(src, row, depth, wanted, shown, tags, eol)
      for (const [inner, d] of run.others) todo.push([inner, d])
      out.push(...run.splices())
    }
  }
  return out
}

/** lists of the source that stand one after another, and the lists right in their items */
class Run {
  private parts: Part[] = []
  /** what else their items hold: other lists can be in it */
  readonly others: [LElement, number][] = []
  /** what stands among the items and shows nothing: it stays between them */
  private loose: LElement[] = []
  /** something stands among the items that is of none */
  private odd = false
  private touched = false
  /** the lists of the source that are written already */
  private used = new Set<LElement>()

  constructor(
    private src: string,
    private row: LElement[],
    private depth: number,
    private wanted: Map<LElement, WantedItem>,
    private shown: Set<LElement>,
    private tags: ListTags,
    private eol: string,
  ) {
    for (const list of row) this.read(list, [], 0)
    this.loose.sort((a, b) => a.from - b.from)
  }

  private read(first: LElement, around: LElement[], level: number) {
    // (without calling itself: a file can nest lists as deep as it likes)
    const todo: (() => void)[] = []
    const listOf = (list: LElement, path: LElement[], level: number) => {
      const inner = [...path, list]
      const steps: (() => void)[] = []
      for (const k of list.childNodes) {
        if (blank(k)) continue
        if (isItem(k)) steps.push(() => itemOf(k as LElement, inner, level))
        else if (isList(k)) steps.push(() => listOf(k as LElement, inner, level + 1))
        else if (k.nodeType === 1 && !this.shown.has(k as LElement)) this.loose.push(k as LElement)
        else this.odd = true
      }
      todo.push(...steps.reverse())
    }
    const itemOf = (li: LElement, path: LElement[], level: number) => {
      const own = [...path, li]
      const want = this.wanted.get(li)
      const kind = kindOf(path[path.length - 1])
      if (want?.touched || (want && want.level - this.depth !== Math.min(8, level + this.depth) - this.depth)) this.touched = true
      const steps: (() => void)[] = []
      let begun = false
      let part: Part | undefined
      const more = (from: number, to: number, first: boolean) => {
        part = { from, to, li, first, path: own, want, was: level, level: want && want.level !== Math.min(8, level + this.depth) ? want.level - this.depth : level, kind: want?.kind ?? kind }
        const made = part
        steps.push(() => void this.parts.push(made))
      }
      for (const k of li.childNodes) {
        if (isList(k)) {
          // (its text is gone, or it never had any: the list is all it holds, and its own mark is shown beside that of the list)
          if (!begun && want) more(li.from, li.inner, true)
          begun = true
          part = undefined
          steps.push(() => listOf(k as LElement, own, level + 1))
          continue
        }
        if (blank(k)) continue
        if (k.nodeType === 1) this.others.push([k as LElement, this.depth + level + 1])
        const to = this.endOf(k)
        if (part) part.to = to
        else more(begun ? startOf(k) : li.from, to, !begun)
        begun = true
      }
      if (!begun) more(li.from, li.inner, true)
      todo.push(...steps.reverse())
    }
    listOf(first, around, level)
    while (todo.length) todo.pop()!()
  }

  /** where the node ends, but for white space */
  private endOf(n: LNode): number {
    if (n.nodeType === 1) return (n as LElement).to
    const { segs } = n as LText
    let at = segs[segs.length - 1]
    while (at > segs[0] && ' \t\r\n\f'.includes(this.src[at - 1])) at--
    return at
  }

  /** the line break and the white space before `at`, when nothing else is before it on its line; else '' */
  private pad(at: number): string {
    let k = at
    while (k > 0 && (this.src[k - 1] === ' ' || this.src[k - 1] === '\t')) k--
    return k > 0 && (this.src[k - 1] === '\n' || this.src[k - 1] === '\r') ? this.eol + this.src.slice(k, at) : ''
  }

  splices(): ListSplice[] {
    const { parts } = this
    if (!this.touched || this.odd || !parts.length || parts.some((p) => p.level < 0)) return []
    const paths = this.nest()
    if (!paths) return []
    const out: ListSplice[] = []
    let before: Box[] = []
    for (let n = 0; n <= parts.length; n++) {
      const [a, b] = [parts[n - 1], parts[n]] as [Part | undefined, Part | undefined]
      const now = b ? paths[n] : []
      if (!this.same(a?.path ?? [], b?.path ?? [], before, now)) {
        const [from, to] = [a ? a.to : this.row[0].from, b ? b.from : this.row[this.row.length - 1].to]
        out.push({ from, to, text: this.between(from, to, before, now, b?.first ?? false) })
      }
      before = now
    }
    return [...out, ...this.numbers(paths)]
  }

  /** whether from one part to the next the same lists and items end and begin as in the source */
  private same(a: LElement[], b: LElement[], from: Box[], to: Box[]): boolean {
    let k = 0
    while (k < a.length && a[k] === b[k]) k++
    let n = 0
    while (n < from.length && from[n] === to[n]) n++
    if (a.length - k !== from.length - n || b.length - k !== to.length - n) return false
    for (let i = k; i < a.length; i++) if (a[i].tagName !== (from[n + i - k].list ? (from[n + i - k].kind === 2 ? 'OL' : 'UL') : 'LI')) return false
    for (let i = k; i < b.length; i++) if (b[i] !== to[n + i - k].el || to[n + i - k].open !== undefined) return false
    return true
  }

  /** what of [from, to) shows nothing and stays: comments, scripts, hidden elements */
  private unseen(from: number, to: number): string {
    let text = ''
    const comments = (a: number, b: number) => (this.src.slice(a, b).match(/<!--[^]*?-->/g) ?? []).join('')
    for (; this.at < this.loose.length && this.loose[this.at].from < to; this.at++) {
      const el = this.loose[this.at]
      if (el.from < from) continue
      text += comments(from, el.from) + this.src.slice(el.from, el.to)
      from = el.to
    }
    return text + comments(from, to)
  }
  /** the first of `loose` not come to yet */
  private at = 0

  /** what ends and begins the lists and items between two parts, in place of [`a`, `b`) of the source */
  private between(a: number, b: number, from: Box[], to: Box[], item: boolean): string {
    let text = this.unseen(a, b)
    let n = 0
    while (n < from.length && from[n] === to[n]) n++
    for (let i = from.length - 1; i >= n; i--) {
      // (behind a list its item ends on a line of its own)
      if (from[i].list || i < from.length - 1) text += from[i].pad
      text += `</${this.tags.name(from[i].list ? (from[i].kind === 2 ? 'ol' : 'ul') : 'li')}>`
    }
    for (let i = n; i < to.length; i++) {
      // (the first of all stands where the first list of the source does)
      if (i || a > this.row[0].from) text += to[i].pad
      // (the tag of the item itself is with what it holds)
      if (i < to.length - 1 || !item) text += to[i].open ?? this.src.slice(to[i].el!.from, to[i].el!.inner)
    }
    if (!item && to.length) text += to[to.length - 1].pad
    return text
  }

  /** the lists and items around each part, as the document has them */
  private nest(): Box[][] | null {
    const { parts, src } = this
    const spread = this.parts.some((p) => p.first && this.pad(p.from))
    const first = parts.find((p) => p.first && this.pad(p.from))
    const step = first ? this.step(first) : ''
    const under = (box: Box | undefined) => (box ? (spread ? (box.pad || this.eol) + step : '') : (this.pad(this.row[0].from) || (spread ? this.eol : '')))
    /** the lists of the source that keep an item where it stood */
    const stay = new Set(parts.filter((p) => p.first && p.level === p.was).map((p) => p.path[p.path.length - 2]))
    const stack: Box[] = []
    const lists = () => stack.reduce((n, b) => n + +b.list, 0)
    const out: Box[][] = []
    /** ends lists until `n` of them are open; `item`: and the item in the last of them */
    const close = (n: number, item: boolean) => {
      while (lists() > n) stack.pop()
      if (item && stack.length && !stack[stack.length - 1].list) stack.pop()
    }
    const open = (el: LElement | undefined, kind: number, num: number | undefined, whole: boolean, fmt?: string) => {
      const own = el && src.slice(el.from, el.inner)
      const start = kind === 2 && num !== undefined && num !== 1 ? ` start="${num}"` : ''
      const said = el && kind === 2 ? numberIn(el.getAttribute('start')) ?? 1 : undefined
      const typed = !el || kind === 1 || numbers(el, fmt)
      const asIs = !!el && typed && (whole || kind === 1 || num === undefined || said === num)
      if (el) this.used.add(el)
      stack.push({
        el,
        list: true,
        kind,
        ...(asIs ? {} : { open: own ? (typed ? own : retyped(own, fmt)).replace(/\s+start\s*=\s*(?:"[^"]*"|'[^']*'|[^\s"'>]+)/i, '').replace(/^<[a-z]+/i, (t) => t + start) : `<${this.tags.name(kind === 2 ? 'ol' : 'ul')}${kind === 2 ? olSays(num, fmt) : ''}>` }),
        last: (asIs && el ? (said ?? 1) : (num ?? 1)) - 1,
        ...(kind === 2 ? { fmt: fmt ?? (el ? (numbersOf(el, el.style) ?? 'decimal') : undefined) } : {}),
        pad: (el && this.pad(el.from)) || under(stack[stack.length - 1]),
      })
    }
    for (const [n, p] of parts.entries()) {
      if (!p.first) {
        // more of an item: in the item that is open where it stood
        if (!stack.length) return null
        close(p.level + 1, false)
        out.push([...stack])
        continue
      }
      const own = p.path[p.path.length - 2]
      const { level, kind } = p
      const num = p.want?.num
      close(level + 1, false)
      const top = lists() === level + 1 ? stack[stack.length - (stack[stack.length - 1].list ? 1 : 2)] : undefined
      if (top && this.joins(top, p, parts[n - 1])) close(level + 1, true)
      else {
        close(level, false)
        for (let l = lists(); l < level; l = lists()) {
          // (a level between: the list, and the item, of the source, where it has one that is not written yet. Else the
          // list alone, right in the one around it: an item with nothing in it would show its mark)
          const at = this.listAt(p, l)
          const el = at && !this.used.has(at) ? at : undefined
          open(el, el ? kindOf(el) : kind, undefined, true)
          const li = p.path[p.path.indexOf(at!) + 1]
          if (el && isList(li)) continue
          if (!el || li === p.li) continue
          const list = stack[stack.length - 1]
          list.last = (list.last ?? 0) + 1
          stack.push({ el: li, list: false, kind: 0, pad: this.pad(li.from) || under(list) })
        }
        const mine = !this.used.has(own) && kindOf(own) === kind && (level === p.was || !stay.has(own))
        // (its own list, unless others stay in that where this item does not; else the one that stood there of an item further on, which goes on in it)
        const next = mine ? undefined : this.ahead(n)
        open(mine ? own : next, kind, num, mine && own.childNodes.find(isItem) === p.li, p.want?.fmt)
      }
      const list = stack[stack.length - 1]
      list.last = (list.last ?? 0) + 1
      stack.push({ el: p.li, list: false, kind: 0, last: list.last, pad: (list.el === own && this.pad(p.from)) || under(list) })
      if (num !== undefined) list.last = num
      out.push([...stack])
    }
    return out
  }

  /** the indent from a list to its items, or from an item to a list in it */
  private step(p: Part): string {
    const own = this.pad(p.from)
    const list = this.pad(p.path[p.path.length - 2].from)
    return list && own.startsWith(list) ? own.slice(list.length) : own.length > this.eol.length && !list ? own.slice(this.eol.length) : ''
  }

  /** the list of the source that is around `p` at a level */
  private listAt(p: Part, level: number): LElement | undefined {
    return p.path.filter((el) => LISTS.has(el.tagName))[level]
  }

  /** the list at the level of `parts[n]` that comes next, when it can begin with that part */
  private ahead(n: number): LElement | undefined {
    const { level, kind, want } = this.parts[n]
    let k = n + 1
    while (k < this.parts.length && (!this.parts[k].first || this.parts[k].level > level)) k++
    const next = this.parts[k]
    if (!next || next.level !== level || next.kind !== kind) return undefined
    const list = next.path[next.path.length - 2]
    const goes = kind === 1 || (want?.num !== undefined && next.want?.num === want.num + 1)
    return goes && !this.used.has(list) && kindOf(list) === kind ? list : undefined
  }

  /** whether `p` is the next item of the open list `top` */
  private joins(top: Box, p: Part, before: Part): boolean {
    if (top.kind !== p.kind || (top.fmt !== undefined && p.want?.fmt !== undefined && top.fmt !== p.want.fmt)) return false
    const own = p.path[p.path.length - 2]
    if (top.el === own) return true
    // (two lists the source has one right after the other are two)
    if (!this.used.has(own) && p.level === p.was && before.level === p.level && before.was === p.was && kindOf(own) === p.kind) return false
    if (!this.used.has(own) && p.level === p.was && top.el && this.tags.without(top.el, 'start') !== this.tags.without(own, 'start')) return false
    return p.kind === 1 || p.want?.num === undefined || top.last === undefined || p.want.num === top.last + 1
  }

  /** the items whose number is not the one they have by themselves say it */
  private numbers(paths: Box[][]): ListSplice[] {
    const out: ListSplice[] = []
    this.parts.forEach((p, n) => {
      const num = p.want?.num
      const list = paths[n][paths[n].length - 2]
      if (!p.first || p.kind !== 2 || num === undefined || (list.el && list.el.getAttribute('reversed') !== null)) return
      const said = p.li.getAttribute('value')
      const by = paths[n][paths[n].length - 1].last
      if (said === null ? by === num : numberIn(said) === num) return
      const at = p.li.from + p.li.tagName.length + 1
      const old = /\svalue\s*=\s*(?:"[^"]*"|'[^']*'|[^\s"'>]+)/i.exec(this.src.slice(at, p.li.inner))
      if (old) out.push({ from: at + old.index, to: at + old.index + old[0].length, text: by === num ? '' : ` value="${num}"` })
      else out.push({ from: at, to: at, text: ` value="${num}"` })
    })
    return out
  }
}
