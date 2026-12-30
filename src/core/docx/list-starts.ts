/**
 * Numbered lists that are pasted: which of them count on by themselves, as items of one list do, and which are a list of
 * their own, with the number they begin at and the kind of number they have (#1314).
 */
import type { PastedPara } from '../html'
import { formatNumber, readNumber } from './numbering'
import type { ParaDirty } from './types'

type Restart = NonNullable<ParaDirty['restart']>
/** a list to be made; undefined: the one the document puts numbered items in (see `ensureList`) */
type List = Omit<Restart, 'apart'> | undefined

/** the kinds of number of the lists made here, by level: an item of that kind need not say so */
const BY_LEVEL = ['decimal', 'lowerLetter', 'lowerRoman']

/** the number of an item that joins one of the document: which it is does not matter here, and none of a page comes near it */
const JOINED = 1e9

/** the numbers of the items of one list so far, by level */
type Count = (number | undefined)[]

/** an item at `level` has number `n`: what is below it counts anew */
function counted(c: Count, level: number, n: number) {
  c[level] = n
  c.length = level + 1
}

/** what the text of a page can say of a list: Word's marker ("4.", "b)", "(iv)") as the number it is and its kind */
export function markerNumber(marker: string, before?: { n: number; fmt?: string }): { n: number; fmt: string } | undefined {
  const text = /^\(?([\da-z]+)[.)]$/i.exec(marker)?.[1]
  if (!text) return undefined
  // ("i" goes on after "h", and is the first of the Roman ones elsewhere)
  if (before?.fmt && formatNumber(before.n + 1, before.fmt) === text) return { n: before.n + 1, fmt: before.fmt }
  const capital = /[A-Z]/.test(text)
  const roman = capital ? 'upperRoman' : 'lowerRoman'
  const letter = capital ? 'upperLetter' : 'lowerLetter'
  const fmts = /\d/.test(text) ? ['decimal', 'decimalZero'] : text.length > 1 || /i/i.test(text) ? [roman, letter] : [letter, roman]
  if (before?.fmt && fmts.includes(before.fmt)) fmts.unshift(before.fmt)
  for (const fmt of fmts) {
    const n = readNumber(text, fmt)
    if (n !== undefined) return { n, fmt }
  }
  return undefined
}

/**
 * The list each numbered item among `paras` goes into, in the order they come to stand in; undefined: all go where a
 * numbered item goes by itself, as those of one list do and of one that goes on (`<ol start="3">` after two items). `joins`: the
 * first one becomes part of an item that is there, whose list it is in; `kinds`: the document can say what kind of
 * number a list has; `id`: gives a new list its id.
 *
 * A copy of our own that begins in the middle of a list says which number its first item had: that is where it was cut,
 * not where a list begins. It goes on in the document's list, and what follows it goes on after it.
 */
export function listStarts(paras: PastedPara[], joins: boolean, kinds: boolean, id: () => number): Map<PastedPara, Restart | undefined> | undefined {
  const items = paras.filter((p) => p.list === 'number')
  const cutOff = (p: PastedPara | undefined) => !!p?.own && !p.own.first && (p.start ?? 1) > 1
  const cut = cutOff(items[0])
  let made = 0
  /** `own`: none of them goes into the document's list, but for those that join it */
  const run = (own: boolean, joined: boolean) => {
    made = 0
    const out = new Map<PastedPara, List>()
    // (the lists made for a paste share a definition, so they count together, and apart from what is in the document)
    const counts: { docs: Count; new: Count } = { docs: [], new: [] }
    const of = (list: List) => (list ? counts.new : counts.docs)
    /** what is known of each list of the page: its numbers there, and the list its last item went into */
    const pages = new Map<object | undefined, { c: Count; list?: { at: List }; joined?: number }>()
    /** the list of the last item at each level */
    const last: { at: List }[] = []
    /** the levels each list has an item at: the kind of number of another one can still be said */
    const levels = new Map<List, Set<number>>()
    items.forEach((p, i) => {
      const level = Math.min(8, p.level ?? 0)
      if (cut && !i) counted(counts.docs, level, p.start! - 1)
      let page = pages.get(p.listId)
      if (!page) pages.set(p.listId, (page = { c: [] }))
      const joining = joined && !i
      if (joining) page.joined = level
      let n = joining && !cut ? JOINED : (p.start ?? (page.c[level] ?? 0) + 1)
      // (the others of its list have the kind of number that item has)
      const fmt = kinds && page.joined !== level && p.fmt !== BY_LEVEL[level % 3] ? p.fmt : undefined
      const next = (list: List) => {
        const c = of(list)
        return c[level] === undefined ? (list?.lvl === level ? (list.start ?? 1) : 1) : c[level]! + 1
      }
      const fits = ({ at }: { at: List }) => next(at) === n && at?.fmts?.[level] === fmt
      const near = [page.list, ...last.slice(0, level).reverse(), last[level], own ? undefined : { at: undefined }]
      let to = joining || (cut && !i) ? { at: undefined } : near.find((x) => x && fits(x))
      // (one behind a list in that one goes on there too: also where the lists made for the paste are kept apart)
      if (!to && cut && cutOff(p)) to = { at: undefined }
      // (a list in an item is a level of the list of that item, where it can be: one list, as Word makes it)
      const above = last.slice(0, level).reverse().find((x) => x?.at)
      if (!to && above?.at && fmt && next(above.at) === n && !levels.get(above.at)!.has(level)) {
        to = above
        above.at.fmts = { ...above.at.fmts, [level]: fmt }
      }
      if (!to) {
        if (n > JOINED) n -= JOINED - 1
        const fmts = Object.fromEntries([...Object.entries(above?.at?.fmts ?? {}).filter(([l]) => Number(l) < level), ...(fmt ? [[level, fmt]] : [])])
        to = { at: { id: made++, lvl: level, ...(n !== 1 && !(cut && !i) ? { start: n } : {}), ...(Object.keys(fmts).length ? { fmts } : {}) } }
      }
      const c = of(to.at)
      for (let l = 0; l < level; l++) c[l] ??= to.at?.lvl === l ? (to.at.start ?? 1) : 1
      counted(c, level, n)
      counted(page.c, level, n)
      page.list = last[level] = to
      levels.set(to.at, (levels.get(to.at) ?? new Set()).add(level))
      out.set(p, to.at)
    })
    return out
  }
  run(false, false)
  if (!made) return undefined
  const lists = run(!joins, joins)
  if (!made) return undefined
  const ids = Array.from({ length: made }, id)
  const apart = id()
  return new Map([...lists].map(([p, l]) => [p, l && { ...l, id: ids[l.id], apart }]))
}
