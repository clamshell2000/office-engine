/**
 * The ids of shapes, and what names them: connectors are joined by them (`a:stCxn`, `a:endCxn`), animations aim at
 * them (see `timing.ts`). Shapes copied together, however they are copied, get new ids by one map, which everything
 * that names them goes through.
 */
import { getAttr, isNode, local, setAttr, type RNode } from '../raw'

/** by the id a shape had, the id its copy has */
export type IdMap = Map<number, number>

const END = /^(stCxn|endCxn)$/

/** calls `f` for every end of a connector below `n`, with the element that holds it */
function ends(n: RNode, f: (holder: RNode, end: RNode) => void) {
  for (const c of [...n.c]) {
    if (!isNode(c)) continue
    if (END.test(local(c.q))) f(n, c)
    else ends(c, f)
  }
}

function unjoin(holder: RNode, end: RNode) {
  holder.c = holder.c.filter((c) => c !== end)
  if (!holder.c.length) holder.self = true
}

/**
 * Gives the shapes of `copies`, which are copied together, ids of their own; `alloc` gives that many free ones. A
 * fallback says the shapes of its choice again, by the same ids. Returns the new id of every old one.
 */
export function renumber(copies: RNode[], alloc: (n: number) => number[]): IdMap {
  const own: RNode[] = []
  const again: RNode[] = []
  const collect = (n: RNode, fallback: boolean) => {
    if (local(n.q) === 'cNvPr') (fallback ? again : own).push(n)
    for (const c of n.c) if (isNode(c)) collect(c, fallback || local(c.q) === 'Fallback')
  }
  for (const s of copies) collect(s, false)
  const id = (n: RNode) => Number(getAttr(n, 'id'))
  const was = own.map(id)
  const extra = again.filter((c) => !was.includes(id(c)))
  const ids = alloc(own.length + extra.length)
  const now: IdMap = new Map(was.map((x, k) => [x, ids[k]]))
  extra.forEach((c, k) => now.set(id(c), ids[own.length + k]))
  for (const c of again) setAttr(c, 'id', String(now.get(id(c))))
  own.forEach((c, k) => setAttr(c, 'id', String(ids[k])))
  return now
}

/**
 * The connectors of `copies`: joined to the copies of what they were joined to. An end whose shape was not copied
 * with them lets go, as the copy is put elsewhere.
 */
export function rejoin(copies: RNode[], now: IdMap) {
  for (const s of copies) {
    ends(s, (holder, end) => {
      const to = now.get(Number(getAttr(end, 'id')))
      if (to === undefined) unjoin(holder, end)
      else setAttr(end, 'id', String(to))
    })
  }
}

/** the ids of `n` and of the shapes it holds */
export function idsIn(n: RNode, out = new Set<number>()): Set<number> {
  if (local(n.q) === 'cNvPr') out.add(Number(getAttr(n, 'id')))
  for (const c of n.c) if (isNode(c)) idsIn(c, out)
  return out
}

/**
 * Shapes were moved or resized, `moved` (with what their groups hold): a connector among them lets go of every shape
 * that was not moved with it, as PowerPoint's does when it is dragged away. `changed`: whether its place or size is
 * other than it was (an operation may name a shape and leave it where it stands).
 */
export function letGo(moved: RNode[], changed: (shape: RNode) => boolean) {
  const along = new Set<number>()
  for (const s of moved) idsIn(s, along)
  for (const s of moved) {
    if (!changed(s)) continue
    ends(s, (holder, end) => {
      if (!along.has(Number(getAttr(end, 'id')))) unjoin(holder, end)
    })
  }
}
