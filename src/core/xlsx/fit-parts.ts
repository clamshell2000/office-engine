/**
 * Parts of a workbook that say again what other parts say, brought to agree with them as a file is written: the fields
 * of a query table with the columns of its table, the caches of slicers and timelines with the pivot tables and tables
 * there are. Excel offers to repair a workbook where they do not. Every change goes through here, whatever made it.
 */
import { relsOfType, type OpcPackage, type Rel } from '../opc'
import { el, getAttr, isNode, kidOf, kidsOf, local, parseRaw, prefixOf, rootEl, serialize, setAttr, type RChild, type RNode } from '../raw'
import { patchSheetTail } from './comments'
import type { SheetInfo } from './types'

const relsOf = async (pkg: OpcPackage, path: string): Promise<Rel[]> => [...(await pkg.rels(path)).values()].filter((r) => !r.external && pkg.has(r.target))

const readRoot = async (pkg: OpcPackage, path: string) => {
  const nodes = parseRaw(await pkg.text(path))
  return { nodes, root: rootEl(nodes) }
}

/** `n` and all it holds, each with what holds it */
function walk(n: RNode, fn: (n: RNode, parent: RNode) => void) {
  for (const k of n.c)
    if (isNode(k)) {
      fn(k, n)
      walk(k, fn)
    }
}

const drop = (parent: RNode, child: RChild) => void parent.c.splice(parent.c.indexOf(child), 1)

/**
 * A query table has a field for each column of its table, named by it (`queryTableFieldId`): a column made here gets
 * one bound to no data, as Excel gives it, and the field of a column that is gone goes with it.
 */
export async function fitQueryTables(pkg: OpcPackage, sheets: SheetInfo[]): Promise<void> {
  for (const s of sheets) {
    for (const t of await relsOf(pkg, s.path)) {
      if (!t.type.endsWith('/table')) continue
      const query = (await relsOf(pkg, t.target)).find((r) => r.type.endsWith('/queryTable'))
      if (!query) continue
      const table = await readRoot(pkg, t.target)
      const read = await readRoot(pkg, query.target)
      const refresh = kidOf(read.root, 'queryTableRefresh')
      const list = kidOf(refresh, 'queryTableFields')
      const columns = kidsOf(kidOf(table.root, 'tableColumns'), 'tableColumn')
      const fields = kidsOf(list, 'queryTableField')
      const named = new Set(columns.map((c) => getAttr(c, 'queryTableFieldId')).filter((id) => id !== undefined))
      // (a table whose columns name no field says nothing to go by)
      if (!refresh || !list || !named.size) continue
      const ids = new Set(fields.map((f) => getAttr(f, 'id')!))
      const lacking = columns.filter((c) => !ids.has(getAttr(c, 'queryTableFieldId') ?? ''))
      // (a field that shows in no column, as one filled down by the query, has no `tableColumnId`)
      const gone = fields.filter((f) => getAttr(f, 'tableColumnId') !== undefined && !named.has(getAttr(f, 'id')!))
      if (!lacking.length && !gone.length) continue
      for (const f of gone) drop(list, f)
      let next = Math.max(Number(getAttr(refresh, 'nextId') ?? 1) || 1, ...fields.map((f) => (Number(getAttr(f, 'id')) || 0) + 1))
      for (const c of lacking) {
        const id = String(next++)
        setAttr(c, 'queryTableFieldId', id)
        const field = el(prefixOf(list.q) + 'queryTableField', { id, dataBound: '0', tableColumnId: getAttr(c, 'id') })
        // (the fields are in the order of their columns)
        const before = columns.slice(0, columns.indexOf(c)).reverse()
        const after = before.map((b) => kidsOf(list, 'queryTableField').find((f) => getAttr(f, 'id') === getAttr(b, 'queryTableFieldId'))).find((f) => f)
        list.c.splice(after ? list.c.indexOf(after) + 1 : 0, 0, field)
        list.self = false
      }
      setAttr(list, 'count', String(kidsOf(list, 'queryTableField').length))
      setAttr(refresh, 'nextId', String(next))
      pkg.setPart(query.target, serialize(read.nodes))
      if (lacking.length) pkg.setPart(t.target, serialize(table.nodes))
    }
  }
}

/** the parts a slicer and a timeline are of: the relationship of the workbook to a cache, of a sheet to the part with its views */
const KINDS = [
  { cache: 'slicerCache', view: 'slicer' },
  { cache: 'timelineCache', view: 'timeline' },
]

/**
 * The caches of slicers and timelines are parts of the workbook: one whose pivot tables, or table, are all gone (their
 * sheet was deleted) goes, with its entry in the workbook, its name, and the slicers on other sheets that show it.
 */
export async function dropOrphanSlicers(pkg: OpcPackage, mainPath: string, sheets: SheetInfo[]): Promise<void> {
  const main = await pkg.rels(mainPath)
  const caches = KINDS.flatMap((k) => relsOfType(main, k.cache).map((r) => ({ ...r, ...k }))).filter((r) => !r.external && pkg.has(r.target))
  if (!caches.length) return
  const book = await readRoot(pkg, mainPath)
  if (!book.root) return
  const sheetIds = new Map<string, string>()
  for (const s of kidsOf(kidOf(book.root, 'sheets'), 'sheet')) {
    const target = main.get(getAttr(s, 'id', true) ?? '')?.target
    if (target) sheetIds.set(getAttr(s, 'sheetId') ?? '', target)
  }
  /** the pivot tables there are, as a cache names one: by its sheet and its name */
  const pivots = new Set<string>()
  const tables = new Set<string>()
  for (const [id, path] of sheetIds) {
    if (!pkg.has(path)) continue
    for (const r of await relsOf(pkg, path)) {
      const of = r.type.endsWith('/pivotTable') ? pivots : r.type.endsWith('/table') ? tables : undefined
      if (!of) continue
      const { root } = await readRoot(pkg, r.target)
      if (root) of.add(of === pivots ? `${id}\n${getAttr(root, 'name')}` : getAttr(root, 'id')!)
    }
  }
  const gone: { rel: Rel; view: string; name: string }[] = []
  for (const c of caches) {
    const { nodes, root } = await readRoot(pkg, c.target)
    if (!root) continue
    const list = kidOf(root, 'pivotTables')
    const named = kidsOf(list, 'pivotTable')
    const lost = named.filter((p) => !pivots.has(`${getAttr(p, 'tabId')}\n${getAttr(p, 'name')}`))
    let table: string | undefined
    walk(root, (n) => {
      if (local(n.q) === 'tableSlicerCache') table = getAttr(n, 'tableId')
    })
    if ((named.length && lost.length === named.length) || (table !== undefined && !tables.has(table))) gone.push({ rel: c, view: c.view, name: getAttr(root, 'name') ?? '' })
    else if (lost.length) {
      for (const p of lost) drop(list!, p)
      pkg.setPart(c.target, serialize(nodes))
    }
  }
  if (!gone.length) return
  const rids = new Set(gone.map((g) => g.rel.id))
  const names = new Set(gone.map((g) => g.name))
  // out of the workbook's extension list, with the lists left empty, and their names out of the defined names
  const prune = (n: RNode) => {
    n.c = n.c.filter((k) => {
      if (!isNode(k)) return true
      if (/Cache(Ref)?$/.test(local(k.q)) && rids.has(getAttr(k, 'id', true) ?? '')) return false
      if (local(k.q) === 'definedName') return !names.has(getAttr(k, 'name') ?? '')
      const held = k.c.some(isNode)
      prune(k)
      return !held || k.c.some(isNode) || !['slicerCaches', 'timelineCacheRefs', 'ext', 'extLst', 'definedNames'].includes(local(k.q))
    })
  }
  prune(book.root)
  pkg.setPart(mainPath, serialize(book.nodes))
  await pkg.removeParts(gone.map((g) => g.rel.target))
  for (const s of sheets) await dropViews(pkg, s.path, new Set(gone.map((g) => `${g.view}\n${g.name}`)))
}

/** the slicers and timelines of the sheet at `path` whose cache is gone (`lost`: kind and name of it) go: their part, their frames */
async function dropViews(pkg: OpcPackage, path: string, lost: Set<string>): Promise<void> {
  const rels = await relsOf(pkg, path)
  const shown = new Set<string>()
  const emptied: Rel[] = []
  for (const r of rels) {
    const kind = KINDS.find((k) => r.type.endsWith('/' + k.view))
    if (!kind) continue
    const { nodes, root } = await readRoot(pkg, r.target)
    if (!root) continue
    const out = kidsOf(root, kind.view).filter((v) => lost.has(`${kind.view}\n${getAttr(v, 'cache')}`))
    if (!out.length) continue
    for (const v of out) {
      shown.add(getAttr(v, 'name') ?? '')
      drop(root, v)
    }
    if (kidsOf(root, kind.view).length) pkg.setPart(r.target, serialize(nodes))
    else emptied.push(r)
  }
  if (!shown.size) return
  for (const d of rels.filter((r) => r.type.endsWith('/drawing'))) {
    const { nodes, root } = await readRoot(pkg, d.target)
    if (!root) continue
    const holds = (n: RNode): boolean => n.c.some((k) => isNode(k) && ((/^(time)?slicer$/.test(local(k.q)) && shown.has(getAttr(k, 'name') ?? '')) || holds(k)))
    const before = root.c.length
    root.c = root.c.filter((a) => !(isNode(a) && /Anchor$|AlternateContent$/.test(local(a.q)) && holds(a)))
    if (root.c.length !== before) pkg.setPart(d.target, serialize(nodes))
  }
  if (!emptied.length) return
  const ids = new Set(emptied.map((r) => r.id))
  await pkg.removeParts(emptied.map((r) => r.target))
  // what follows the rows names each part: that entry goes, and the lists left empty
  patchSheetTail(pkg, path, (tail) => {
    let out = tail
    for (const id of ids) out = out.replace(new RegExp(`<([\\w.-]+:)?(?:slicer|timelineRef)\\b[^>]*\\sr:id="${id}"[^>]*?/>`, 'g'), '')
    for (const list of ['slicerList', 'timelineRefs', 'ext', 'extLst']) out = out.replace(new RegExp(`<((?:[\\w.-]+:)?)${list}\\b[^>]*>\\s*</\\1${list}>`, 'g'), '')
    return out
  })
}
