/**
 * What a shape names outside of the slide, by no relationship: the style of a table by its GUID
 * (`ppt/tableStyles.xml`), and the custom show a click opens by its number (`p:custShowLst` of the presentation).
 * A copy takes them along for a paste into another deck.
 */
import { relOfType } from '../opc'
import { getAttr, isNode, kidsOf, local, parseRaw, rootEl, serialize, walkOoxml, type RNode } from '../raw'
import { attrValue } from '../xml'
import type { PptxPresentation } from './parser'

const STYLES_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles'
const STYLES_CT = 'application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml'
const DEFAULT_STYLE = '{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}'
const SHOW = /^ppaction:\/\/customshow\?(?:.*&)?id=(\d+)/

/** the GUIDs of the table styles the shapes name */
export function stylesUsed(shapes: RNode[]): Set<string> {
  const out = new Set<string>()
  for (const s of shapes) {
    walkOoxml(s, (n) => {
      if (local(n.q) !== 'tableStyleId') return false
      out.add(n.c.filter((c) => typeof c === 'string').join('').trim())
      return true
    })
  }
  return out
}

async function stylesPart(pres: PptxPresentation): Promise<string | undefined> {
  const rel = relOfType(await pres.pkg.rels(pres.mainPath), 'tableStyles')
  return rel && pres.pkg.has(rel.target) ? rel.target : undefined
}

/** the deck's definitions of the styles `ids`, as XML */
export async function tableStylesOf(pres: PptxPresentation, ids: Set<string>): Promise<string[]> {
  const part = ids.size ? await stylesPart(pres) : undefined
  if (!part) return []
  const root = rootEl(parseRaw(await pres.pkg.text(part)))
  return kidsOf(root, 'tblStyle').filter((s) => ids.has(getAttr(s, 'styleId') ?? '')).map((s) => serialize([s]))
}

/**
 * Gives the deck the styles among `styles` it has none of. Each goes before the first one of a greater GUID: two
 * copies of a room that get two of them in either order have the same list.
 */
export async function addTableStyles(pres: PptxPresentation, styles: RNode[]): Promise<void> {
  if (!styles.length) return
  let part = await stylesPart(pres)
  if (!part) {
    part = pres.pkg.has('ppt/tableStyles.xml') ? pres.pkg.freeName('ppt', 'tableStyles', 'xml') : 'ppt/tableStyles.xml'
    pres.pkg.setPart(part, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="${DEFAULT_STYLE}"/>`)
    await pres.pkg.setContentType(part, STYLES_CT)
    await pres.pkg.addRel(pres.mainPath, STYLES_REL, part)
  }
  const nodes = parseRaw(await pres.pkg.text(part))
  const root = rootEl(nodes)!
  const id = (n: RNode) => getAttr(n, 'styleId') ?? ''
  let added = false
  for (const s of styles) {
    if (kidsOf(root, 'tblStyle').some((x) => id(x) === id(s))) continue
    const at = root.c.findIndex((c) => isNode(c) && id(c) > id(s))
    root.c.splice(at < 0 ? root.c.length : at, 0, s)
    root.self = false
    added = true
  }
  if (added) pres.pkg.setPart(part, serialize(nodes))
}

/** the custom shows of the deck: by number, the name */
async function showsOf(pres: PptxPresentation): Promise<Map<string, string>> {
  const out = new Map<string, string>()
  const root = rootEl(parseRaw(await pres.pkg.text(pres.mainPath)))
  for (const lst of kidsOf(root, 'custShowLst')) {
    for (const show of kidsOf(lst, 'custShow')) out.set(getAttr(show, 'id') ?? '', attrValue(getAttr(show, 'name') ?? ''))
  }
  return out
}

const showOf = (n: RNode) => (/^hlink(Click|Hover|MouseOver)$/.test(local(n.q)) ? SHOW.exec(attrValue(getAttr(n, 'action') ?? ''))?.[1] : undefined)

/** the names of the custom shows the shapes open, by number */
export async function showsUsed(pres: PptxPresentation, shapes: RNode[]): Promise<Record<string, string> | undefined> {
  const used = new Set<string>()
  for (const s of shapes) walkOoxml(s, (n) => (showOf(n) !== undefined && used.add(showOf(n)!), false))
  if (!used.size) return undefined
  const there = await showsOf(pres)
  return Object.fromEntries([...used].flatMap((id) => (there.has(id) ? [[id, there.get(id)!]] : [])))
}

/**
 * Takes out of `shape` what opens a custom show the deck does not have: under that number (and, where the copy says
 * it, that name). False when something went.
 */
export async function dropMissingShows(pres: PptxPresentation, shape: RNode, named: Record<string, string> | undefined): Promise<boolean> {
  let there: Map<string, string> | undefined
  let whole = true
  const visit = async (n: RNode) => {
    for (const c of [...n.c]) {
      if (!isNode(c)) continue
      const id = showOf(c)
      if (id !== undefined) {
        there ??= await showsOf(pres)
        if (!there.has(id) || (named && Object.hasOwn(named, id) && named[id] !== there.get(id))) {
          n.c.splice(n.c.indexOf(c), 1)
          if (!n.c.length) n.self = true
          whole = false
          continue
        }
      }
      await visit(c)
    }
  }
  await visit(shape)
  return whole
}
