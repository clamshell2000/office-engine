/**
 * The number formats a workbook has of its own (`<numFmts>`): Office reads a file with at most `MAX_NUMBER_FORMATS` of
 * them, and reports one with more as damaged. The editing only adds formats: one no cell has any more, the format of
 * a cell that was given another, is left out of a file that would have too many.
 */
import type { OpcPackage, Rels } from '../opc'
import { getAttr, kidOf, kidsOf, parseRaw, rootEl, serialize, setAttr, type RNode } from '../raw'
import { MAX_NUMBER_FORMATS } from './limits'

/** the formats with a number from here on are a workbook's own; the ones below are Excel's, which a file can say anew: they count, and stay */
export const FIRST_OWN_FORMAT = 164

const LIMIT = `Excel opens a file with at most ${MAX_NUMBER_FORMATS}, and reports one with more as damaged`

/** told when an edit takes the cells past the limit, and by a save that has to write more */
export const tooManyFormats = (n: number) => `The cells have ${n.toLocaleString('en-US')} number formats of their own now: ${LIMIT}. Undo this, or give more of the cells the same number format.`
export const savedTooMany = (n: number) => `The saved file has ${n.toLocaleString('en-US')} number formats of its own: ${LIMIT}. Give more of the cells the same number format, and save again.`

/** what the parts of a workbook name: styles of cells, rows and columns (`xfs`), number formats by their number (`ids`) */
interface Named {
  xfs: Set<number>
  ids: Set<number>
}

/** adds what one part names to `named`, read in pieces (a sheet can be larger than memory) */
async function namedBy(pkg: OpcPackage, path: string, named: Named): Promise<void> {
  const reader = (await pkg.plainStream(path)).getReader()
  const dec = new TextDecoder()
  let rest = ''
  for (;;) {
    const { done, value } = await reader.read()
    rest += done ? dec.decode() : dec.decode(value, { stream: true })
    // (a tag that may go on in the next piece waits for it)
    const end = done ? rest.length : rest.lastIndexOf('<')
    if (end > 0) {
      const text = rest.slice(0, end)
      for (const m of text.matchAll(/<(?:[\w.-]+:)?(?:c|row|col)\s(?:[^<>]*\s)?(?:s|style)="\s*\+?(\d+)\s*"/g)) named.xfs.add(Number(m[1]))
      // (a pivot table's fields, the cells of a scenario)
      for (const m of text.matchAll(/\snumFmtId="(\d+)"/g)) named.ids.add(Number(m[1]))
      rest = rest.slice(end)
    }
    if (done) return
  }
}

/**
 * Leaves the number formats nothing uses out of the styles part of `pkg`, the last ones first and no more than has to
 * be: the workbook's list keeps what fits. A cell format that no cell has and that named one of them is General then
 * (its place in the table stays: cells name theirs by it). Returns how many formats are left when they are still too many.
 */
export async function fitNumberFormats(pkg: OpcPackage, styles: string | undefined, main: Rels): Promise<number | undefined> {
  if (!styles || !pkg.has(styles)) return undefined
  const xml = await pkg.text(styles)
  if ((xml.match(/<(?:[\w.-]+:)?numFmt\s/g)?.length ?? 0) <= MAX_NUMBER_FORMATS) return undefined
  const nodes = parseRaw(xml)
  const root = rootEl(nodes)
  const list = root && kidOf(root, 'numFmts')
  if (!root || !list) return undefined
  const idOf = (n: RNode) => Number(getAttr(n, 'numFmtId') ?? 0) || 0
  const all = kidsOf(list, 'numFmt')
  const over = all.length - MAX_NUMBER_FORMATS
  if (over <= 0) return undefined

  const named: Named = { xfs: new Set([0]), ids: new Set() }
  const targets = (kind: RegExp) => [...main.values()].filter((r) => !r.external && kind.test(r.type)).map((r) => r.target)
  const skip = new Set([styles, ...targets(/\/sharedStrings$/)].map((p) => p.toLowerCase()))
  // (a sheet's part can have another name)
  const read = new Set([...pkg.paths().filter((p) => /\.xml$/i.test(p)), ...targets(/sheet$/).filter((p) => pkg.has(p))])
  try {
    for (const path of read) if (!skip.has(path.toLowerCase())) await namedBy(pkg, path, named)
  } catch {
    // (a part that cannot be read may name any of them)
    return all.length
  }
  for (const xf of kidsOf(kidOf(root, 'cellStyleXfs'), 'xf')) named.ids.add(idOf(xf))
  const xfs = kidsOf(kidOf(root, 'cellXfs'), 'xf')
  for (const i of named.xfs) if (xfs[i]) named.ids.add(idOf(xfs[i]))

  const unused = all.filter((f) => idOf(f) >= FIRST_OWN_FORMAT && !named.ids.has(idOf(f)))
  const gone = new Set(unused.slice(Math.max(0, unused.length - over)))
  if (gone.size) {
    const ids = new Set([...gone].map(idOf))
    list.c = list.c.filter((c) => !gone.has(c as RNode))
    setAttr(list, 'count', String(kidsOf(list, 'numFmt').length))
    for (const xf of xfs) if (ids.has(idOf(xf))) setAttr(xf, 'numFmtId', '0')
    pkg.setPart(styles, serialize(nodes))
  }
  return over > gone.size ? all.length - gone.size : undefined
}
