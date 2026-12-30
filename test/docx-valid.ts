/**
 * Whether WordprocessingML is what the format allows, as far as writing a paragraph again can break it: what holds
 * what, the elements of text against the changes around them, the marks of complex fields, ids, the order of run
 * properties. Each problem is said in words; none: an empty list.
 */
import { isNode, local, parseRaw, type RChild, type RNode } from '../src/core/raw'

const CHANGES = ['ins', 'del', 'moveTo', 'moveFrom']
const RPR = [
  'rStyle', 'rFonts', 'b', 'bCs', 'i', 'iCs', 'caps', 'smallCaps', 'strike', 'dstrike', 'outline', 'shadow', 'emboss', 'imprint',
  'noProof', 'snapToGrid', 'vanish', 'webHidden', 'color', 'spacing', 'w', 'kern', 'position', 'sz', 'szCs', 'highlight', 'u',
  'effect', 'bdr', 'shd', 'fitText', 'vertAlign', 'rtl', 'cs', 'em', 'lang', 'eastAsianLayout', 'specVanish', 'oMath', 'rPrChange',
]
const SDT = ['sdtPr', 'sdtEndPr', 'sdtContent']
const attr = (n: RNode, name: string) => new RegExp(`\\s(?:\\w+:)?${name}="([^"]*)"`).exec(n.a)?.[1]

/** the problems of `xml`: the inside of a body, or a whole part */
export function problems(xml: string): string[] {
  const out: string[] = []
  const seen = new Set<string>()
  const unique = (kind: string, id: string | undefined) => {
    if (seen.has(`${kind} ${id}`) || id === undefined || id.includes(':')) out.push(`${kind} id ${id} twice or not an id`)
    seen.add(`${kind} ${id}`)
  }
  /** what a control holds, by its kind: plain text, a list, a date, a check box hold one paragraph of text, a picture one picture */
  const controlKind = (sdt: RNode) => {
    const kids = (n: RNode, l: string) => n.c.filter(isNode).filter((c) => local(c.q) === l)
    const kind = kids(sdt, 'sdtPr')
      .flatMap((pr) => pr.c.filter(isNode).map((c) => local(c.q)))
      .find((x) => ['text', 'dropDownList', 'comboBox', 'date', 'checkbox', 'picture'].includes(x))
    if (!kind) return
    const held: string[] = []
    const gather = (n: RNode) => {
      for (const c of n.c.filter(isNode)) {
        if (['del', 'moveFrom', 'rPr', 'pPr'].includes(local(c.q))) continue
        held.push(local(c.q))
        gather(c)
      }
    }
    for (const c of kids(sdt, 'sdtContent')) gather(c)
    const many = (l: string) => held.filter((x) => x === l).length > 1
    const no = kind === 'picture' ? ['t', 'tbl', 'sdt', 'hyperlink', 'commentReference'] : ['tbl', 'sdt', 'hyperlink', 'drawing', 'pict', 'object', 'fldChar', 'fldSimple', 'commentRangeStart', 'commentReference', 'footnoteReference', 'endnoteReference', 'oMath']
    const bad = no.filter((x) => held.includes(x))
    if (many('p') || many('tc') || (kind === 'picture' && many('drawing'))) bad.push('more than one')
    if (bad.length) out.push(`a ${kind} control holds ${bad.join()}`)
  }
  /** the complex fields open, each in its instruction or its result */
  let fields: ('instr' | 'result')[] = []
  const walk = (n: RChild, path: string[]) => {
    if (!isNode(n)) return
    const l = local(n.q)
    const parent = path[path.length - 1]
    // (the second writing of what mc:Choice says, for other readers: its ids are the same ones)
    if (l === 'Fallback') return
    // (a chart, a SmartArt, an embedded object, a control, ink: Word does not open a file in which two frames name one part)
    if (/^(c:chart|cx:chart|dgm:relIds|o:OLEObject|w:control|w:contentPart|w14:contentPart)$/.test(n.q))
      for (const [, id] of n.a.matchAll(/\sr:(?:id|dm|lo|qs|cs)="([^"]*)"/g)) unique('part', id)
    if (n.q.startsWith('w:')) {
      // (where moved text was, `w:moveFrom`, is no deletion: the text there is w:t, and w:delText is in w:del only)
      const deleted = path.includes('del')
      if ((l === 't' || l === 'instrText') && deleted) out.push(`w:${l} in a deletion`)
      if ((l === 'delText' || l === 'delInstrText') && !deleted) out.push(`w:${l} outside a deletion`)
      // (CT_SdtRun and its fellows: the properties, those of the end mark, the content)
      if (l === 'sdt') {
        const names = n.c.filter(isNode).map((c) => local(c.q)).filter((x) => SDT.includes(x))
        if (names.join() !== [...names].sort((a, b) => SDT.indexOf(a) - SDT.indexOf(b)).join()) out.push(`control out of order: ${names.join()}`)
        controlKind(n)
      }
      if (l === 'hyperlink' && path.includes('hyperlink')) out.push('hyperlink in a hyperlink')
      if ((l === 'hyperlink' || l === 'fldSimple') && CHANGES.includes(parent)) out.push(`${l} directly in ${parent}`)
      if (CHANGES.includes(l)) {
        if (parent !== 'rPr' && parent !== 'trPr' && path.includes(l)) out.push(`${l} in a ${l}`)
        unique('change', attr(n, 'id'))
      }
      if (/^(rPr|pPr)Change$/.test(l)) unique('change', attr(n, 'id'))
      if (l === 'id' && parent === 'sdtPr') unique('control', attr(n, 'val'))
      if (l === 'fldChar') {
        const type = attr(n, 'fldCharType')
        if (type === 'begin') fields.push('instr')
        else if (!fields.length) out.push(`field ${type} without begin`)
        else if (type === 'end') fields.pop()
        else if (fields[fields.length - 1] === 'instr') fields[fields.length - 1] = 'result'
        else out.push('field separate twice')
      }
      if ((l === 'instrText' || l === 'delInstrText') && fields[fields.length - 1] !== 'instr') out.push('instruction outside a field')
      if (l === 'rPr' && parent === 'r') {
        const names = n.c.filter(isNode).map((c) => local(c.q)).filter((x) => RPR.includes(x))
        if (names.join() !== [...names].sort((a, b) => RPR.indexOf(a) - RPR.indexOf(b)).join()) out.push(`run properties out of order: ${names.join()}`)
      }
    }
    for (const c of n.c) walk(c, [...path, l])
    // (the generated documents keep a field in its paragraph)
    if (l === 'p') {
      if (fields.length) out.push('field not ended in its paragraph')
      fields = []
    }
  }
  for (const n of parseRaw(xml)) walk(n, [])
  return out
}
