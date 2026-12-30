/**
 * What a content control may hold goes by its kind: one of plain text one paragraph of text, a list, a date or a check
 * box the same, a picture control a picture. Word calls a file unreadable that has more in one. An edit that put more
 * in makes it a rich text control, which holds anything.
 */
import { getAttr, kidOf, kidsOf, local, parseRaw, removeKids, rootEl, serialize, type RNode } from '../raw'

/** the kinds with a limit, as `w:sdtPr` names them; without one a control is rich text, or a gallery or group, which holds anything */
const KINDS = new Set(['text', 'dropDownList', 'comboBox', 'date', 'checkbox', 'picture', 'equation'])
/** what a control of text does not hold */
const MORE = new Set(['hyperlink', 'drawing', 'pict', 'object', 'fldChar', 'fldSimple', 'instrText', 'delInstrText', 'commentRangeStart', 'commentRangeEnd', 'commentReference', 'footnoteReference', 'endnoteReference', 'tbl', 'sdt', 'oMath', 'oMathPara', 'AlternateContent', 'ruby'])
/** what is gone, and what says how things look */
const PASSED = new Set(['del', 'moveFrom', 'rPr', 'pPr', 'tcPr', 'trPr', 'sdtPr', 'sdtEndPr'])

const kindOf = (pr: RNode | undefined) => kidsOf(pr).find((c) => KINDS.has(local(c.q)))

/** whether `content`, of a control of the kind `kind`, holds more than that kind may */
function holdsMore(kind: string, content: RNode): boolean {
  let paras = 0
  let cells = 0
  let drawings = 0
  let text = false
  const walk = (n: RNode): boolean =>
    kidsOf(n).some((c) => {
      const name = local(c.q)
      if (PASSED.has(name)) return false
      if (name === 'p') {
        // (one whose mark is deleted is a paragraph of the file too)
        if (++paras > 1) return true
      } else if (name === 'tc') {
        if (++cells > 1) return true
      } else if (name === 't') text = true
      else if (name === 'br' && /^(page|column)$/.test(getAttr(c, 'type', true) ?? '')) return true
      if (kind === 'picture' && (name === 'drawing' || name === 'pict')) return ++drawings > 1
      // (an equation control holds equations, a check box its mark)
      if (kind === 'equation' && (name === 'oMath' || name === 'oMathPara')) return false
      if (MORE.has(name)) return true
      return walk(c)
    })
  return walk(content) || ((kind === 'picture' || kind === 'equation') && text)
}

/** the controls of `xml`: where each stands, and where its properties do */
function controls(xml: string): { from: number; to: number; pr?: [number, number] }[] {
  const out: { from: number; to: number; pr?: [number, number] }[] = []
  const open: { from: number; pr?: [number, number] }[] = []
  let prFrom = -1
  for (const m of xml.matchAll(/<!--[^]*?-->|<!\[CDATA\[[^]*?\]\]>|<(\/?)(?:[\w.-]+:)?(sdt|sdtPr)(?=[\s/>])(?:"[^"]*"|'[^']*'|[^"'>])*>/g)) {
    if (!m[2]) continue
    const self = m[0].endsWith('/>')
    const end = m.index + m[0].length
    if (m[2] === 'sdt') {
      if (m[1]) {
        const c = open.pop()
        if (c) out.push({ ...c, to: end })
      } else if (!self) open.push({ from: m.index })
    } else if (!m[1]) prFrom = self ? -1 : m.index
    else if (prFrom >= 0) {
      const c = open[open.length - 1]
      if (c && !c.pr) c.pr = [prFrom, end]
      prFrom = -1
    }
  }
  return out
}

const idOf = (pr: RNode) => {
  const id = kidOf(pr, 'id')
  // (before the save numbers it, a control written again says which one it is, see `numberControls`)
  return id && getAttr(id, 'val', true)?.replace(/^sdt:\d+\.\d+:/, '')
}

interface Found {
  pr: RNode
  at: [number, number]
  more: boolean
}

function read(xml: string): Found[] {
  if (!/<(?:[\w.-]+:)?(?:text|dropDownList|comboBox|date|checkbox|picture|equation)[\s/>]/.test(xml)) return []
  return controls(xml).flatMap(({ from, to, pr: at }) => {
    if (!at) return []
    const pr = rootEl(parseRaw(xml.slice(...at)))
    const kind = kindOf(pr)
    if (!pr || !kind) return []
    const content = kidOf(rootEl(parseRaw(xml.slice(from, to))), 'sdtContent')
    return content ? [{ pr, at, more: holdsMore(local(kind.q), content) }] : []
  })
}

/**
 * `xml`, a part as it is about to be saved, with every control that holds more than its kind may as a rich text one.
 * `was`: the part as the file has it; a control the file already had so stays as it is.
 */
export function fitControls(xml: string, was: () => string): string {
  const now = read(xml).filter((c) => c.more)
  if (!now.length) return xml
  // (by its id; one without, by all its properties)
  const name = (c: Found) => idOf(c.pr) ?? serialize(c.pr)
  const had = new Set(read(was()).filter((c) => c.more).map(name))
  let out = xml
  // (from the end: the places before stay; the properties of one control never hold those of another)
  for (const c of now.sort((a, b) => b.at[0] - a.at[0])) {
    if (had.has(name(c))) continue
    // (a bound one would be filled with the value again, over what was written)
    removeKids(c.pr, (l) => KINDS.has(l) || l === 'dataBinding')
    out = out.slice(0, c.at[0]) + serialize(c.pr) + out.slice(c.at[1])
  }
  return out
}
