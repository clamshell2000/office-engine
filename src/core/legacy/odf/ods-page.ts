/** The page setup and view settings of the sheets of an OpenDocument spreadsheet, as XLSX writes them. */
import { escText } from '../../raw'
import { dict } from '../../dict'
import { child, children, headerDepth, textContent, toPt, type OdfStyles, type ONode } from './common'

const rep = (v: string | undefined) => {
  const n = Number.parseInt(v ?? '', 10)
  return Number.isFinite(n) && n > 0 ? n : 1
}
const inch = (pt: number | undefined, def: number) => +((pt ?? def * 72) / 72).toFixed(3)

/** the view settings of settings.xml: per table config items, active table, gridlines */
export function viewSettings(root: ONode | undefined) {
  const tables = new Map<string, Map<string, string>>()
  const global = new Map<string, string>()
  const settings = root && (root.name === 'office:settings' ? root : child(root, 'office:settings'))
  for (const set of children(settings, 'config:config-item-set')) {
    if (set.attrs['config:name'] !== 'ooo:view-settings') continue
    const views = children(set, 'config:config-item-map-indexed').find((n) => n.attrs['config:name'] === 'Views')
    const view = children(views, 'config:config-item-map-entry')[0]
    for (const k of children(view)) {
      if (k.name === 'config:config-item') global.set(k.attrs['config:name'], textContent(k).trim())
      else if (k.name === 'config:config-item-map-named' && k.attrs['config:name'] === 'Tables') {
        for (const e of children(k, 'config:config-item-map-entry')) {
          const m = new Map<string, string>()
          for (const it of children(e, 'config:config-item')) m.set(it.attrs['config:name'], textContent(it).trim())
          tables.set(e.attrs['config:name'], m)
        }
      }
    }
  }
  return { tables, global }
}

/** how the text of a header or footer looks */
interface Look {
  font?: string
  size: number
  color: string
  b: boolean
  i: boolean
  u: boolean
  s: boolean
}

/** the text properties a style sets over `base`, its parents' first */
function lookOf(st: OdfStyles, family: string, name: string | undefined, base: Look): Look {
  const chain: ONode[] = []
  while (name && chain.length < 10) {
    const style: ONode | undefined = st.masterAuto.get(`${family}/${name}`) ?? st.styles.get(`${family}/${name}`)
    if (!style) break
    chain.unshift(style)
    name = style.attrs['style:parent-style-name']
  }
  return chain.reduce((look, style) => over(st, child(style, 'style:text-properties'), look), base)
}

function over(st: OdfStyles, props: ONode | undefined, base: Look): Look {
  const a = props?.attrs
  if (!a) return base
  const out = { ...base }
  const font = a['style:font-name'] ? (st.fonts.get(a['style:font-name']) ?? a['style:font-name']) : a['fo:font-family']
  if (font) out.font = font.replace(/["',&]/g, '').trim().slice(0, 40) || base.font
  const size = a['fo:font-size']?.endsWith('%') ? undefined : toPt(a['fo:font-size'])
  if (size) out.size = Math.max(1, Math.min(409, Math.round(size)))
  const color = a['fo:color']
  if (color && /^#[0-9a-f]{6}$/i.test(color)) out.color = color.slice(1).toUpperCase()
  if (a['style:use-window-font-color'] === 'true') out.color = '000000'
  if (a['fo:font-weight']) out.b = a['fo:font-weight'] === 'bold' || Number(a['fo:font-weight']) >= 600
  if (a['fo:font-style']) out.i = a['fo:font-style'] !== 'normal'
  if (a['style:text-underline-style']) out.u = a['style:text-underline-style'] !== 'none'
  if (a['style:text-line-through-style']) out.s = a['style:text-line-through-style'] !== 'none'
  return out
}

/** what headers look like that say nothing: the default cell style */
function baseLook(st: OdfStyles): Look {
  const plain: Look = { size: 10, color: '000000', b: false, i: false, u: false, s: false }
  return lookOf(st, 'table-cell', 'Default', over(st, child(st.defaults.get('table-cell'), 'style:text-properties'), plain))
}

/** the codes that turn the look `from` into `to` */
function codes(from: Look, to: Look): string {
  let out = ''
  let now = from
  if (to.font !== now.font && to.font) {
    // (a font comes with its style: bold and italic are said again after it)
    out += `&"${to.font},Regular"`
    now = { ...now, b: false, i: false }
  }
  if (to.b !== now.b) out += '&B'
  if (to.i !== now.i) out += '&I'
  if (to.u !== now.u) out += '&U'
  if (to.s !== now.s) out += '&S'
  if (to.size !== now.size) out += `&${to.size}`
  if (to.color !== now.color) out += `&K${to.color}`
  return out
}

const FIELDS: Record<string, string> = dict({
  'text:page-number': '&P',
  'text:page-count': '&N',
  'text:sheet-name': '&A',
  'text:title': '&F',
  'text:file-name': '&F',
  'text:date': '&D',
  'text:time': '&T',
})

/** Excel's limit for one header or footer, codes and all */
const MAX_HF = 255

/**
 * The text of a header, or of one of its parts, with Excel's codes (&P page, &N pages, &A sheet, &F file, &D date,
 * &T time, and those of the looks). Adds to `out` up to the limit, never cutting a code.
 */
function hfText(st: OdfStyles, n: ONode, base: Look, start: string, out: { text: string }): void {
  // (each part starts in the default look)
  let now = base
  let head = start
  let lines = ''
  const add = (look: Look, token: string) => {
    let code = codes(now, look)
    const before = lines + code
    // (digits would be read as part of a size, "+1" as part of a page number: the size may be one of these very codes)
    const prev = out.text + head + lines + code
    if ((/&\d+$/.test(prev) && /^\d/.test(token)) || (/&P$/.test(prev) && /^[+-]/.test(token))) code += '&B&B'
    const piece = head + before.slice(0, lines.length) + code + token
    if (out.text.length + piece.length > MAX_HF) return false
    out.text += piece
    now = look
    head = lines = ''
    return true
  }
  const walk = (x: ONode | string, look: Look): boolean => {
    if (typeof x === 'string') return [...x].every((c) => add(look, c === '&' ? '&&' : c))
    const field = FIELDS[x.name]
    if (field) return add(look, field)
    switch (x.name) {
      case 'text:s':
        return add(look, ' '.repeat(Math.min(rep(x.attrs['text:c']), 100)))
      case 'text:tab':
        return add(look, ' ')
      case 'text:line-break':
        return add(look, '\n')
      case 'text:span':
        look = lookOf(st, 'text', x.attrs['text:style-name'], look)
    }
    return x.kids.every((k) => walk(k, look))
  }
  let first = true
  for (const p of children(n)) {
    if (p.name !== 'text:p' && p.name !== 'text:h') continue
    // (empty lines at the end are not written)
    if (!first) lines += '\n'
    first = false
    const look = lookOf(st, 'paragraph', p.attrs['text:style-name'], base)
    if (!p.kids.every((k) => walk(k, look))) return
  }
}

function headerFooter(st: OdfStyles, n: ONode | undefined, base: Look): string {
  if (!n || n.attrs['style:display'] === 'false') return ''
  const l = child(n, 'style:region-left')
  const c = child(n, 'style:region-center')
  const r = child(n, 'style:region-right')
  const out = { text: '' }
  if (l || c || r) {
    for (const [code, region] of [['&L', l], ['&C', c], ['&R', r]] as const) if (region) hfText(st, region, base, code, out)
  } else hfText(st, n, base, '&C', out)
  return out.text
}

/** Excel paper sizes by their size in points (portrait) */
const PAPER: [number, number, number][] = [
  [1, 612, 792],
  [5, 612, 1008],
  [9, 595.3, 841.9],
  [8, 841.9, 1190.6],
  [11, 419.5, 595.3],
  [13, 515.9, 728.5],
  [12, 728.5, 1031.8],
  [7, 522, 756],
  [3, 792, 1224],
]

/** printOptions, pageMargins, pageSetup and headerFooter of a sheet printed with a master page */
export function pageSetup(st: OdfStyles, master: string | undefined, included: boolean): { xml: string; fit: boolean } {
  const mp = (master && st.masterPages.get(master)) || st.masterPages.get('Default') || [...st.masterPages.values()][0]
  const layout = mp ? st.pageLayouts.get(mp.attrs['style:page-layout-name']) : undefined
  const lp = child(layout, 'style:page-layout-properties')?.attrs ?? {}
  const hp = child(child(layout, 'style:header-style'), 'style:header-footer-properties')?.attrs
  const fp = child(child(layout, 'style:footer-style'), 'style:header-footer-properties')?.attrs
  const base = baseLook(st)
  /** the header or footer of the pages, of the left ones and of the first: each as the pages' unless shown on its own */
  const variants = (kind: 'header' | 'footer') => {
    const main = child(mp, `style:${kind}`)
    const off = main?.attrs['style:display'] === 'false'
    const all = headerFooter(st, main, base)
    const own = (name: string) => {
      const el = child(mp, `style:${kind}-${name}`) ?? child(mp, `loext:${kind}-${name}`)
      return !off && el && el.attrs['style:display'] !== 'false' ? headerFooter(st, el, base) : all
    }
    return [all, own('left'), own('first')] as const
  }
  const [head, eh, fhead] = variants('header')
  const [foot, ef, ffoot] = variants('footer')
  const hasHead = !!(head || eh || fhead)
  const hasFoot = !!(foot || ef || ffoot)
  const mt = toPt(lp['fo:margin-top']) ?? 0.79 * 72
  const mb = toPt(lp['fo:margin-bottom']) ?? 0.79 * 72
  const hh = hasHead && hp ? headerDepth(hp, 'fo:margin-bottom', included) : 0
  const fh = hasFoot && fp ? headerDepth(fp, 'fo:margin-top', included) : 0
  let xml = ''
  const print = lp['style:print'] ?? ''
  const center = lp['style:table-centering'] ?? ''
  const po =
    (/\bheaders\b/.test(print) ? ' headings="1"' : '') +
    (/\bgrid\b/.test(print) ? ' gridLines="1"' : '') +
    (center === 'horizontal' || center === 'both' ? ' horizontalCentered="1"' : '') +
    (center === 'vertical' || center === 'both' ? ' verticalCentered="1"' : '')
  if (po) xml += `<printOptions${po}/>`
  xml +=
    `<pageMargins left="${inch(toPt(lp['fo:margin-left']), 0.79)}" right="${inch(toPt(lp['fo:margin-right']), 0.79)}" ` +
    `top="${inch(mt + hh, 0.79)}" bottom="${inch(mb + fh, 0.79)}" header="${hasHead ? inch(mt, 0.3) : 0.3}" footer="${hasFoot ? inch(mb, 0.3) : 0.3}"/>`
  let setup = ''
  const w = toPt(lp['fo:page-width'])
  const h = toPt(lp['fo:page-height'])
  if (w && h) {
    const [a, b] = w < h ? [w, h] : [h, w]
    const paper = PAPER.find((p) => Math.abs(p[1] - a) < 4 && Math.abs(p[2] - b) < 4)
    if (paper) setup += ` paperSize="${paper[0]}"`
  }
  const scale = Number.parseInt(lp['style:scale-to'] ?? '', 10)
  if (scale > 0 && scale !== 100) setup += ` scale="${Math.max(10, Math.min(400, scale))}"`
  const fx = Number.parseInt(lp['style:scale-to-X'] ?? lp['loext:scale-to-X'] ?? '', 10)
  const fy = Number.parseInt(lp['style:scale-to-Y'] ?? lp['loext:scale-to-Y'] ?? '', 10)
  const pages = Number.parseInt(lp['style:scale-to-pages'] ?? '', 10)
  const fit = fx > 0 || fy > 0 || pages > 0
  if (fit) setup += ` fitToWidth="${fx > 0 ? fx : pages > 0 ? 1 : 0}" fitToHeight="${fy > 0 ? fy : pages > 0 ? pages : 0}"`
  if (lp['style:print-page-order'] === 'ltr') setup += ' pageOrder="overThenDown"'
  const orient = lp['style:print-orientation']
  if (orient === 'landscape' || orient === 'portrait') setup += ` orientation="${orient}"`
  const first = Number.parseInt(lp['style:first-page-number'] ?? '', 10)
  if (first > 0 && first !== 1) setup += ` firstPageNumber="${first}" useFirstPageNumber="1"`
  if (setup) xml += `<pageSetup${setup}/>`
  if (hasHead || hasFoot) {
    const even = eh !== head || ef !== foot
    const first = fhead !== head || ffoot !== foot
    const tag = (name: string, text: string) => (text ? `<${name}>${escText(text)}</${name}>` : '')
    xml +=
      `<headerFooter${even ? ' differentOddEven="1"' : ''}${first ? ' differentFirst="1"' : ''}>` +
      tag('oddHeader', head) +
      tag('oddFooter', foot) +
      (even ? tag('evenHeader', eh) + tag('evenFooter', ef) : '') +
      (first ? tag('firstHeader', fhead) + tag('firstFooter', ffoot) : '') +
      '</headerFooter>'
  }
  return { xml, fit }
}
