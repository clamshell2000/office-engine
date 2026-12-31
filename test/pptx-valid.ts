/**
 * Whether a presentation is one PowerPoint opens without offering to repair it, as far as an edit or a converter can
 * break that: on top of the package being closed (`package-closed.ts`), what each relationship id names is of the kind
 * its element takes, ids are unique, the lists of slides name slides there are, a preset shape has the adjust values of
 * its preset, a connector has a preset, every prefix is declared, and the children of the elements written here are in
 * the schema's order. Each problem is said in words; none: an empty list.
 */
import { strFromU8 } from 'fflate'
import { PRESETS } from '../src/core/pptx/presets'
import { isNode, local, parseRaw, type RNode } from '../src/core/raw'
import { packageProblems, unzipBlob, type Unzipped } from './package-closed'

const attr = (n: RNode, name: string) => new RegExp(`\\s${name}="([^"]*)"`).exec(n.a)?.[1]
/** the relationship id in attribute `name` (`r:id`, `r:embed`…), whatever the prefix */
const rid = (n: RNode, name: string) => new RegExp(`\\s(?!xmlns)[\\w.-]+:${name}="([^"]*)"`).exec(n.a)?.[1]

/** the adjust values of a preset (`upArrow` is a shape of the standard that its table has no definition of) */
const avOf = (prst: string) =>
  prst === 'upArrow' ? ['adj1', 'adj2'] : Object.hasOwn(PRESETS, prst) ? PRESETS[prst].split('|')[0].split(';').filter(Boolean).map((g) => g.split(' ')[0]) : undefined

const FILL = 'noFill solidFill gradFill blipFill pattFill grpFill'
const EFFECT = 'effectLst effectDag'
const RPR = ['ln', FILL, EFFECT, 'highlight', 'uLnTx uLn', 'uFillTx uFill', 'latin', 'ea', 'cs', 'sym', 'hlinkClick', 'hlinkMouseOver', 'rtl', 'extLst']
const SHAPES = 'sp grpSp graphicFrame cxnSp pic contentPart'
/** by element, the order of its children: names that may stand in one place are one entry */
const ORDER: Record<string, string[]> = {
  presentation: ['sldMasterIdLst', 'notesMasterIdLst', 'handoutMasterIdLst', 'sldIdLst', 'sldSz', 'notesSz', 'smartTags', 'embeddedFontLst', 'custShowLst', 'photoAlbum', 'custDataLst', 'kinsoku', 'defaultTextStyle', 'modifyVerifier', 'extLst'],
  sld: ['cSld', 'clrMapOvr', 'transition', 'timing', 'extLst'],
  cSld: ['bg', 'spTree', 'custDataLst', 'controls', 'extLst'],
  spTree: ['nvGrpSpPr', 'grpSpPr', SHAPES, 'extLst'],
  grpSp: ['nvGrpSpPr', 'grpSpPr', SHAPES, 'extLst'],
  sp: ['nvSpPr', 'spPr', 'style', 'txBody', 'extLst'],
  cxnSp: ['nvCxnSpPr', 'spPr', 'style', 'extLst'],
  pic: ['nvPicPr', 'blipFill', 'spPr', 'style', 'extLst'],
  graphicFrame: ['nvGraphicFramePr', 'xfrm', 'graphic', 'extLst'],
  spPr: ['xfrm', 'custGeom prstGeom', FILL, 'ln', EFFECT, 'scene3d', 'sp3d', 'extLst'],
  xfrm: ['off', 'ext', 'chOff', 'chExt'],
  custGeom: ['avLst', 'gdLst', 'ahLst', 'cxnLst', 'rect', 'pathLst'],
  ln: ['noFill solidFill gradFill pattFill', 'prstDash custDash', 'round bevel miter', 'headEnd', 'tailEnd', 'extLst'],
  blipFill: ['blip', 'srcRect', 'tile stretch'],
  txBody: ['bodyPr', 'lstStyle', 'p'],
  bodyPr: ['prstTxWarp', 'noAutofit normAutofit spAutoFit', 'scene3d', 'sp3d', 'flatTx', 'extLst'],
  p: ['pPr', 'r br fld m', 'endParaRPr'],
  pPr: ['lnSpc', 'spcBef', 'spcAft', 'buClrTx buClr', 'buSzTx buSzPct buSzPts', 'buFontTx buFont', 'buNone buAutoNum buChar buBlip', 'tabLst', 'defRPr', 'extLst'],
  rPr: RPR,
  endParaRPr: RPR,
  defRPr: RPR,
  tbl: ['tblPr', 'tblGrid', 'tr', 'extLst'],
  tc: ['txBody', 'tcPr', 'extLst'],
  tcPr: ['lnL', 'lnR', 'lnT', 'lnB', 'lnTlToBr', 'lnBlToTr', 'cell3D', FILL, 'headers', 'extLst'],
  cm: ['sldMkLst deMkLst txMkLst sldMasterMkLst unknownAnchor', 'pos', 'replyLst', 'txBody', 'extLst'],
  reply: ['txBody', 'extLst'],
}

/** what a relationship id of an element (by its local name and attribute) has to lead to: the end of the relationship's type */
const KIND: Record<string, string> = {
  'blip embed': 'image',
  'blip link': 'image',
  'svgBlip embed': 'image',
  'sldId id': 'slide',
  'sld id': 'slide',
  'sldMasterId id': 'slideMaster',
  'sldLayoutId id': 'slideLayout',
  'notesMasterId id': 'notesMaster',
  'handoutMasterId id': 'handoutMaster',
  'chart id': 'chart chartEx',
  'videoFile link': 'video',
  'audioFile link': 'audio',
  'snd embed': 'audio',
  'media embed': 'media',
  'media link': 'media',
  'commentRel id': 'comments',
  'relIds dm': 'diagramData',
  'relIds lo': 'diagramLayout',
  'relIds qs': 'diagramQuickStyle',
  'relIds cs': 'diagramColors',
  'oleObj id': 'oleObject package',
  'contentPart id': 'customXml',
}

/** the content type of a part a relationship of this type leads to: its end */
const TYPE: Record<string, string> = {
  slide: 'presentationml.slide+xml',
  slideLayout: 'presentationml.slideLayout+xml',
  slideMaster: 'presentationml.slideMaster+xml',
  notesSlide: 'presentationml.notesSlide+xml',
  notesMaster: 'presentationml.notesMaster+xml',
  theme: 'theme+xml',
  chart: 'drawingml.chart+xml',
  authors: 'ms-powerpoint.authors+xml',
  diagramData: 'diagramData+xml',
}

function relsOf(z: Unzipped, part: string) {
  const d = part.lastIndexOf('/') + 1
  const xml = z[`${part.slice(0, d)}_rels/${part.slice(d)}.rels`]
  const out = new Map<string, { type: string; target: string; external: boolean }>()
  for (const m of xml ? strFromU8(xml).matchAll(/<Relationship\b([^>]*)>/g) : []) {
    const a = (n: string) => new RegExp(`\\s${n}="([^"]*)"`).exec(m[1])?.[1] ?? ''
    const external = a('TargetMode') === 'External'
    let target = a('Target')
    if (!external) target = new URL(target, `file:///${part.slice(0, d)}`).pathname.slice(1)
    out.set(a('Id'), { type: a('Type'), target, external })
  }
  return out
}
const kind = (type: string) => type.slice(type.lastIndexOf('/') + 1)

/** the problems of the XML of one part */
function partProblems(z: Unzipped, part: string): string[] {
  const out: string[] = []
  const rels = relsOf(z, part)
  const shapeIds = new Set<string>()
  const timeIds = new Set<string>()
  const walk = (n: RNode, parent: string, fallback: boolean) => {
    const l = local(n.q)
    fallback ||= l === 'Fallback'
    const says = (why: string) => out.push(`${part}: ${why}`)
    if (l === 'cNvPr') {
      const id = attr(n, 'id')
      if (id === undefined || attr(n, 'name') === undefined) says('a cNvPr without its id or name')
      // (a fallback says the shapes of its choice again; PowerPoint writes 0 for the picture of an object, and in
      // the drawing of a diagram)
      else if (!fallback && id !== '0') {
        if (shapeIds.has(id)) says(`two shapes with id ${id}`)
        shapeIds.add(id)
      }
    }
    if (l === 'cTn' && !fallback && attr(n, 'id') !== undefined) {
      if (timeIds.has(attr(n, 'id')!)) says(`two time nodes with id ${attr(n, 'id')}`)
      timeIds.add(attr(n, 'id')!)
    }
    if (l === 'prstGeom') {
      const prst = attr(n, 'prst') ?? ''
      const av = avOf(prst)
      const guides = n.c.filter(isNode).flatMap((c) => c.c.filter(isNode))
      const names = guides.map((g) => attr(g, 'name') ?? '')
      if (!av) says(`no preset shape "${prst}"`)
      else {
        for (const name of names) if (!av.includes(name)) says(`${prst} has no adjust value ${name}`)
        if (names.length && av.some((name) => !names.includes(name))) says(`${prst} is given ${names.join()} of ${av.join()}`)
      }
      if (guides.some((g) => !/^val -?\d+$/.test(attr(g, 'fmla') ?? ''))) says(`${prst}: an adjust value that is no number`)
    }
    if (l === 'cxnSp' && n.q.startsWith('p:')) {
      const pr = n.c.filter(isNode).find((c) => local(c.q) === 'spPr')
      if (pr?.c.some((c) => isNode(c) && local(c.q) === 'custGeom')) says('a connector with a path of its own')
    }
    if (l === 'xfrm') {
      for (const c of n.c.filter(isNode)) {
        const names = local(c.q) === 'off' || local(c.q) === 'chOff' ? ['x', 'y'] : ['cx', 'cy']
        for (const name of names) if (!(names[0] === 'x' ? /^-?\d+$/ : /^\d+$/).test(attr(c, name) ?? '')) says(`${local(c.q)} ${name}="${attr(c, name)}"`)
      }
    }
    if (l === 'txBody' && !n.c.some((c) => isNode(c) && local(c.q) === 'p')) says('a text body without a paragraph')
    if (l === 'sld' && parent && attr(n, 'r:id') === undefined && rid(n, 'id') === undefined) says('an entry of a list of slides without r:id')
    const order = ORDER[l]
    // (`p` of the math and chart namespaces, `ext` lists and the like are other elements)
    if (order && /^(p|a|p188):/.test(n.q) && !(l === 'sld' && parent)) {
      let at = 0
      for (const c of n.c.filter(isNode)) {
        const i = order.findIndex((names) => names.split(' ').includes(local(c.q)))
        if (i < 0) continue
        if (i < at) says(`${l}: ${local(c.q)} out of order`)
        at = Math.max(at, i)
      }
    }
    for (const [key, ends] of Object.entries(KIND)) {
      const [el, name] = key.split(' ')
      const id = el === l ? rid(n, name) : undefined
      if (!id) continue
      const r = rels.get(id)
      if (r && !ends.split(' ').includes(kind(r.type))) says(`${l} r:${name}="${id}" leads to a ${kind(r.type)}`)
    }
    if (/^hlink(Click|MouseOver|Hover)$/.test(l)) {
      const id = rid(n, 'id')
      const jump = attr(n, 'action')?.startsWith('ppaction://hlinksldjump')
      const r = id ? rels.get(id) : undefined
      if (jump && !id) says('a jump to a slide without its relationship')
      if (r && (jump ? kind(r.type) !== 'slide' : !r.external && kind(r.type) === 'image')) says(`${l} r:id="${id}" leads to a ${kind(r.type)}`)
    }
    for (const c of n.c) if (isNode(c)) walk(c, l, fallback)
  }
  for (const n of parseRaw(strFromU8(z[part]))) if (isNode(n) && !n.q.startsWith('?')) walk(n, '', false)
  return out
}

/** the names of an XML text whose prefix nothing around them declares: another reader refuses the whole file for one */
function undeclared(xml: string): string[] {
  const out: string[] = []
  const scopes: Set<string>[] = [new Set(['xml', 'xmlns'])]
  for (const [, close, name, attrs, self] of xml.replace(/<!--[\s\S]*?-->|<\?[\s\S]*?\?>/g, '').matchAll(/<(\/?)([\w.:-]+)((?:\s+[\w.:-]+\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>/g)) {
    if (close) {
      scopes.pop()
      continue
    }
    const names = [...attrs.matchAll(/([\w.:-]+)\s*=\s*(?:"[^"]*"|'[^']*')/g)].map((m) => m[1])
    const scope = new Set([...scopes[scopes.length - 1], ...names.filter((n) => n.startsWith('xmlns:')).map((n) => n.slice(6))])
    for (const n of [name, ...names]) if (n.includes(':') && !scope.has(n.split(':')[0])) out.push(n)
    if (!self) scopes.push(scope)
  }
  return out
}

/**
 * The problems of the animations of one part: a time node list without a node, a target that is no shape of the slide,
 * a paragraph past the end of its text, a build entry of no effect.
 */
function timingProblems(z: Unzipped, part: string): string[] {
  const out: string[] = []
  const says = (why: string) => out.push(`${part}: ${why}`)
  const nodes = parseRaw(strFromU8(z[part])).filter(isNode)
  // (by shape id, how many paragraphs its text has)
  const shapes = new Map<string, number>()
  const under = (n: RNode, name: string): RNode[] => [...(local(n.q) === name ? [n] : []), ...n.c.filter(isNode).flatMap((c) => under(c, name))]
  const read = (n: RNode) => {
    const kids = n.c.filter(isNode)
    const id = kids.filter((c) => /^nv\w+Pr$/.test(local(c.q))).flatMap((c) => under(c, 'cNvPr'))[0]
    if (id) shapes.set(attr(id, 'id')!, kids.filter((c) => local(c.q) === 'txBody').flatMap((b) => b.c.filter((p) => isNode(p) && local(p.q) === 'p')).length)
    kids.forEach(read)
  }
  nodes.forEach(read)
  for (const timing of nodes.flatMap((n) => under(n, 'timing'))) {
    const built = new Set<string>()
    for (const tn of under(timing, 'cTn')) {
      const grp = attr(tn, 'grpId')
      if (grp !== undefined) for (const t of under(tn, 'spTgt')) built.add(`${attr(t, 'spid')}:${grp}`)
    }
    for (const list of ['childTnLst', 'tnLst', 'subTnLst', 'stCondLst', 'bldLst'].flatMap((name) => under(timing, name))) {
      if (!list.c.some(isNode)) says(`an empty ${local(list.q)}`)
    }
    for (const t of under(timing, 'spTgt')) {
      const paras = shapes.get(attr(t, 'spid')!)
      if (paras === undefined) says(`an animation of shape ${attr(t, 'spid')}, which is not there`)
      else for (const rg of under(t, 'pRg')) if (Number(attr(rg, 'st')) > Number(attr(rg, 'end')) || Number(attr(rg, 'end')) >= paras) says(`paragraphs ${attr(rg, 'st')}-${attr(rg, 'end')} of shape ${attr(t, 'spid')}, which has ${paras}`)
    }
    for (const b of under(timing, 'bldP')) if (!built.has(`${attr(b, 'spid')}:${attr(b, 'grpId')}`)) says(`a build entry of shape ${attr(b, 'spid')} without an effect`)
  }
  return out
}

/** the slide list of the presentation: its ids, and what the sections and the zooms say of them */
function listProblems(z: Unzipped): string[] {
  const out: string[] = []
  const xml = z['ppt/presentation.xml'] && strFromU8(z['ppt/presentation.xml'])
  if (!xml) return ['no ppt/presentation.xml']
  const list = /<(?:\w+:)?sldIdLst\b[^>]*?(?:\/>|>[\s\S]*?<\/(?:\w+:)?sldIdLst>)/.exec(xml)?.[0] ?? ''
  const ids = [...list.matchAll(/\sid="(\d+)"/g)].map((m) => Number(m[1]))
  if (new Set(ids).size !== ids.length) out.push('two slides with one id')
  if (ids.some((id) => id < 256 || id >= 2147483648)) out.push('a slide id out of range')
  const sections = /<(?:\w+:)?sectionLst\b[\s\S]*?<\/(?:\w+:)?sectionLst>/.exec(xml)?.[0]
  if (sections) {
    const named = [...sections.matchAll(/<(?:\w+:)?sldId\b[^>]*?\sid="(\d+)"/g)].map((m) => Number(m[1]))
    if (named.length !== ids.length || named.some((id, i) => id !== ids[i])) out.push(`the sections name the slides ${named.join()}, the presentation has ${ids.join()}`)
  }
  return out
}

export function presentationProblems(z: Unzipped, original?: Unzipped): string[] {
  const out = [...packageProblems(z, original), ...listProblems(z)]
  const types = z['[Content_Types].xml'] ? strFromU8(z['[Content_Types].xml']) : ''
  const overrides = new Map([...types.matchAll(/<Override\b[^>]*>/g)].map((m) => [/PartName="\/?([^"]*)"/.exec(m[0])![1], /ContentType="([^"]*)"/.exec(m[0])![1]]))
  for (const part of Object.keys(z)) {
    if (!/^ppt\/.*\.xml$/i.test(part)) continue
    for (const r of relsOf(z, part).values()) {
      const end = TYPE[kind(r.type)]
      // (`chartEx`, and the legacy and modern comments, share names with other types)
      if (end && !r.external && z[r.target] && !overrides.get(r.target)?.endsWith(end)) out.push(`${r.target}: the content type of a ${kind(r.type)} is ${overrides.get(r.target) ?? 'not said'}`)
    }
    out.push(...partProblems(z, part))
    for (const name of undeclared(strFromU8(z[part]))) out.push(`${part}: nothing declares the prefix of ${name}`)
    if (/^ppt\/slides\/[^/]+\.xml$/.test(part)) out.push(...timingProblems(z, part))
  }
  return [...new Set(out)]
}

export async function assertPresentationValid(blob: Blob | Uint8Array, original?: Blob | Uint8Array): Promise<void> {
  const problems = presentationProblems(await unzipBlob(blob), original ? await unzipBlob(original) : undefined)
  if (problems.length) throw new Error('PowerPoint would offer to repair this:\n  ' + problems.join('\n  '))
}
