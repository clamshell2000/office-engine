/**
 * Sizes and places said as a share of the page (`wp14:sizeRelH`, `sizeRelV`, `pctPosHOffset`, `pctPosVOffset`). The file
 * has a size in `wp:extent` too, which stands for the page it was written for and is often far off; Word goes by the
 * share. What an object is a share of depends on the section it stands in, which is known once its blocks are read, so
 * the reader says the share and `fitSections` makes the size of it: for the pages of a PDF, for the view, and again when
 * the page setup or the sections change.
 */
import type { GeomPath } from '../pptx/geometry'
import type { Box, SlideEl } from '../pptx/types'
import { sidesOf, type Section } from './sections'
import type { Block, DiagramModel, DocxMeta, Inline, PageSetup, Paragraph, Share } from './types'

/** what a share of a width or a height is of (`relativeFrom`) */
export function shareOf(page: PageSetup, from: string, across: boolean): number {
  const s = sidesOf(page)
  const whole = across ? s.w : s.h
  const [before, after] = across ? [s.ml, s.mr] : [s.mt, s.mb]
  const first = from === (across ? 'leftMargin' : 'topMargin') || from === 'insideMargin'
  const last = from === (across ? 'rightMargin' : 'bottomMargin') || from === 'outsideMargin'
  return Math.max(0, from === 'page' ? whole : first ? before : last ? after : whole - before - after)
}

/** the box scaled, and the paths that are in px of it */
const boxBy = (b: Box, sx: number, sy: number): Box => ({ ...b, x: b.x * sx, y: b.y * sy, w: b.w * sx, h: b.h * sy })

/** path data of absolute commands (M, L, C, Q, A, Z, as the readers write it) scaled */
function pathBy(d: string, sx: number, sy: number): string {
  let cmd = ''
  let at = 0
  return d.replace(/[A-Za-z]|-?(?:\d+\.?\d*|\.\d+)(?:e[-+]?\d+)?/g, (t) => {
    if (/^[A-Za-z]$/.test(t)) return ((cmd = t), (at = 0), t)
    const i = at++
    // (of an arc: the two radii, the turn and two flags, which stay, and the point it ends at)
    const by = cmd === 'A' ? [sx, sy, 1, 1, 1, sx, sy][i % 7] : i % 2 ? sy : sx
    return by === 1 ? t : String(+(Number(t) * by).toFixed(3))
  })
}

/** a shape of a drawing whose frame is scaled: its text keeps its size, as in Word */
export function elBy(el: SlideEl, sx: number, sy: number): SlideEl {
  const box = boxBy(el.box, sx, sy)
  if (el.t === 'diagram') return { ...drawingBy(el, sx, sy), box }
  if (el.t === 'table') return { ...el, box, cols: el.cols.map((c) => c * sx), rows: el.rows.map((r) => ({ ...r, h: r.h * sy })) }
  if (el.t !== 'shape' && el.t !== 'pic') return { ...el, box }
  const paths = el.paths?.map((p: GeomPath) => ({ ...p, d: pathBy(p.d, sx, sy) }))
  return { ...el, box, ...(el.path !== undefined ? { path: pathBy(el.path, sx, sy) } : {}), ...(paths ? { paths } : {}) }
}

const drawingBy = (d: DiagramModel, sx: number, sy: number): DiagramModel => ({ ...d, box: boxBy(d.box, sx, sy), w: d.w * sx, h: d.h * sy, els: d.els.map((e) => elBy(e, sx, sy)) })

/**
 * Whether a box is as high as its text, whatever height the file says: Word sets the height of such a box anew each time
 * it lays the text out, and may save another one (that of a cover page is the share of the page it was made with)
 */
export const asHighAsText = (x: Inline): boolean => x.t === 'box' && x.frames?.length === 1 && !!x.frames[0].grow && !x.frames[0].least

type Obj = Extract<Inline, { t: 'img' | 'box' | 'shape' }>

/** an object `w` × `h` pt large, with what it holds scaled to that */
function sized(x: Obj, w: number, h: number): Obj {
  const [sx, sy] = [x.w ? w / x.w : 1, x.h ? h / x.h : 1]
  if (x.t === 'img') return { ...x, w, h, ...(x.group ? { group: { ...x.group, drawing: drawingBy(x.group.drawing, sx, sy) } } : {}) }
  if (x.t === 'shape') return { ...x, w, h, ...(x.diagram ? { diagram: drawingBy(x.diagram, sx, sy) } : {}), ...(x.arts ? { arts: x.arts.map((a) => ({ ...a, box: boxBy(a.box, sx, sy) })) } : {}) }
  const frames = x.frames?.map((f) => ({ ...f, box: boxBy(f.box, sx, sy), margins: [f.margins[0] * sx, f.margins[1] * sy, f.margins[2] * sx, f.margins[3] * sy] as [number, number, number, number] }))
  return { ...x, w, h, ...(frames ? { frames } : {}), ...(x.drawing ? { drawing: drawingBy(x.drawing, sx, sy) } : {}) }
}

/** the size the shares of a float make of an object on `page`; undefined: it has that, or none is said */
function fitted(x: Inline, page: PageSetup): Inline | undefined {
  if (x.t !== 'img' && x.t !== 'box' && x.t !== 'shape') return undefined
  const size = x.fl?.size
  // (one resized here has the size it was given)
  if (!size || (x.t === 'img' && x.resized)) return undefined
  const of = (share: Share | undefined, own: number, across: boolean) => (share ? +(share[0] * shareOf(page, share[1], across)).toFixed(2) || own : own)
  const [w, h] = [of(size.w, x.w, true), asHighAsText(x) ? x.h : of(size.h, x.h, false)]
  return Math.abs(w - x.w) < 0.05 && Math.abs(h - x.h) < 0.05 ? undefined : sized(x, w, h)
}

/** `block` with the objects in it, in its cells and in its text boxes fitted to `page`; the same one where none changes */
export function fitBlock(block: Block, page: PageSetup): Block {
  if (block.t === 'p') {
    let changed = false
    const runs = block.runs.map((x) => {
      let next = fitted(x, page) ?? x
      if (next.t === 'box') {
        const blocks = fitBlocks(next.blocks, page)
        if (blocks !== next.blocks) next = { ...next, blocks }
      }
      changed ||= next !== x
      return next
    })
    return changed ? ({ ...block, runs } as Paragraph) : block
  }
  if (block.t !== 'tbl') return block
  let changed = false
  const rows = block.rows.map((row) => {
    let own = false
    const cells = row.cells.map((c) => {
      const blocks = fitBlocks(c.blocks, page)
      if (blocks === c.blocks) return c
      own = changed = true
      return { ...c, blocks }
    })
    return own ? { ...row, cells } : row
  })
  return changed ? { ...block, rows } : block
}

export function fitBlocks(blocks: Block[], page: PageSetup): Block[] {
  let out: Block[] | undefined
  for (let i = 0; i < blocks.length; i++) {
    const next = fitBlock(blocks[i], page)
    if (next !== blocks[i]) (out ??= blocks.slice())[i] = next
  }
  return out ?? blocks
}

/**
 * The blocks of the body fitted, each to the page of its section, in place. `seen` keeps what was fitted to which page,
 * for a view that does this at every change; `changed` is told of each block that another one took the place of.
 */
export function fitBody(blocks: Block[], sections: Section[], seen?: WeakMap<Block, PageSetup>, changed?: (next: Block, old: Block) => void): void {
  for (let i = 0, s = 0; i < blocks.length; i++) {
    while (s < sections.length - 1 && sections[s].end < i) s++
    const b = blocks[i]
    const page = sections[s].page
    if (seen?.get(b) === page) continue
    const next = fitBlock(b, page)
    seen?.set(next, page)
    if (next === b) continue
    blocks[i] = next
    changed?.(next, b)
  }
}

const PARTS = ['header', 'footer', 'firstHeader', 'firstFooter', 'evenHeader', 'evenFooter'] as const

/** the headers and footers fitted to the page of the first section that shows each; the same `meta` where none changes */
export function fitParts(meta: DocxMeta, sections: Section[]): DocxMeta {
  let out: DocxMeta | undefined
  const parts = meta.parts
  if (parts) {
    let next: Map<string, Block[]> | undefined
    for (const [id, blocks] of parts) {
      const sec = sections.find((s) => Object.values(s.hf).includes(id))
      const fit = sec && fitBlocks(blocks, sec.page)
      if (fit && fit !== blocks) (next ??= new Map(parts)).set(id, fit)
    }
    if (next) out = { ...meta, parts: next }
  }
  // (and those of the last section, by kind)
  for (const kind of PARTS) {
    const blocks = meta[kind]
    const fit = blocks && fitBlocks(blocks, sections[sections.length - 1]?.page ?? meta.page)
    if (fit && fit !== blocks) out = { ...(out ?? meta), [kind]: fit }
  }
  return out ?? meta
}
