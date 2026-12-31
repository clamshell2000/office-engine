/**
 * What the views, the PDF layout and the text exports make of a document's shapes and pictures, as read
 * (`drawing.ts`): the elements a slide has, and the text of text boxes laid over them. All sizes are px of the drawing's
 * own space, but those said to be pt. (Nothing here reads XML: the views load it.)
 */
import { frameOfText, heightFor } from '../pptx/textframe'
import type { SlideEl } from '../pptx/types'
import { elBy } from './rel-size'
import type { DiagramModel, Inline, TextFrame } from './types'

/** Word's default insets of a text box, px: 0.1 in left and right, 0.05 in above and below */
const INSETS: TextFrame['ins'] = [9.6, 4.8, 9.6, 4.8]

/** a text box of no drawing that is read: its text over the whole of `w` × `h` pt, which is the least it has */
export function plainFrame(w: number, h: number, n: number): TextFrame {
  return { n, box: { x: 0, y: 0, w: (w * 4) / 3, h: (h * 4) / 3 }, margins: [0, 0, 0, 0], ins: INSETS, anchor: 't', grow: true, least: true }
}

/** the texts of a box: those it says, else one over the whole of it */
export function framesOf(x: Extract<Inline, { t: 'box' }>): TextFrame[] {
  return x.frames ?? [plainFrame(x.w, x.h, x.blocks.length)]
}

/**
 * A growing box of `own` px, its one text `need` px high with its insets: the height it takes, its shape drawn so high,
 * and the text where that shape has it. Word adds to the text what the shape's text rectangle leaves above and below it
 * at the box's own height, and not at the new one: an oval lower than that has room to spare, and in a higher one the
 * end of the text is past the rectangle.
 */
export function fitToText(d: DiagramModel | undefined, frame: TextFrame, need: number, own: number): { drawing: DiagramModel | undefined; frame: TextFrame; height: number } {
  const el = frame.el === undefined ? undefined : d?.els[frame.el]
  const word = need + frame.margins[1] + frame.margins[3]
  const height = frame.least ? Math.max(own, (el?.t === 'shape' && heightFor(el, frame.box.w, need)) || word) : word
  if (own && Math.abs(height - own) <= 0.5) return { drawing: d, frame, height: own }
  const box = { ...frame.box, h: height }
  if (!d || !el) return { drawing: d, frame: { ...frame, box }, height }
  const drawn = { ...elBy(el, 1, el.box.h ? height / el.box.h : 1), box: { ...el.box, h: height } } as SlideEl
  const margins = drawn.t === 'shape' ? frameOfText(drawn) : undefined
  return { drawing: { ...d, h: height, box: { ...d.box, h: height }, els: d.els.map((e) => (e === el ? drawn : e)) }, frame: { ...frame, box, ...(margins ? { margins } : {}) }, height }
}

/** how far (px) below the top of such a box the text starts, with its insets, and how far above its foot it ends */
export function aroundText({ frame, height }: { frame: TextFrame; height: number }, need: number): [top: number, below: number] {
  const [, t, , b] = frame.margins
  const free = Math.max(0, height - t - b - need)
  const top = t + (frame.anchor === 'ctr' ? free / 2 : frame.anchor === 'b' ? free : 0)
  return [top, height - top - need]
}

type Img = Extract<Inline, { t: 'img' }>

/**
 * The group or canvas a picture's run stands in, as the element that draws it at the run's size: with the picture the run
 * has now (a replaced one in the place of the one it had)
 */
export function groupElement(x: Img): (SlideEl & { t: 'diagram' }) | undefined {
  if (!x.group) return undefined
  const { drawing, first } = x.group
  const els = drawing.els.map((e, i): SlideEl => {
    if (i !== first) return e
    if (e.t === 'pic') return { ...e, target: x.target, ...(x.repl ? { crop: undefined } : {}) }
    return e.t === 'shape' && e.fill?.t === 'img' ? { ...e, fill: { ...e.fill, target: x.target } } : e
  })
  return { ...drawing, box: { x: 0, y: 0, w: (x.w * 4) / 3, h: (x.h * 4) / 3 }, els }
}

/** a picture a drawing holds: its part, and its size */
const pictured = (e: SlideEl) => (e.t === 'pic' ? e.target : e.t === 'shape' && e.fill?.t === 'img' ? e.fill.target : undefined)

/**
 * The pictures of a drawing as runs, each with its alternative text; `skip`: the one that has its run already
 */
function picturesOf(els: SlideEl[] | undefined, alts: (string | undefined)[] | undefined, tc: Img['tc'], skip = -1): Img[] {
  return (els ?? []).flatMap((e, i): Img[] => {
    const target = i === skip ? undefined : pictured(e)
    return target ? [{ t: 'img', target, w: e.box.w * 0.75, h: e.box.h * 0.75, ...(alts?.[i] ? { alt: alts[i] } : {}), ...(tc ? { tc } : {}) }] : []
  })
}

/** the runs with what stands in each drawing as runs of its own: the pictures a download holds, and their texts */
export function groupPictures(runs: Inline[]): Inline[] {
  if (!runs.some((r) => (r.t === 'img' && (r.group || r.beside)) || r.t === 'box' || r.t === 'shape')) return runs
  return runs.flatMap((r): Inline[] => {
    if (r.t === 'img') {
      // (hidden: the pictures beside it are not)
      if (r.hidden) return [...picturesOf(r.beside?.before?.els, undefined, r.tc), r, ...picturesOf(r.beside?.after?.els, undefined, r.tc)]
      const g = r.group
      // (the run's own picture is the group's first: its alternative text is the group's, else its own)
      const own = g ? [...(g.first < 0 ? [] : [{ ...r, alt: r.alt ?? g.alts[g.first] }]), ...picturesOf(g.drawing.els, g.alts, r.tc, g.first)] : [r]
      return [...picturesOf(r.beside?.before?.els, undefined, r.tc), ...own, ...picturesOf(r.beside?.after?.els, undefined, r.tc)]
    }
    if (r.t === 'box') return [r, ...picturesOf(r.drawing?.els, r.alts, r.tc)]
    if (r.t === 'shape' && r.diagram && !r.label) {
      const got = picturesOf(r.diagram.els, undefined, r.tc)
      return got.length ? got : [r]
    }
    return [r]
  })
}

/** a picture run as the slide element that draws it: undefined where the bitmap stretched over its size is all */
export function pictureElement(x: Img): (SlideEl & { t: 'pic' }) | undefined {
  if (!x.look && !x.crop) return undefined
  const { flipH, flipV, rot, ...look } = x.look ?? {}
  const w = (x.w * 4) / 3
  const h = (x.h * 4) / 3
  // (a turned picture turns about its centre, in the middle of the room its turned frame takes)
  const room = turnedSize(w, h, rot)
  return { t: 'pic', box: { x: (room.w - w) / 2, y: (room.h - h) / 2, w, h, ...(rot ? { rot } : {}), ...(flipH ? { flipH } : {}), ...(flipV ? { flipV } : {}) }, target: x.target, ...look, ...(x.crop ? { crop: x.crop } : {}) }
}

/** the room a frame of `w` × `h` takes when turned by `rot` degrees: what a line, a cell or a page gives it */
export function turnedSize(w: number, h: number, rot: number | undefined): { w: number; h: number } {
  if (!rot) return { w, h }
  const a = (rot * Math.PI) / 180
  const c = Math.abs(Math.cos(a))
  const s = Math.abs(Math.sin(a))
  const whole = (v: number) => Math.round(v * 1000) / 1000
  return { w: whole(w * c + h * s), h: whole(w * s + h * c) }
}
