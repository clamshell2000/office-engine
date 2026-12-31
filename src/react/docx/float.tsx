/**
 * A floating object that takes no room in the text of a page on screen: a picture, a text box or a shape over or behind
 * the text, and in a header or footer any one. Its element is the object's character in the text, out of the flow, at
 * the place the PDF layout gives it (`placeFloat`), worked out from where its paragraph, cell and column stand, and again
 * whenever the page changes.
 */
import { useRef, type CSSProperties, type ReactNode } from 'react'
import { byCell, holdOnPage, levelOf, placeInCell, placeObject, PLACES, underText } from '../../core/docx/layout/place'
import type { Float } from '../../core/docx/types'
import { useIsoLayoutEffect } from '../common/hooks'
import { isElement, sizeObserver } from '../common/dom'

const PX = 96 / 72

/** reads where one float stands and belongs, and hands back the writing of it (nothing: it is there) */
type Place = () => (() => void) | undefined

/** what places each float element, for one who cannot wait for it (see `placeFloats`) */
const places = new WeakMap<Element, Place>()

/** where each float of a header or footer was put, for what it lies over */
const stands = new WeakMap<Element, { fl: Float; x: number; y: number; w: number; h: number }>()

/** where a float of a header or footer is drawn in that: those behind its text, the text's shading (0), what is under
 * the text, the text itself (`PLACES`, see `.de-hf`), what covers it */
const edgeLevel = (fl: Float, under: boolean) => levelOf(fl) + (fl.behind ? -PLACES - 1 : under ? 0 : PLACES)

/**
 * All of `root` are read before any is written: a read after a write lays the page out anew, once for each float. (Where
 * the floats of a header stand says which of them are under its text.)
 */
function run(root: Element, all: Iterable<Place>): boolean {
  const writes = [...all].map((f) => f()).filter((w) => !!w)
  for (const write of writes) write()
  for (const part of root.querySelectorAll('.de-hf')) {
    const floats = [...part.querySelectorAll<HTMLElement>('.de-float')].flatMap((el) => (stands.has(el) ? [{ el, ...stands.get(el)! }] : []))
    const under = underText(floats)
    floats.forEach(({ el, fl }, i) => (el.style.zIndex = String(edgeLevel(fl, under[i]))))
  }
  return writes.length > 0
}

/** places every float under `root` at once: for pages that are printed or written to a file */
export function placeFloats(root: Element): void {
  run(root, [...root.querySelectorAll('.de-float')].flatMap((el) => places.get(el) ?? []))
}

/** what a page tells (it bubbles) when a float of it has been placed: what is drawn round it goes there too */
export const PLACED = 'de-floats-placed'

/** The floats of a page that are placed again when something of it changes: one watch for each page. */
const watched = new WeakMap<Element, { all: Set<Place>; later: () => void; sized: ResizeObserver; stop: () => void }>()

function watch(page: Element, el: Element, place: Place): () => void {
  let w = watched.get(page)
  if (!w) {
    const all = new Set<Place>()
    let soon = false
    let due = 0
    const now = () => {
      if (run(page, all)) page.dispatchEvent(new CustomEvent(PLACED, { bubbles: true }))
    }
    // (after the floats of this render have all come, before the browser paints)
    const first = () => {
      if (!soon) queueMicrotask(() => ((soon = false), now()))
      soon = true
    }
    const later = () => (due ||= requestAnimationFrame(() => ((due = 0), now())))
    const changed = new MutationObserver((list) => {
      // (the places written here are no change of the page)
      if (list.some((m) => !(isElement(m.target) && m.target.closest('.de-float')))) later()
    })
    changed.observe(page, { subtree: true, childList: true, characterData: true, attributes: true, attributeFilter: ['style', 'data-setup'] })
    const sized = sizeObserver(page, later)
    for (const e of page.querySelectorAll('.de-page-body, .de-hf')) sized.observe(e)
    watched.set(page, (w = { all, later: first, sized, stop: () => (changed.disconnect(), sized.disconnect(), cancelAnimationFrame(due)) }))
  }
  w.all.add(place)
  // (a text box grows with its text, and one aligned at the foot or in the middle moves with that)
  w.sized.observe(el)
  w.later()
  return () => {
    w.all.delete(place)
    w.sized.unobserve(el)
    if (!w.all.size) {
      w.stop()
      watched.delete(page)
    }
  }
}

interface FloatProps {
  fl: Float
  /** the size it is drawn in (px): of a turned picture its turned frame. No width: the line's */
  w: number
  h: number
  /** its height is that of its content (a text box that fits its text): `h` at the least, or whatever that is */
  grows?: 'least' | 'text'
  /** how far a turned picture's frame reaches past the unturned one, left and above */
  lean?: [number, number]
  /** in a header or footer */
  edge: boolean
  obj: Record<string, unknown>
  label?: string
  className?: string
  style?: CSSProperties
  children: ReactNode
}

export function FloatOnPage({ fl, w, h, grows, lean, edge, obj, label, className, style, children }: FloatProps) {
  const host = useRef<HTMLSpanElement>(null)
  useIsoLayoutEffect(() => {
    const el = host.current
    const page = el?.closest<HTMLElement>('[data-setup]')
    const para = el?.closest<HTMLElement>('.de-p')
    if (!el || !page || !para) return
    const place: Place = () => {
      const s = JSON.parse(page.dataset.setup!) as { w: number; h: number; ml: number; mr: number; mt: number; mb: number; even?: boolean }
      const from = page.getBoundingClientRect()
      // (the page may be zoomed: what is measured is brought back to its own px)
      const z = from.width / (s.w * PX) || 1
      /** where the text of a box stands across, from the page's left (a cell's: without its lines, as in the PDF) */
      const across = (box: Element): [number, number] => {
        const cs = getComputedStyle(box)
        const r = box.getBoundingClientRect()
        const [l, rt] = [parseFloat(cs.paddingLeft), parseFloat(cs.paddingRight)]
        return [(r.left - from.left) / z + l, r.width / z - l - rt]
      }
      const column = across(para.closest('.de-page-col, .de-page-body, .de-hf') ?? page)
      const cell = para.closest('td, th')
      // (where the paragraph starts in the PDF: below the space before it)
      const paraTop = (para.getBoundingClientRect().top - from.top) / z + Number(para.dataset.above ?? 0) * PX
      const wide = w || column[1]
      const tall = grows ? Math.max(grows === 'least' ? h : 0, el.getBoundingClientRect().height / z) : h
      let at: { x: number; y: number }
      const own = cell && across(cell)
      if (own && byCell(fl)) {
        at = placeInCell(fl, wide, tall, own[0], own[1], paraTop, lean)
        // (the PDF holds those of a header's table where the cell has them)
        if (!edge) {
          const box = { ...at, w: wide, h: tall }
          holdOnPage(box, fl, s)
          at = box
        }
      } else at = placeObject(fl, wide, tall, own ? own[0] : column[0], column[1], paraTop, s, s.even, lean)
      if (edge) stands.set(el, { fl, ...at, w: wide, h: tall })
      // (whatever it is positioned in: moved from where it is now by what is missing)
      const now = el.getBoundingClientRect()
      const [left0, top0] = [parseFloat(el.style.left) || 0, parseFloat(el.style.top) || 0]
      const left = left0 + at.x - (now.left - from.left) / z
      const top = top0 + at.y - (now.top - from.top) / z
      const sized = w ? undefined : `${wide}px`
      if (Math.abs(left - left0) <= 0.1 && Math.abs(top - top0) <= 0.1 && (!sized || el.style.width === sized)) return
      return () => {
        if (sized) el.style.width = sized
        el.style.left = `${left}px`
        el.style.top = `${top}px`
      }
    }
    places.set(el, place)
    return watch(page, el, place)
  })
  // (those behind the text are under its shading too, the others over it, as in the PDF)
  const under = edge && !fl.behind && fl.wrap !== 'none'
  const z = edge ? edgeLevel(fl, under) : levelOf(fl)
  const size: CSSProperties = { left: 0, top: 0, zIndex: z, ...(w ? { width: `${w}px` } : {}), ...(grows === 'text' ? {} : { [grows ? 'minHeight' : 'height']: `${h}px` }) }
  return (
    <span {...obj} ref={host} className={className ? `de-float ${className}` : 'de-float'} data-behind={fl.behind ? '' : undefined} data-under={under ? '' : undefined} style={{ ...style, ...size }} {...(label ? { role: 'img', 'aria-label': label } : {})}>
      {children}
    </span>
  )
}
