/**
 * Which placeholder of another layout each shape of a slide takes, and what that does to a picture in one.
 */

export interface Placeholder {
  type?: string
  idx?: string
}

/** what a shape in a placeholder holds: a picture and a table or chart go into no place for text alone */
export type Holds = 'text' | 'picture' | 'object'

/** the number of a placeholder that has none in the slide's layout, as PowerPoint writes it */
export const NO_PLACE = '4294967295'

const OBJECTS = ['chart', 'tbl', 'dgm', 'media', 'clipArt']

/** which placeholders may stand for one another: the two titles; text and content of any kind, a subtitle among them */
const phClass = (p: Placeholder) => (p.type === 'title' || p.type === 'ctrTitle' ? 'title' : !p.type || ['body', 'obj', 'subTitle'].includes(p.type) ? 'body' : p.type)
/** a place for content of any kind (not one for text, as `body` and `subTitle` are) */
const isContent = (p: Placeholder) => !p.type || p.type === 'obj'
const sameIdx = (a: Placeholder, b: Placeholder) => (a.idx ?? '0') === (b.idx ?? '0')

/** whether what a shape holds can be in the place `to` */
const fits = (holds: Holds, to: Placeholder) => holds === 'text' || (phClass(to) !== 'title' && to.type !== 'body' && to.type !== 'subTitle')

/**
 * For each of `shapes` the one of `places` it takes, or none: a picture a picture place before all; then the place of
 * its own class and number; then one of its class; and a picture, table or chart a place for content. Each place is
 * taken once, those of an earlier rule first.
 */
export function matchHolders<F extends Placeholder>(shapes: { ph: Placeholder; holds: Holds }[], places: F[]): (F | undefined)[] {
  const free = [...places]
  const out: (F | undefined)[] = shapes.map(() => undefined)
  const match = (rule: (ph: Placeholder, holds: Holds, to: F) => boolean) =>
    shapes.forEach(({ ph, holds }, k) => {
      if (out[k]) return
      const i = free.findIndex((to) => fits(holds, to) && rule(ph, holds, to))
      if (i >= 0) [out[k]] = free.splice(i, 1)
    })
  match((ph, holds, to) => holds === 'picture' && to.type === 'pic' && sameIdx(ph, to))
  match((_, holds, to) => holds === 'picture' && to.type === 'pic')
  match((ph, _, to) => phClass(ph) === phClass(to) && sameIdx(ph, to))
  match((ph, _, to) => phClass(ph) === phClass(to))
  match((ph, holds, to) => (holds !== 'text' || OBJECTS.includes(ph.type ?? '')) && isContent(to))
  return out
}

/** the sides `a:srcRect` cuts off a picture, as fractions */
export type Crop = [l: number, t: number, r: number, b: number]

/**
 * The crop of a picture whose frame was `from` (with the crop `crop`) and is now `to`, so that it is not squeezed;
 * `picture`: the width of the whole picture over its height. A crop that only fills the frame (equal at both ends of
 * one direction, none in the other) is worked out anew from the whole picture: back in the frame of before it is the
 * one of before. Any other was chosen by hand, and nothing it cut off comes back: more is cut off what it left.
 */
export function cropFor(crop: Crop, picture: number, to: number): Crop {
  const [l, t, r, b] = crop
  const near = (x: number, y: number) => Math.abs(x - y) < 1e-4
  const fill = (near(l, r) && near(t, 0) && near(b, 0)) || (near(t, b) && near(l, 0) && near(r, 0))
  const [left, top, right, bottom] = fill ? [0, 0, 0, 0] : crop
  const [w, h] = [1 - left - right, 1 - top - bottom]
  if (!(w > 0 && h > 0 && picture > 0 && to > 0)) return crop
  // (the shape of what is shown now, against that of the new frame)
  const shown = (picture * w) / h
  const [x, y] = shown > to ? [(w * (1 - to / shown)) / 2, 0] : [0, (h * (1 - shown / to)) / 2]
  return [left + x, top + y, right + x, bottom + y]
}
