/**
 * Where a drawing is: svg:x, svg:y, svg:width, svg:height and draw:transform, as a frame DrawingML can say (a box,
 * turned about its middle and maybe mirrored; a skew is left out). Shared by the .odt and .odp converters.
 */
import { toPt, type ONode } from './common'

/** a frame, in points; rotation clockwise in degrees */
export interface Box {
  x: number
  y: number
  w: number
  h: number
  rot: number
  flipH: boolean
  flipV: boolean
}

/** 2D affine matrix: x' = a x + c y + e, y' = b x + d y + f */
type Mat = [number, number, number, number, number, number]

/** `m` then `n` */
const then = (m: Mat, n: Mat): Mat => [
  n[0] * m[0] + n[2] * m[1],
  n[1] * m[0] + n[3] * m[1],
  n[0] * m[2] + n[2] * m[3],
  n[1] * m[2] + n[3] * m[3],
  n[0] * m[4] + n[2] * m[5] + n[4],
  n[1] * m[4] + n[3] * m[5] + n[5],
]
const apply = (m: Mat, x: number, y: number): [number, number] => [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]]

const radians = (v: string) => {
  const m = /^\s*(-?[\d.]+(?:e-?\d+)?)\s*(deg|rad|grad)?\s*$/i.exec(v)
  if (!m) return 0
  const n = Number(m[1])
  const u = m[2]?.toLowerCase()
  return !Number.isFinite(n) ? 0 : u === 'deg' ? (n * Math.PI) / 180 : u === 'grad' ? (n * Math.PI) / 200 : n
}

/** a draw:transform is a few operations: what is past this is not looked at (a pattern over a long text takes minutes) */
const MAX_TRANSFORM = 4096

/**
 * draw:transform, its operations applied left to right (as LibreOffice does). ODF rotations turn
 * counterclockwise on the page, about its origin.
 */
function parseTransform(v: string | undefined): Mat | undefined {
  if (!v) return undefined
  let m: Mat = [1, 0, 0, 1, 0, 0]
  let n = 0
  for (const op of v.slice(0, MAX_TRANSFORM).matchAll(/([a-zA-Z]+)\s*\(([^)]*)\)/g)) {
    if (++n > 32) break
    const args = op[2].trim().split(/[\s,]+/).filter(Boolean)
    const len = (k: number) => toPt(args[k]) ?? 0
    let t: Mat | undefined
    switch (op[1].toLowerCase()) {
      case 'rotate': {
        const a = radians(args[0] ?? '0')
        t = [Math.cos(a), -Math.sin(a), Math.sin(a), Math.cos(a), 0, 0]
        break
      }
      case 'translate':
        t = [1, 0, 0, 1, len(0), args.length > 1 ? len(1) : 0]
        break
      case 'scale': {
        const sx = Number(args[0])
        const sy = args.length > 1 ? Number(args[1]) : sx
        if (Number.isFinite(sx) && Number.isFinite(sy)) t = [sx, 0, 0, sy, 0, 0]
        break
      }
      case 'skewx':
        t = [1, 0, Math.tan(radians(args[0] ?? '0')), 1, 0, 0]
        break
      case 'skewy':
        t = [1, Math.tan(radians(args[0] ?? '0')), 0, 1, 0, 0]
        break
      case 'matrix': {
        const k = args.slice(0, 4).map(Number)
        if (k.length === 4 && k.every(Number.isFinite)) t = [k[0], k[1], k[2], k[3], len(4), len(5)]
        break
      }
    }
    if (!t) continue
    const next = then(m, t)
    if (next.every(Number.isFinite)) m = next
  }
  return m
}

const finite = (v: number) => (Number.isFinite(v) ? v : 0)

/** the frame a matrix gives a w × h box at the origin: rotation from its x axis, a mirrored y axis as a vertical flip */
function decompose(m: Mat, w: number, h: number): Box {
  const sx = Math.hypot(m[0], m[1])
  const sy = Math.hypot(m[2], m[3])
  const det = m[0] * m[3] - m[1] * m[2]
  let rot = (finite(Math.atan2(m[1], m[0])) * 180) / Math.PI
  rot = ((rot % 360) + 360) % 360
  if (Math.abs(rot - Math.round(rot)) < 1e-6) rot = Math.round(rot) % 360
  const W = finite(w * (sx || 1))
  const H = finite(h * (sy || 1))
  const [cx, cy] = apply(m, w / 2, h / 2)
  return { x: finite(cx - W / 2), y: finite(cy - H / 2), w: W, h: H, rot, flipH: false, flipV: det < 0 }
}

/** where draw:transform puts a w × h frame of an element (undefined: it has none) */
export function transformedBox(el: ONode, w: number, h: number): Box | undefined {
  const tr = parseTransform(el.attrs['draw:transform'])
  return tr && decompose(then([1, 0, 0, 1, toPt(el.attrs['svg:x']) ?? 0, toPt(el.attrs['svg:y']) ?? 0], tr), w, h)
}

/** the frame of a shape: svg:x, svg:y, svg:width, svg:height and draw:transform */
export function frameBox(el: ONode): Box | undefined {
  const a = el.attrs
  const w = Math.max(0, toPt(a['svg:width']) ?? 0)
  const h = Math.max(0, toPt(a['svg:height']) ?? 0)
  const x = toPt(a['svg:x'])
  const y = toPt(a['svg:y'])
  const turned = transformedBox(el, w, h)
  if (turned) return turned
  if (x === undefined && y === undefined && !a['svg:width'] && !a['svg:height']) return undefined
  return { x: x ?? 0, y: y ?? 0, w, h, rot: 0, flipH: false, flipV: false }
}

/** the end points of a line (draw:line, draw:connector, draw:measure), transformed */
export function linePoints(el: ONode): [number, number, number, number] {
  const a = el.attrs
  const p = [a['svg:x1'], a['svg:y1'], a['svg:x2'], a['svg:y2']].map((v) => toPt(v) ?? 0)
  const tr = parseTransform(a['draw:transform'])
  if (!tr) return [p[0], p[1], p[2], p[3]]
  const [x1, y1] = apply(tr, p[0], p[1])
  const [x2, y2] = apply(tr, p[2], p[3])
  return [finite(x1), finite(y1), finite(x2), finite(y2)]
}
