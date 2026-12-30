import { describe, expect, test } from 'bun:test'
import { Cfb } from '../src/core/legacy/cfb'
import { geomXml, presetOf } from '../src/core/legacy/art/geometry'
import { P, type Props } from '../src/core/legacy/art/props'
import { isTextShape, warpXml } from '../src/core/legacy/art/wordart'
import { docToDocx } from '../src/core/legacy/doc'
import { pptToPptx } from '../src/core/legacy/ppt'
import { rtfToDocx } from '../src/core/legacy/rtf'
import { adjValues, geomDef, geomPaths, shapeParts } from '../src/core/pptx/geometry'
import { parsePath } from '../src/core/draw/path'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { parseXml } from '../src/core/xml'
import { DocBuilder } from './doc-builder'
import { defaultMaster, fixed, PptBuilder, shape } from './ppt-builder'

/*
 * The adjust values of a binary shape are converted to those of the DrawingML preset of its type (or, where no preset
 * can have the binary outline, to a written-out one). Each case below says where points of the binary shape are for its
 * values, from the shape type's own formulas, and they must lie on the outline that is written.
 */

type Pt = [number, number]
/** points in the shape's own 21600 × 21600 space; `s`: units of that space in the frame's shorter side */
type Points = (v: number[], s: { short: (units: number) => Pt }) => Pt[]
interface Case {
  /** the default values, then three others */
  values: number[][]
  points: Points
  /** only in a square frame: the preset measures both directions by one side there */
  square?: boolean
  /** px */
  within?: number
}

const C = 10800
const D = 21600
const polar = (r: number, deg: number): Pt => [C + r * Math.cos((deg * Math.PI) / 180), C + r * Math.sin((deg * Math.PI) / 180)]
const deg = (n: number) => n * 65536

const CASES: Record<number, Case> = {}
const add = (spts: number[], values: number[][], points: Points, square?: boolean) => {
  for (const spt of spts) CASES[spt] = { values, points, square }
}
// (corners measured by the shorter side in both formats)
add([2], [[3600], [1800], [5400], [9000]], ([a], { short }) => {
  const [x, y] = short(a)
  return [[x, 0], [0, y], [D - x, 0], [D, D - y]]
})
add([5], [[10800], [5400], [16200], [21600]], ([a]) => [[a, 0], [0, D], [D, D]])
add([7], [[5400], [2700], [8100], [10800]], ([a]) => [[a, 0], [D, 0], [D - a, D], [0, D]])
add([8], [[5400], [2700], [8100], [10800]], ([a]) => [[0, 0], [D, 0], [D - a, D], [a, D]])
add([9], [[5400], [2700], [8100], [10800]], ([a]) => [[a, 0], [D - a, 0], [D, C], [a, D], [0, C]])
add([10], [[6326], [3000], [5000], [8000]], ([a]) => [[a, 0], [0, a], [D - a, D], [D, D - a]], true)
add([11], [[5400], [2700], [8100], [9000]], ([a]) => [[a, 0], [a, a], [0, a], [D - a, D - a]], true)
add([13, 14], [[16200, 5400], [10800, 2700], [18900, 8100], [5400, 0]], ([a, b]) => [[a, 0], [D, C], [a, D], [0, b], [a, b], [a, D - b]])
add([66], [[5400, 5400], [10800, 2700], [2700, 8100], [16200, 0]], ([a, b]) => [[a, 0], [0, C], [a, D], [D, b], [a, b]])
add([67], [[16200, 5400], [10800, 2700], [18900, 8100], [5400, 0]], ([a, b]) => [[0, a], [C, D], [D, a], [b, 0], [b, a]])
add([68], [[5400, 5400], [10800, 2700], [2700, 8100], [16200, 0]], ([a, b]) => [[0, a], [C, 0], [D, a], [b, D], [b, a]])
add([15], [[16200], [10800], [18900], [5400]], ([a]) => [[0, 0], [a, 0], [D, C], [a, D]])
add([55], [[16200], [12000], [18900], [11000]], ([a]) => [[a, 0], [D, C], [a, D], [D - a, C]])
add([16], [[5400], [2700], [8100], [10800]], ([a]) => [[a, 0], [D, 0], [0, a], [D - a, a]], true)
add([21], [[3600], [1800], [5400], [9000]], ([a]) => [[a, 0], [0, a], [D, D - a]], true)
add([22], [[5400], [2700], [8100], [10800]], ([a]) => [[0, a / 2], [C, a], [C, 0], [D, a / 2]])
add([23], [[5400], [2700], [8100], [9000]], ([a]) => [[0, C], [a, C], [C, a], [D - a, C], [C, D]])
add([57], [[2700], [1350], [4050], [5400]], ([a]) => [[0, C], [C, 0], [D, C], [C, D], [a, C], [D - a, C]], true)
add([65], [[18900], [16200], [17550], [20000]], ([a]) => [[0, 0], [D, 0], [D, a], [a, D], [0, D]], true)
add([69], [[4320, 5400], [2700, 2700], [6480, 8100], [8000, 4000]], ([a, b]) => [[a, 0], [0, C], [a, D], [a, b], [D - a, b], [D, C]])
add([70], [[5400, 4320], [2700, 2700], [8100, 6480], [4000, 8000]], ([a, b]) => [[0, b], [C, 0], [D, b], [a, b], [a, D - b]])
add([93, 94], [[16200, 5400], [10800, 2700], [18900, 8100], [13000, 4000]], ([a, b]) => [[a, 0], [D, C], [a, D], [a, b], [a, D - b]])
add([76], [[6500, 8600, 4300], [7000, 9000, 2000], [5000, 9500, 3000], [8000, 9800, 5000]], ([a, b, c]) => [[C, 0], [c, a], [c, b], [b, b], [b, c], [a, c], [0, C], [D - c, D - a], [C, D]])
const boxed = [[5400, 3600, 8100], [2700, 6000, 9000], [6000, 4000, 8500]]
add([77], [[7200, 5400, 3600, 8100], ...boxed.map((v) => [9000, ...v])], ([a, b, c, d]) => [[a, 0], [D, 0], [D, D], [a, d], [c, d], [c, b], [0, C]])
add([78], [[14400, 5400, 18000, 8100], [12000, 5400, 18000, 8100], [10000, 2700, 15000, 9000], [15000, 8100, 19000, 9500]], ([a, b, c, d]) => [[0, 0], [a, 0], [a, d], [c, d], [c, b], [D, C]])
add([79], [[7200, 5400, 3600, 8100], ...boxed.map((v) => [9000, ...v])], ([a, b, c, d]) => [[0, a], [d, a], [d, c], [b, c], [C, 0], [D, D]])
add([80], [[14400, 5400, 18000, 8100], [12000, 5400, 18000, 8100], [10000, 2700, 15000, 9000], [15000, 8100, 19000, 9500]], ([a, b, c, d]) => [[0, 0], [0, a], [d, a], [d, c], [b, c], [C, D]])
const both = [[5400, 5500, 2700, 8100], [6000, 4000, 2000, 9000], [7000, 6000, 3000, 8500], [4500, 7000, 1500, 9500]]
add([81], both, ([a, b, c, d]) => [[a, 0], [a, d], [c, d], [c, b], [0, C], [D, C], [D - a, 0]])
add([82], both, ([a, b, c, d]) => [[0, a], [d, a], [d, c], [b, c], [C, 0], [C, D], [0, D - a]])
add([83], [[5400, 8100, 2700, 9400], [6000, 8500, 2000, 9800], [4000, 7000, 1500, 8500], [7000, 9000, 3000, 10000]], ([a, b, c, d]) => [[a, a], [d, a], [d, c], [b, c], [C, 0], [D, C], [C, D], [0, C]])
add([84], [[2700], [1350], [4050], [5400]], ([a]) => [[0, 0], [a, a], [D - a, a], [D - a, D - a]], true)
add([85], [[1800], [900], [3600], [5400]], ([a]) => [[D, 0], [0, a], [0, D - a], [D, D]])
add([86], [[1800], [900], [3600], [5400]], ([a]) => [[0, 0], [D, a], [D, D - a], [0, D]])
add([87], [[1800, 10800], [900, 5400], [2700, 14000], [3600, 9000]], ([a, b]) => [[D, 0], [C, a], [0, b], [C, b - a], [C, b + a], [D, D]])
add([88], [[1800, 10800], [900, 5400], [2700, 14000], [3600, 9000]], ([a, b]) => [[0, 0], [C, a], [D, b], [C, b - a], [C, b + a], [0, D]])
add([89], [[9340, 18500, 6200], [11000, 19000, 4000], [8000, 17000, 5000], [12000, 20000, 7000]], ([a, b, c]) => [[0, a + (D - a) / 2], [c, a], [c, a + D - b], [a, c], [a + (D - a) / 2, 0], [D, c], [b, b], [c, D]])
add([90], [[9340, 18500, 7200], [11000, 19000, 4000], [8000, 17000, 5000], [12000, 20000, 7000]], ([a, b, c]) => [[0, a + D - b + D - b], [a + D - b, c], [a, c], [a + (D - a) / 2, 0], [D, c], [b, c], [b, D], [0, D]])
add([91], [[15100, 2900], [12500, 1000], [17000, 4000], [14000, 5000]], ([a, b]) => [[0, D], [0, 12160], [12427, b], [a, b], [a, 0], [D, 6079], [a, 12158], [a, 12158 - b], [2 * (6079 - b), D]])
const angled: Points = ([a, b]) => [polar(C, a / 65536), polar(C, 180 - a / 65536), polar(b, a / 65536), polar(b, 180 - a / 65536)]
add([95], [[deg(180), 5400], [deg(150), 2700], [deg(200), 8100], [deg(-30), 5400]], angled, true)
add([96], [[17520], [16515], [17000], [15510]], ([a]) => [[4870, 33030 - a], [16730, 33030 - a]])
const starred = (tips: number): Points => ([a]) => [1, 3, 5].map((k) => polar(C - a, -90 + (k * 180) / tips))
add([187], [[8100], [5400], [2700], [10000]], starred(4))
add([58], [[2538], [1000], [5400], [8100]], starred(8))
add([18, 59], [[2700], [1350], [5400], [8100]], starred(16))
add([92], [[2700], [1350], [5400], [8100]], starred(24))
add([60], [[2700], [1350], [5400], [8100]], starred(32))
add([97], [[2700], [1350], [4000], [5400]], ([a]) => [[a, a / 2], [D - a, D - a / 2]], true)
add([98], [[2700], [1350], [4000], [5400]], ([a]) => [[a / 2, a], [D - a / 2, D - a]], true)
add([61, 62, 63], [[1350, 25920], [-3000, 15000], [24000, 4000], [6000, -5000]], ([a, b]) => [[a, b]])
// (the callout's point is the middle of the smallest of the cloud's bubbles)
add([106], [[1350, 25920], [-3000, 15000], [24000, 4000], [6000, -5000]], ([a, b]) => [[a, b]])
CASES[106].within = 7
add([17], [[1400], [3000], [8000], [15000]], ([a]) => [[a, D], [3590, 18050], [18010, 18050], [D, 3590]])
add([64], [[2809, 10800], [1400, 10800], [2000, 10800], [4000, 10800]], ([a]) => [[0, a], [D, a]])
add([188], [[1404, 10800], [700, 10800], [1000, 10800], [2000, 10800]], ([a]) => [[0, a], [D, a]])
add([183], [[5400], [4000], [7000], [8500]], ([a]) => [[a, C], [C, a], [0, C], [D, C]])
add([184], [[10800], [5400], [8100], [16200]], ([a]) => [[a, C], [D, 0], [D, D]])
add([185], [[3700], [1800], [5400], [8000]], ([a]) => [[0, a], [a, 0], [D, a], [D - a, D]], true)
add([186], [[1800], [900], [2700], [4000]], ([a]) => [[2 * a, 0], [a, a], [a, C - a], [0, C], [D - a, D - a]], true)
add([53], [[5400, 2700], [2700, 1800], [6000, 4000], [4000, 6000]], ([a, b]) => [[a, b], [D - a, b]])
add([54], [[5400, 18900], [2700, 19800], [6000, 17600], [4000, 15600]], ([a, b]) => [[a, b], [D - a, b]])
add([34], [[10800], [5400], [16200], [25000]], ([a]) => [[a, 0], [a, D]])
add([35], [[10800, 10800], [5400, 16200], [16200, 5400], [-3000, 8000]], ([a, b]) => [[a, 0], [a, b], [D, b]])
add([36], [[10800, 10800, 10800], [5400, 16200, 8100], [16200, 5400, 18000], [-3000, 8000, 24000]], ([a, b, c]) => [[a, 0], [a, b], [c, b], [c, D]])
add([38], [[10800], [5400], [16200], [25000]], ([a]) => [[a, C]])
add([39], [[10800, 10800], [5400, 16200], [16200, 5400], [6000, 8000]], ([a, b]) => [[a, b / 2], [(a + D) / 2, b]])
add([40], [[10800, 10800, 10800], [5400, 16200, 8100], [16200, 5400, 18000], [6000, 8000, 12000]], ([a, b, c]) => [[a, b / 2], [(a + c) / 2, b]])
/** the leader's points, the file's last first */
const leader: Points = (v) => v.reduce<Pt[]>((out, x, i) => (i % 2 ? [...out, [v[i - 1], x]] : out), [])
const moved = (def: number[]) => [def, ...[1, 2, 3].map((k) => def.map((v, i) => v + k * 900 * (i % 2 ? 1 : -1)))]
add([41, 44, 47, 50], moved([-8300, 24500, -1800, 4000]), leader)
add([178, 179, 180, 181], moved([-1800, 24500, -1800, 4000]), leader)
add([42, 45, 48, 51], moved([-10000, 24500, -3600, 4000, -1800, 4000]), leader)
add([43, 46, 49, 52], moved([23400, 24500, 25200, 21600, 25200, 4000, 23400, 4000]), leader)
add([99], [[deg(180), 0, 5500], [deg(135), deg(45), 4000], [deg(-90), deg(0), 7000], [deg(200), deg(-45), 5500]], ([a, b, r]) => [polar(C, a / 65536), polar(C, b / 65536), polar(r, a / 65536), polar(r, b / 65536), polar(13500, b / 65536), polar(r - 2700, b / 65536)])
/** the head of a curved arrow: its two barbs along the side the arrow ends on, and its point */
const barbs = (a: number, b: number, along: number) => {
  const radius = (a + D - b) / 2
  const upper = radius + radius * Math.sqrt(1 - (along / D) ** 2) + b - D
  return [upper, upper + D - a, (D + a) / 2]
}
const curvedDefs = (c: number) => [[12960, 19440, c], [14000, 19000, c], [11000, 17500, c], [15000, 19800, c]]
add([102], curvedDefs(14400), ([a, b, c]) => {
  const [p, q, tip] = barbs(a, b, D - c)
  return [[c, p], [c, q], [D, tip]]
})
add([103], curvedDefs(7200), ([a, b, c]) => {
  const [p, q, tip] = barbs(a, b, c)
  return [[c, p], [c, q], [0, tip]]
})
add([104], curvedDefs(7200), ([a, b, c]) => {
  const [p, q, tip] = barbs(a, b, c)
  return [[p, c], [q, c], [tip, 0]]
})
add([105], curvedDefs(14400), ([a, b, c]) => {
  const [p, q, tip] = barbs(a, b, D - c)
  return [[p, c], [q, c], [tip, D]]
})
add([182], [[6500, 8600, 6200], [5000, 9000, 4000], [7000, 9500, 8000], [6000, 8000, 10000]], ([a, b, c]) => {
  const t = ((D - a) * c) / D
  return [[C, 0], [D - a, t], [D, C], [t, D - a], [t, D - b], [b, b], [0, C], [a, t]]
})
// the elliptical ribbons: the ends of the middle band and of a tail, on their ellipses
const onEllipse = (r: number, a: number) => r * Math.sqrt(1 - ((C - a) / D) ** 2)
add([107], [[5400, 5400, 18900], [6000, 4500, 18900], [4000, 6500, 17500], [6500, 3500, 19800]], ([a, b, c]) => {
  const r = ((D - c) * 30573) / 4096
  const y = onEllipse(r, a) + D - r
  return [[a, y], [D - a, y], [0, c + r - (r + c + b - D)]]
})
add([108], [[5400, 16200, 2700], [6000, 17000, 2700], [4000, 15000, 4000], [6500, 18000, 1800]], ([a, b, c]) => {
  const r = (c * 30573) / 4096
  const y = r - onEllipse(r, a)
  return [[a, y], [D - a, y], [0, c + (r + D - c - b) - r]]
})

/** the outline `geomXml` writes, as polylines in a frame `w` × `h` */
function outline(xml: string, w: number, h: number): Pt[][] {
  const el = parseXml(xml.replace(/^<a:(\w+)/, '<a:$1 xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'))
  const parts = xml.startsWith('<a:custGeom') ? geomPaths(geomDef(el), w, h) : shapeParts({ geom: /prst="(\w+)"/.exec(xml)![1], adj: adjValues(el.c[0]) }, w, h)
  const lines: Pt[][] = []
  for (const part of parts) {
    let line: Pt[] = []
    let start: Pt = [0, 0]
    for (const s of parsePath(part.d)) {
      const at = line[line.length - 1] ?? start
      if (s.k === 'M') {
        line = [(start = [s.x, s.y])]
        lines.push(line)
      } else if (s.k === 'L') line.push([s.x, s.y])
      else if (s.k === 'Z') line.push(start)
      else if (s.k === 'C') {
        const c1: Pt = [s.x1, s.y1]
        const c2: Pt = [s.x2, s.y2]
        for (let i = 1; i <= 48; i++) {
          const t = i / 48
          const u = 1 - t
          line.push([0, 1].map((k) => u * u * u * at[k] + 3 * u * u * t * c1[k] + 3 * u * t * t * c2[k] + t * t * t * [s.x, s.y][k]) as Pt)
        }
      }
    }
  }
  return lines
}
function distance(p: Pt, lines: Pt[][]): number {
  let best = Infinity
  for (const line of lines)
    for (let i = 1; i < line.length; i++) {
      const [a, b] = [line[i - 1], line[i]]
      const [dx, dy] = [b[0] - a[0], b[1] - a[1]]
      const t = Math.max(0, Math.min(1, ((p[0] - a[0]) * dx + (p[1] - a[1]) * dy) / (dx * dx + dy * dy || 1)))
      best = Math.min(best, Math.hypot(p[0] - a[0] - t * dx, p[1] - a[1] - t * dy))
    }
  return best
}
const props = (values: (number | undefined)[]) => ({ get: (pid: number) => values[pid - P.adjustValue], complex: () => undefined, num: (_: number, def: number) => def, int: (_: number, def: number) => def }) as unknown as Props

describe('adjusted shapes of binary drawings (#1343)', () => {
  for (const [key, c] of Object.entries(CASES)) {
    const spt = Number(key)
    test(`${spt} ${presetOf(spt)}`, () => {
      const off: string[] = []
      const frames: [number, number][] = c.square ? [[200, 200]] : [[200, 200], [200, 120], [120, 200]]
      for (const [w, h] of frames)
        for (const [n, values] of c.values.entries()) {
          // a length that is a part of the shorter side, as x and as y
          const short = (units: number): Pt => [(units * Math.min(w, h)) / w, (units * Math.min(w, h)) / h]
          // (the first: a file that stores no value)
          const lines = outline(geomXml(spt, props(n ? values : []), w, h, true), w, h)
          for (const [x, y] of c.points(values, { short })) {
            const d = distance([(x / D) * w, (y / D) * h], lines)
            if (!(d <= (c.within ?? 1))) off.push(`${w}×${h} ${values}: (${Math.round(x)}, ${Math.round(y)}) is ${d.toFixed(1)} px off`)
          }
        }
      expect(off.slice(0, 4)).toEqual([])
    })
  }

  test('values no shape has neither throw nor hang', () => {
    for (let spt = 0; spt <= 202; spt++)
      for (const v of [2147483647, -2147483648, 0, 1 << 31]) {
        for (const [w, h] of [[1, 1], [0, 0], [12192000, 1]] as const) {
          const xml = geomXml(spt, props(Array(8).fill(v)), w, h, true) + warpXml(spt, props(Array(8).fill(v)), w, h)
          expect(xml).not.toMatch(/NaN|Infinity|e\+/)
          if (xml.includes('<a:gd ') || xml.startsWith('<a:custGeom')) expect(() => outline(xml.split('<a:prstTxWarp')[0] || '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>', 100, 100)).not.toThrow()
        }
      }
  }, 30000)

  test('every text shape has its warp', () => {
    const warps = Array.from({ length: 40 }, (_, i) => /prst="(\w+)"/.exec(warpXml(136 + i, props([]), 200, 100))![1])
    expect(new Set(warps).size).toBe(40)
    expect(isTextShape(135) || isTextShape(176)).toBe(false)
    expect(warpXml(144, props([]), 200, 100)).toBe('<a:prstTxWarp prst="textArchUp"><a:avLst><a:gd name="adj" fmla="val 10800000"/></a:avLst></a:prstTxWarp>')
    expect(warpXml(172, props([10800]), 200, 100)).toContain('fmla="val 50000"')
  })
})

/** a trapezoid flipped, turned by 30° and with its own slant, as each of the three formats says it */
const FLIPPED = {
  async DOC() {
    const d = new DocBuilder()
    d.p([d.shape({ spt: 8, rect: [1000, 1000, 5000, 3000], flags: 0x40, props: [[0x4, 30 * 65536], [P.adjustValue, 2700]] }), { text: 'x' }])
    return [await docToDocx(Cfb.open(d.build())), 'word/document.xml'] as const
  },
  async RTF() {
    const sp = Object.entries({ shapeType: 8, rotation: 30 * 65536, fFlipH: 1, adjustValue: 2700 }).map(([n, v]) => `{\\sp{\\sn ${n}}{\\sv ${v}}}`).join('')
    const rtf = String.raw`{\rtf1\ansi\pard x{\shp{\*\shpinst\shpleft1000\shptop1000\shpright5000\shpbottom3000\shpbxcolumn\shpbypara\shpwr3` + sp + '}}\\par}'
    return [await rtfToDocx(new TextEncoder().encode(rtf)), 'word/document.xml'] as const
  },
  async PPT() {
    const b = new PptBuilder()
    b.master(defaultMaster())
    b.slide({ shapes: [shape({ spt: 8, at: [576, 576, 2304, 1152], flags: 0x40, props: [[0x4, fixed(30)], [P.adjustValue, 2700]] })] })
    return [await pptToPptx(Cfb.open(b.build())), 'ppt/slides/slide1.xml'] as const
  },
}

describe('a flipped, turned and adjusted shape, from the file (#1343)', () => {
  test.each(Object.keys(FLIPPED) as (keyof typeof FLIPPED)[])('%s', async (format) => {
    const [blob, part] = await FLIPPED[format]()
    const xml = await (await ZipArchive.open(new BlobSource(blob))).text(part)
    // (turned then flipped in the file, flipped then turned in DrawingML: 330° there)
    expect(xml).toContain('<a:xfrm rot="19800000" flipH="1">')
    // (wide at the top: the slant of the file at its foot)
    expect(xml).toContain('<a:pt x="21600" y="0"/></a:lnTo><a:lnTo><a:pt x="18900" y="21600"/></a:lnTo><a:lnTo><a:pt x="2700" y="21600"/>')
    // the text stays between the slanted sides
    expect(xml).toContain('<a:gd name="il" fmla="*/ w 2250 21600"/><a:gd name="it" fmla="*/ h 3600 21600"/><a:gd name="ir" fmla="*/ w 19350 21600"/><a:gd name="ib" fmla="*/ h 18000 21600"/>')
    expect(xml).toContain('<a:rect l="il" t="it" r="ir" b="ib"/>')
  })
})

describe('the text rectangle of a written-out outline', () => {
  const written = [8, 17, 23, 76, 83, 89, 90, 91, 99, 182]

  test.each(written)('shape type %i: its corners are inside the outline', (spt) => {
    const xml = geomXml(spt, props([]), 200, 100, true)
    const n = Object.fromEntries([...xml.matchAll(/name="(i[ltrb])" fmla="\*\/ [wh] (\d+) 21600"/g)].map((m) => [m[1], Number(m[2])]))
    expect(n.il < n.ir && n.it < n.ib).toBe(true)
    const lines = outline(xml, D, D)
    /** by crossings of a ray to the right (a corner on the outline counts: the points are taken a little inward) */
    const inside = (x: number, y: number) => lines.reduce((odd, line) => line.reduce((o, a, i) => {
      const b = line[(i + 1) % line.length]
      return (a[1] > y) !== (b[1] > y) && x < a[0] + ((y - a[1]) / (b[1] - a[1])) * (b[0] - a[0]) ? !o : o
    }, odd), false)
    const corners = [[n.il + 20, n.it + 20], [n.ir - 20, n.it + 20], [n.il + 20, n.ib - 20], [n.ir - 20, n.ib - 20]]
    // (the circular arrow is a part of a ring: its text is in the circle, as the ring's is)
    if (spt === 99) expect(corners.map(([x, y]) => Math.hypot(x - C, y - C) < C)).toEqual(Array(4).fill(true))
    else expect(corners.map(([x, y]) => inside(x, y))).toEqual(Array(4).fill(true))
  })
})
