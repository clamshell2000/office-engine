/**
 * What the web page does in place of the pages' layout: it reflows, so nothing in it is placed for one width. Indents,
 * floats, pictures and drawings are said in CSS that holds at every width, without a script. (See `flow-doc.tsx`.)
 */
import type { CSSProperties, ReactNode } from 'react'
import { levelOf } from '../../core/docx/layout/place'
import type { Float, PageSetup } from '../../core/docx/types'

const PX = 96 / 72
const n2 = (v: number) => +v.toFixed(2)

/** where the flowing text of a render context stands */
export interface Flow {
  /** how wide its column is (px) on the document's paper */
  width: number
  /** the paper of its section */
  page: PageSetup
  /** in a header or footer: nothing is placed by the page */
  hf?: boolean
  /** in a table cell, whose table is in a box that cuts what stands out of it */
  cell?: boolean
}

/** the least width a text is given beside a float or an indent: less, and the float takes a line of its own */
const LEAST = '12em'

/** an indent (pt) as far as there is room: `both`: the other side has one too */
export const indentCss = (v: number, both: boolean): string => `min(${n2(v)}pt, max(${both ? `20%, calc(50% - 6em)` : `40%, calc(100% - ${LEAST})`}))`

/**
 * A negative indent (pt, below zero): out into the margin of its side, no further than there is one (`pad`: the padding
 * it may also go back over, or, below zero, what has been taken of the margin already)
 */
export const outdentCss = (v: number, pad = '0px', right = false): string => `max(${n2(v)}pt, calc(-1 * ${pad} - var(${right ? '--de-side-right' : '--de-side'}, 0px)))`

/**
 * A drawing of a fixed size that is made smaller, with its proportions, where its line is narrower. (The scale is the
 * container's width over the drawing's: `tan(atan2())` is how CSS divides two lengths.)
 */
export function Fit({ w, h, children, className, attrs, style }: { w: number; h: number; children: ReactNode; className?: string; attrs?: Record<string, unknown>; style?: CSSProperties }) {
  return (
    <span {...attrs} className={className ? `de-flow-fit ${className}` : 'de-flow-fit'} style={{ ...style, width: '100%', maxWidth: `${n2(w)}px`, aspectRatio: `${n2(w)} / ${n2(Math.max(h, 1))}` }}>
      <span style={{ width: `${n2(w)}px`, height: `${n2(h)}px`, transform: `scale(tan(atan2(100cqw, ${n2(w)}px)))` }}>{children}</span>
    </span>
  )
}

/** a bitmap that shrinks with its line, keeping the proportions it is drawn in */
export const pictureCss = (w: number, h: number): CSSProperties => ({ width: '100%', maxWidth: `${w}pt`, height: 'auto', aspectRatio: `${n2(w)} / ${n2(h) || 1}`, verticalAlign: 'bottom', display: 'inline-block' })

/** how far (px) from the left of its column a float of `w` px starts, as far as the column and the paper say it */
function across(fl: Float, w: number, f: Flow): number {
  const { page } = f
  const [ml, mr, W] = [page.ml * PX, page.mr * PX, page.w * PX]
  const frames: Record<string, [number, number]> = { page: [-ml, W], leftMargin: [-ml, ml], insideMargin: [-ml, ml], rightMargin: [W - ml - mr, mr], outsideMargin: [W - ml - mr, mr] }
  const [at, size] = frames[fl.hRel] ?? [0, f.width]
  const a = fl.hAlign
  const x = a === 'center' ? at + (size - w) / 2 : a === 'right' || a === 'outside' ? at + size - w : a ? at : at + (fl.xPct === undefined ? fl.x * PX : fl.xPct * size)
  return Math.max(0, Math.min(x, f.width - w))
}

/** how far (px) below the top of its paragraph a float starts; 0 where the file places it by the page */
const down = (fl: Float): number => (['paragraph', 'line', 'text'].includes(fl.vRel) && !fl.vAlign ? Math.max(0, fl.y * PX) : 0)

/** a float wider than this share of the paper's height, behind a header, is the paper's: a watermark, a letterhead */
const paperOnly = (fl: Float, h: number, f: Flow) => !!f.hf && !!fl.behind && h > (f.page.h * PX) / 2

/**
 * A floating object of `w` × `h` px: a CSS float at its side with the text going round it; between the lines where no
 * text is beside it; over or behind its paragraph where the file has it there. Where a float leaves no room for text
 * beside it, it takes a line of its own.
 */
export function FlowFloat({ fl, w, h, f, children, className, attrs, sz }: { fl: Float; w: number; h: number; f: Flow; children: ReactNode; className?: string; attrs?: Record<string, unknown>; sz?: number }) {
  if (paperOnly(fl, h, f)) return null
  const [t, r, b, l] = fl.dist.map((d) => n2(d * PX))
  const x = n2(across(fl, w, f))
  const wide = n2(w)
  const font = sz ? `${sz}pt` : undefined
  const cls = (more: string) => `de-flow-float ${more}${className ? ` ${className}` : ''}`
  if (fl.wrap === 'none' && !f.hf && !f.cell)
    return (
      <span {...attrs} className={cls(fl.behind ? 'de-flow-behind' : 'de-flow-over')} style={{ zIndex: levelOf(fl), left: `min(${x}px, max(0px, calc(100% - ${wide}px)))`, top: `${n2(down(fl))}px`, width: `min(${wide}px, 100%)`, fontSize: font }}>
        {children}
      </span>
    )
  // (text on one side only says where the float is; else its place does)
  const side = fl.side === 'left' ? 'right' : fl.side === 'right' ? 'left' : x + w / 2 > f.width / 2 ? 'right' : 'left'
  if (fl.wrap === 'topAndBottom' || fl.wrap === 'none')
    return (
      <span {...attrs} className={cls('de-flow-block')} style={{ width: `min(${wide}px, 100%)`, marginLeft: `min(${x}px, max(0px, calc(100% - ${wide}px)))`, marginTop: `${n2(t + down(fl))}px`, marginBottom: `${b}px`, fontSize: font }}>
        {children}
      </span>
    )
  const off = side === 'left' ? x : n2(Math.max(0, f.width - x - w))
  const inner = side === 'left' ? r : l
  const y = down(fl)
  return (
    <>
      {/* (the text above it goes over its whole width: a float of no width holds it down) */}
      {y > 2 && <span className="de-flow-strut" aria-hidden style={{ float: side, clear: side, height: `${n2(y)}px` }} />}
      <span
        {...attrs}
        className={cls('de-flow-side')}
        style={{
          float: side,
          clear: side,
          // (all of the line where less than `LEAST` is left beside it: a length that is either far below or far above 100%.
          // Its offset is not counted: the margin below gives way first)
          width: `max(min(${wide}px, 100%), min(100%, calc((${n2(w + inner)}px + ${LEAST} - 100%) * 999)))`,
          marginTop: `${t}px`,
          marginBottom: `${b}px`,
          [side === 'left' ? 'marginLeft' : 'marginRight']: `min(${off}px, max(0px, calc(100% - ${n2(w + inner)}px - ${LEAST})))`,
          [side === 'left' ? 'marginRight' : 'marginLeft']: `min(${inner}px, max(0px, calc((100% - ${n2(w + inner)}px - ${LEAST}) * 999)))`,
          fontSize: font,
        }}
      >
        {children}
      </span>
    </>
  )
}
