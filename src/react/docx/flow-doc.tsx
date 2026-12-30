/**
 * The web page of a Word document: one continuous document with the document's look, which reflows. The blocks are
 * drawn as the pages draw them (`render.tsx`), but not on pages: each section is as wide as the text of its paper, with
 * its margins as far as there is room, and nothing is cut where a sheet ended.
 */
import type { CSSProperties, ReactNode } from 'react'
import { cssColor } from '../../core/color'
import { columnsIn, sidesOf } from '../../core/docx/sections'
import { gone } from '../../core/docx/hidden'
import { beside } from '../../core/docx/spacing'
import { listPlaces } from '../../core/docx/structure'
import type { Block, DocxMeta, PageSetup } from '../../core/docx/types'
import { pageHF, pagesOf, type PageSlice, type ViewPage, type ViewSection } from './paginate'
import { BlockView, frameOf, placeOf, spaceAround, type RenderCtx } from './render'

const PX = 96 / 72
const n2 = (v: number) => +v.toFixed(2)

interface FlowDocument {
  blocks: Block[]
  meta: DocxMeta | null
  secs: ViewSection[]
  pages: PageSlice[]
  /** the number and kind of each page */
  numbered: ViewPage[]
  /** the context of page `i`, for what its fields show */
  ctxOf: (i: number) => RenderCtx
  /** a header or footer with its fields as page `i` has them */
  partOf: (part: Block[], i: number) => Block[]
  docStyle: CSSProperties
}

/** the sections one after another that stand alike are one stretch of text (a continuous break between them) */
interface Stretch {
  from: number
  to: number
  page: PageSetup
  sec: ViewSection
}

function stretches(blocks: Block[], secs: ViewSection[]): Stretch[] {
  const out: Stretch[] = []
  let from = 0
  for (const sec of secs) {
    const to = Math.min(sec.end, blocks.length)
    const page = sidesOf(sec.page)
    const last = out[out.length - 1]
    if (last && sec.kind === 'continuous' && shape(last.page) === shape(page)) last.to = to
    else out.push({ from, to, page, sec })
    from = to + 1
  }
  return out
}

const shape = (p: PageSetup) => JSON.stringify([p.w, p.h, p.ml, p.mr, p.cols ?? 1, p.colGap, p.colOwn, p.colSep])

/** the margins at the sides of a text `text` px wide: the paper's, as far as there is room, and never none */
const sides = (page: PageSetup, text: number) => ({
  '--de-side': `clamp(12px, calc((100vw - ${n2(text)}px) / 2), ${n2(Math.max(12, page.ml * PX))}px)`,
  paddingLeft: 'var(--de-side)',
  '--de-side-right': `clamp(12px, calc((100vw - ${n2(text)}px) / 2), ${n2(Math.max(12, page.mr * PX))}px)`,
  paddingRight: 'var(--de-side-right)',
  maxWidth: `${n2(text + Math.max(12, page.ml * PX) + Math.max(12, page.mr * PX))}px`,
}) as CSSProperties

/** the flowing text, and the CSS of its paper (`@page`) */
export function flowDocument({ blocks, meta, secs, pages, numbered, ctxOf, partOf, docStyle }: FlowDocument): { node: ReactNode; css: string; width: number; size: string; margin: string; last: CSSProperties } {
  const all = stretches(blocks, secs)
  const places = listPlaces(blocks)
  const papers = new Map<string, string>()
  // (a file may hold no number there: one invalid margin would drop them all)
  const margins = (p: PageSetup) => [p.mt, p.mr, p.mb, p.ml].map((v) => `${Number.isFinite(v) ? n2(Math.max(0, v)) : 0}pt`).join(' ')
  let widest = 0
  let lastSides: CSSProperties = {}
  const shown = (part: Block[], ctx: RenderCtx) => part.map((b, i) => <BlockView key={i} block={b} ctx={ctx} {...spaceAround(b, beside(part, i, -1), beside(part, i, 1), ctx.addSpace)} frame={frameOf(part, i)} />)
  /** the header (`foot`: the footer) of the first page */
  const edge = (foot: boolean, page: PageSetup, width: number) => {
    if (!numbered.length) return null
    const hf = pageHF(meta ?? undefined, { hfKind: numbered[0].hfKind, refs: secs[numbered[0].sec].hf })
    const part = foot ? hf.footer : hf.header
    if (!part) return null
    const ctx: RenderCtx = { ...ctxOf(0), edge: true, flow: { width, page, hf: true } }
    return <div className={foot ? 'de-flow-footer' : 'de-flow-header'}>{shown(partOf(part, 0), ctx)}</div>
  }
  const node = all.map(({ from, to, page, sec }, s) => {
    const text = (page.w - page.ml - page.mr) * PX
    widest = Math.max(widest, page.w * PX)
    const cols = columnsIn(page)
    const width = cols.length > 1 ? Math.min(...cols.map((c) => c.w)) * PX : text
    const key = `${n2(page.w)}pt ${n2(page.h)}pt;margin:${margins(page)}`
    let paper = papers.get(key)
    if (!paper) papers.set(key, (paper = `de-paper-${papers.size}`))
    const flows = new Map<number, RenderCtx>()
    const ctxFor = (i: number) => {
      const at = Math.max(0, pagesOf(pages, i)[0])
      let ctx = flows.get(at)
      if (!ctx) flows.set(at, (ctx = { ...ctxOf(at), flow: { width, page } }))
      return ctx
    }
    const items: ReactNode[] = []
    for (let i = from; i < to; i++) {
      const b = blocks[i]
      if (b.t === 'sect') continue
      const ctx = ctxFor(i)
      items.push(<BlockView key={i} block={b} ctx={ctx} {...spaceAround(b, beside(blocks, i, -1), beside(blocks, i, 1), ctx.addSpace)} gone={gone(blocks, i)} frame={frameOf(blocks, i)} place={placeOf(places, b)} />)
    }
    const around = sides(page, text)
    lastSides = { ...around, page: paper }
    const gap = cols.length > 1 ? cols[1].x - cols[0].x - cols[0].w : 0
    const top = s === 0 ? `min(${n2(page.mt)}pt, 6vw)` : undefined
    const bottom = s === all.length - 1 ? `min(${n2(page.mb)}pt, 6vw)` : undefined
    return (
      <div key={s} className="de-flow-section de-doc" style={{ ...docStyle, ...around, page: paper, paddingTop: top, paddingBottom: bottom, breakBefore: s && sec.breaks ? 'page' : undefined }}>
        {s === 0 && edge(false, page, text)}
        {cols.length > 1 ? (
          <div className="de-flow-cols" style={{ columnCount: cols.length, columnGap: `${n2(gap)}pt`, ...(page.colSep ? { columnRule: '0.5pt solid currentColor' } : {}) }}>
            {items}
          </div>
        ) : (
          items
        )}
        {s === all.length - 1 && edge(true, page, text)}
      </div>
    )
  })
  const back = cssColor(meta?.back) ?? '#fff'
  const css = [
    `html, body { background: ${back}; }`,
    ...[...papers].map(([paper, name]) => `@page ${name} { size: ${paper}; }`),
    // (on a phone columns are one)
    `@media screen and (max-width: 520px) { .de-flow .de-flow-cols { column-count: 1 !important; } }`,
    // (a picture or shape over the text stands over it only where the page is about as wide as the paper)
    `@media screen and (max-width: ${n2(widest * 0.85)}px) { .de-flow .de-flow-over { position: static; display: flex; margin: 4px auto; } }`,
  ].join('\n')
  const first = all[0].page
  return { node, css, width: widest, size: `${n2(first.w)}pt ${n2(first.h)}pt`, margin: margins(first), last: lastSides }
}
