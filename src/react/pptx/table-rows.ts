/** The rows of a slide's table as the browser has laid them out. */
import { rowHeights } from '../../core/pptx/table-rows'
import type { TCell } from '../../core/pptx/types'
import { winOf } from '../common/dom'

type Rows = readonly { h: number; cells: readonly TCell[] }[]

/** the text of each cell of `table` that is merged over rows, with the row and column it is in (vertical text takes the height there is) */
export function mergedTexts(table: HTMLTableElement, rows: Rows): { ri: number; ci: number; text: HTMLElement }[] {
  return rows.flatMap((r, ri) => {
    let td = 0
    return r.cells.flatMap((c, ci) => {
      const text = c.hidden ? undefined : table.rows[ri]?.cells[td++]?.querySelector<HTMLElement>(':scope > .de-txt')
      return text && c.rowSpan > 1 && !text.style.writingMode ? [{ ri, ci, text }] : []
    })
  })
}

/** the height of `el` before anything around it scales or turns it; NaN where it is not shown */
const heightOf = (el: Element) => parseFloat(winOf(el).getComputedStyle(el).height)

/** how high each row of `table` is drawn, px of the slide; undefined where it is not shown */
export function drawnRows(table: HTMLTableElement): number[] | undefined {
  const out = Array.from(table.rows, heightOf)
  return out.every(Number.isFinite) ? out : undefined
}

/**
 * Gives the rows of `table` the heights they have in PowerPoint (`h` of each row: the least it may be), and returns
 * them. The browser has made each as high as the cells that are its own; the merged ones are measured.
 */
export function settleRows(table: HTMLTableElement, rows: Rows): number[] | undefined {
  const put = (hs: readonly number[]) => hs.forEach((h, i) => table.rows[i] && (table.rows[i].style.height = `${h}px`))
  put(rows.map((r) => r.h))
  const merged = mergedTexts(table, rows)
  if (!merged.length) return drawnRows(table)
  table.classList.add('de-measured')
  const own = drawnRows(table)
  const needs = new Map(merged.map(({ ri, ci, text }) => [rows[ri].cells[ci], heightOf(text)]))
  table.classList.remove('de-measured')
  // (seen again when it is shown)
  if (!own || ![...needs.values()].every(Number.isFinite)) return undefined
  const out = rowHeights(rows.map((r, i) => ({ h: own[i], cells: r.cells })), (ri, ci) => needs.get(rows[ri].cells[ci]) ?? 0)
  put(out)
  return out
}
