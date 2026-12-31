import type { Block, Paragraph } from '../docx/types'

/** no text, picture or formula stands in the paragraph */
export const saysNothing = (p: Paragraph): boolean => !p.runs.some((r) => r.tc?.k !== 'del' && (r.t !== 'text' || (!r.s.vanish && !!r.text.trim())))

/** the paragraph is a rule, or text with one under it (under an item of a list a file has none) */
const ruled = (b: Block | undefined): b is Paragraph => b?.t === 'p' && !!b.ps.bBottom && (!b.lst || b.ps.outline !== undefined || saysNothing(b))

/**
 * The numbers of a paragraph of the page as the file has it: that of its text, where it has any, and that of the rule,
 * where it is one or has one under it
 */
export type RuleNumbers = (p: Paragraph, text: boolean, rule: boolean) => [text: number | undefined, rule: number | undefined]

/**
 * The blocks of a page as a file has them, each rule a paragraph of its own. On the page it is a paragraph with a line
 * under it: one that has text (typed on the rule, or joined to it) is the text and the rule, or the text alone where
 * another with a line follows, for the page draws one line under the two. `next`: what follows the blocks. `numbers`:
 * without it the text keeps its number, and the rule under it has none.
 */
export function rulesApart(blocks: Block[], next?: Block, numbers: RuleNumbers = (p, text) => [p.pid, text ? undefined : p.pid]): Block[] {
  let changed = false
  const out = blocks.flatMap((b, i): Block[] => {
    if (b.t === 'tbl') {
      let own = false
      const rows = b.rows.map((r) => ({
        ...r,
        cells: r.cells.map((c) => {
          const inside = rulesApart(c.blocks, undefined, numbers)
          if (inside === c.blocks) return c
          own = true
          return { ...c, blocks: inside }
        }),
      }))
      if (own) changed = true
      return [own ? { ...b, rows } : b]
    }
    if (b.t !== 'p') return [b]
    const line = ruled(b)
    const text = !line || !saysNothing(b)
    const rule = line && !(text && ruled(blocks[i + 1] ?? next))
    const [own, its] = numbers(b, text, rule)
    const pid = text ? own : its
    if (!(line && text)) {
      if (pid === b.pid) return [b]
      changed = true
      return [{ ...b, pid, from: undefined }]
    }
    changed = true
    const said: Paragraph = { ...b, pid, ps: { ...b.ps, bBottom: undefined } }
    return rule ? [said, { t: 'p', pid: its, ps: { bBottom: b.ps.bBottom }, runs: [] }] : [said]
  })
  return changed ? out : blocks
}
