/**
 * Where content controls around paragraphs begin and end, for edits that would take text over such an edge. As Word
 * does it: text stays in its control and the control stays. See `Paragraph.cc`.
 */
import type { Block, Paragraph } from '../../core/docx/types'

/** paragraphs made in the editor have ids from here on (`DocxEditor.nextPid`) */
const NEW_PID = 1_000_000_000

const ofFile = (b: Block | undefined): b is Paragraph => b?.t === 'p' && b.pid !== undefined && b.pid < NEW_PID

/**
 * The controls around `list[i]`, outermost first. A paragraph made in the editor is written where the one before it
 * stands (the writer's placement, see `settled`), or where the one after it does when it is made from that one.
 */
export function controlsAt(list: readonly Block[], i: number): string[] {
  const p = list[i]
  if (p?.t !== 'p') return []
  let of: Paragraph | undefined = ofFile(p) ? p : undefined
  if (!of) {
    let k = i - 1
    while (k >= 0 && !ofFile(list[k])) k--
    let n = i + 1
    while (n < list.length && !ofFile(list[n])) n++
    const prev = list[k] as Paragraph | undefined
    const next = list[n] as Paragraph | undefined
    of = next && (p.from === next.pid || !prev) ? next : prev
  }
  return of?.cc ? of.cc.split(' ') : []
}

/** the controls of each of two paragraphs that are not around the other */
export function apartOf(a: readonly string[], b: readonly string[]): [string[], string[]] {
  let k = 0
  while (k < a.length && a[k] === b[k]) k++
  return [a.slice(k), b.slice(k)]
}

/** whether `list[k]` is in control `id`, or has paragraphs that are */
function holds(list: readonly Block[], k: number, id: string): boolean {
  const b = list[k]
  if (b?.t === 'p') return controlsAt(list, k).includes(id)
  return b?.t === 'tbl' && b.rows.some((r) => r.cells.some((c) => c.blocks.some((x) => x.t === 'p' && !!x.cc?.split(' ').includes(id))))
}

/** whether `list[i]` is all that control `id` holds (`but`: the paragraph it is being joined with) */
const alone = (list: readonly Block[], i: number, id: string, but: number) => [i - 1, i + 1].every((k) => k === but || !holds(list, k, id))

/** whether, with what is between them gone, no control of `list[i]` or of `list[j]` after it holds another paragraph */
export function onlyEnds(list: readonly Block[], i: number, j: number): boolean {
  const [a, b] = apartOf(controlsAt(list, i), controlsAt(list, j))
  return (!a.length || !holds(list, i - 1, a[0])) && (!b.length || !holds(list, j + 1, b[0]))
}

const isEmpty = (p: Block) => p.t === 'p' && !p.runs.some((r) => r.t !== 'text' || r.text)

/**
 * Whether Delete or Backspace joins `list[i]` with `list[j]` after it. An empty line goes. Over the edge of a control,
 * text is joined only where the control holds that one paragraph: it keeps its control around it. Before a control of
 * several paragraphs nothing happens.
 */
export function mayJoinAt(list: readonly Block[], i: number, j: number): boolean {
  const [a, b] = apartOf(controlsAt(list, i), controlsAt(list, j))
  if (!a.length && !b.length) return true
  const ea = isEmpty(list[i])
  const eb = isEmpty(list[j])
  if (!a.length) return ea || (!eb && alone(list, j, b[0], i))
  if (!b.length) return eb || (!ea && alone(list, i, a[0], j))
  return (ea && !alone(list, i, a[0], j)) || (eb && !alone(list, j, b[0], i))
}

/**
 * Which of two joined paragraphs the result is (whose place it takes): the one that is in fewer controls, so that the
 * text of the other can have its control around it alone; of an empty line and a paragraph, the paragraph's.
 */
export function joinedAs(a: Block, ca: readonly string[], b: Block, cb: readonly string[]): 'a' | 'b' {
  const [x, y] = apartOf(ca, cb)
  if (!x.length && !y.length) return 'a'
  if (x.length && !y.length) return isEmpty(b) ? 'a' : 'b'
  return isEmpty(a) ? 'b' : 'a'
}
