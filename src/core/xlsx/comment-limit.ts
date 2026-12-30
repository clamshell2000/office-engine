/** The longest text of a comment of a workbook, apart from the reading and writing of comments: a page of a room asks it too. */
import { fileText, guidFrom, type DocComment } from '../comments'
import { COMMENT_TOO_LONG, MAX_COMMENT_TEXT } from './limits'

export const guidRe = /^\{[0-9A-F-]{36}\}$/i

/** the GUID a comment is written with: its own, or one made from it (the same at every save; its replies name it) */
export const guidOf = (id: string) => (guidRe.test(id) ? id : guidFrom('xlsx comment\n' + id))

/** whether `text`, as a file holds it, is longer than Excel reads in a comment */
export const tooLongComment = (text: unknown): boolean => typeof text === 'string' && text.length > MAX_COMMENT_TEXT && fileText(text).length > MAX_COMMENT_TEXT

/** refuses a comment `c` with a longer text than that, unless comment `id` of `list` has it (resolving one is no matter of its length) */
export function refuseLongComment(list: DocComment[], id: string, c: unknown): void {
  const text = c && typeof c === 'object' ? (c as { text?: unknown }).text : undefined
  if (!tooLongComment(text)) return
  if (list.find((x) => x.id === guidOf(id))?.text !== fileText(text as string)) throw new Error(COMMENT_TOO_LONG)
}
