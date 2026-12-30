/**
 * A list copied in PowerPoint (#1267). The HTML here is made after what the issue says of PowerPoint's clipboard (the
 * marker in `mso-special-format`, the level in the class of the `div`): none of it was copied from PowerPoint.
 */
import { describe, expect, test } from 'bun:test'
import { htmlToParas } from '../src/core/html'
import { clipRead } from '../src/react/pptx/clipboard'

const marker = (m: string, kind = 'bullet') => `<span style='font-size:14.0pt'><span style='mso-special-format:${kind};font-family:Arial'>${m}</span></span>`
const themed = "style='font-size:20.0pt;color:black;mso-style-textfill-fill-color:black;mso-style-textfill-fill-themecolor:text1'"
const line = (text: string, m = '•', span = themed) => `<div style='margin-left:.3in;text-indent:-.3in'>${marker(m)}<span ${span}>${text}</span></div>`
const page = (body: string) => `<html><head><meta name=ProgId content=PowerPoint.Slide><style><!--.O {font-size:149%;}--></style></head><body><!--StartFragment-->${body}<!--EndFragment--></body></html>`
/** each level in a `div` of its own around its paragraphs */
const WRAPPED = page(`<div class=O>${line('Budget')}</div><div class=O1>${line('Travel', '–')}</div><div class=O2>${line('Flights')}</div><div class=O>${line('Schedule')}</div>`)
/** the class on the paragraph itself */
const ITSELF = page(['', '1', '2', ''].map((n, i) => `<div class=O${n}>${marker('•')}<span ${themed}>${['Budget', 'Travel', 'Flights', 'Schedule'][i]}</span></div>`).join(''))

const read = (html: string) =>
  htmlToParas(html, false, { tables: true, paste: true })
    .filter((p) => p.runs.length)
    .map((p) => ({ text: p.runs.map((r) => (r.t === 'text' ? r.text : '')).join(''), list: p.list, level: p.level ?? 0 }))
const WANT = [
  { text: 'Budget', list: 'bullet' as const, level: 0 },
  { text: 'Travel', list: 'bullet' as const, level: 1 },
  { text: 'Flights', list: 'bullet' as const, level: 2 },
  { text: 'Schedule', list: 'bullet' as const, level: 0 },
]

describe('a list copied in PowerPoint', () => {
  for (const [name, html] of [['a div for each level', WRAPPED], ['the class on the paragraph', ITSELF]])
    test(`${name}: list items at their levels, the bullet none of the text`, () => {
      expect(read(html)).toEqual(WANT)
      expect(clipRead(html).filter((p) => p.runs.length).map((p) => [p.list, p.lvl])).toEqual(WANT.map((p) => [p.list, p.level]))
    })

  test('numbers are a numbered list, from the number it begins at', () => {
    const items = ['3.', '4.'].map((n) => `<div class=O><span style='mso-special-format:"numbullet\\,1\\.\\,1\\,"'>${n}</span><span>Step</span></div>`)
    const paras = htmlToParas(page(items.join('')), false, { tables: true, paste: true }).filter((p) => p.runs.length)
    expect(paras.map((p) => [p.list, p.start, p.fmt, p.listId === paras[0].listId])).toEqual([['number', 3, 'decimal', true], ['number', undefined, 'decimal', true]])
  })

  test("a theme's text color is not fixed; a color of its own is", () => {
    const color = (span: string) => clipRead(page(`<div class=O>${line('Budget', '•', span)}</div>`))[0].runs[0].set.color
    expect(color(themed)).toBeUndefined()
    // (white on a dark fill stays white: the fill comes along)
    expect(color("style='color:white;mso-style-textfill-fill-themecolor:light1'")).toBeTruthy()
    expect(color("style='color:red'")).toBeTruthy()
    expect(color("style='color:#c00000;mso-style-textfill-fill-themecolor:accent1'")).toBeTruthy()
  })
})
