/** The colors of HTML files and mail messages: names, the other ways CSS writes a color, `<mark>`, and what a save makes of them (#1364). */
import { describe, expect, test } from 'bun:test'
import { hex } from '../src/core/html'
import { saveHtml } from '../src/core/htmlcheck'
import { Engine } from '../src/core/worker/engine'
import { docxBodyHtml, docxToHtml } from '../src/react/file/text'

async function blocksOf(text: string, name = 'a.html'): Promise<any[]> {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(new TextEncoder().encode(text), { name })
  await engine.call('docx.start', [])
  return events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
}
const mail = (body: string) => `Subject: s\nFrom: a@example.com\nMIME-Version: 1.0\nContent-Type: text/html; charset=utf-8\n\n<html><body>${body}</body></html>\n`
type Seen = [text: string, color: string, back: string]
/** the runs of a document, side by side ones that look the same as one, and the fill of the cells they are in */
function seen(blocks: any[], fill = ''): Seen[] {
  const out: Seen[] = []
  for (const b of blocks) {
    if (b.t === 'tbl') for (const r of b.rows) for (const c of r.cells) out.push(...seen(c.blocks, c.shd ?? ''))
    else {
      const at = out.length
      for (const r of b.runs) {
        const look: Seen = [r.text ?? '', r.s.color ?? '', r.s.hl ?? r.s.shd ?? fill]
        const last = out.length > at ? out[out.length - 1] : undefined
        if (last && last[1] === look[1] && last[2] === look[2]) last[0] += look[0]
        else out.push(look)
      }
    }
  }
  return out
}
const html = async (src: string) => seen(await blocksOf(src))
/** a message's body, without the subject and the table above it */
const body = async (src: string) => seen((await blocksOf(mail(src), 'a.eml')).filter((b, i) => i > 1 || (i && b.t !== 'tbl')))
async function saved(src: string, change: (blocks: any[]) => void): Promise<string> {
  const blocks = await blocksOf(src)
  change(blocks)
  const { text, lost } = await saveHtml(src, blocks, (t) => docxBodyHtml([t]), new Map(), blocksOf)
  expect(lost).toEqual([])
  return text
}

const RED = '#ff0000'
const YELLOW = '#ffff00'

describe('colors by name', () => {
  test('the file of the report, as a page and as a message', async () => {
    const page =
      '<p>Due <span style="color:red">today</span>, <span style="color:#ff0000">today</span></p>\n' +
      '<p>Paid <span style="background-color:yellow">by May</span>, <span style="background-color:#ffff00">by May</span>, <mark>by May</mark></p>\n' +
      '<p><font color="red">Late</font></p>'
    const want: Seen[] = [
      ['Due ', '', ''], ['today', RED, ''], [', ', '', ''], ['today', RED, ''],
      ['Paid ', '', ''], ['by May', '', YELLOW], [', ', '', ''], ['by May', '', YELLOW], [', ', '', ''], ['by May', '', YELLOW],
      ['Late', RED, ''],
    ]
    expect(await html(page)).toEqual(want)
    expect(await body(page)).toEqual(want)
  })

  test('in any letter case, in `background`, in the attributes of old pages', async () => {
    expect(await html('<p style="COLOR: Red !important">a</p><p style="background: url(\'red blue.png\') no-repeat Yellow">b</p><p><font color=RED>c</font><font color="ff0000">d</font></p>')).toEqual([['a', RED, ''], ['b', '', YELLOW], ['cd', RED, '']])
    // (a word in an address, in a name of the page's own or of a function is no color)
    expect(await html('<p style="background:url(red.png)">a</p><p style="background:var(--red)">b</p><p style="background:red()">c</p><p style="background:none">d</p>')).toEqual(['a', 'b', 'c', 'd'].map((t) => [t, '', '']))
    expect(await html('<table><tr bgcolor=yellow><td>a</td><td bgcolor="Red">b</td><td style="background:lime">c</td></tr></table>')).toEqual([['a', '', YELLOW], ['b', '', RED], ['c', '', '#00ff00']])
  })

  test('what is no color, or none of its own, leaves the text as it is', async () => {
    for (const no of ['inherit', 'currentColor', 'transparent', 'initial', 'reddish', 'constructor', 'windowtext', 'var(--red)', 'rgb(0 0 0 / 5%)', '#00000008', 'hsl(0,0%)'])
      expect([no, await html(`<p style="color:blue">a<span style="color:${no};background:${no}">b</span></p>`)]).toEqual([no, [['ab', '#0000ff', '']]])
  })

  test('a background that is none of the colors a document highlights with is still in the file after a save', async () => {
    for (const back of ['moccasin', '#ffe4b5']) {
      const src = `<p>a <span style="background-color:${back}">b c</span></p>\n`
      expect(await html(src)).toEqual([['a ', '', ''], ['b c', '', '#ffe4b5']])
      expect(await saved(src, () => {})).toBe(src)
      expect(await saved(src, (bs) => void (bs[0].runs[1].text = 'b, c'))).toBe(src.replace('b c', 'b, c'))
    }
  })

  test('the ways CSS writes one color', () => {
    const same: Record<string, string[]> = {
      [RED]: ['red', ' RED ', '#f00', '#F00F', '#ff0000ff', 'rgb(255,0,0)', 'rgb(255 0 0)', 'rgb(100%, 0%, 0%)', 'rgb(255 0 0 / 1)', 'rgba(255,0,0,100%)', 'rgb(300,-20,0)', 'hsl(0,100%,50%)', 'hsl(360deg 100% 50%)', 'hsla(-360, 100%, 50%, 1)'],
      '#008000': ['green', 'hsl(120, 100%, 25.1%)'],
      '#663399': ['rebeccapurple', 'RGB(40% 20% 60%)'],
      // (a number too large had more than two digits)
      '#ffffff': ['white', 'rgb(256,256,999)'],
    }
    for (const [is, all] of Object.entries(same)) for (const css of all) expect([css, hex(css)]).toEqual([css, is])
    for (const css of ['', '#ff', '#ff00000', 'rgb(1,2)', 'rgb(a,b,c)', 'rgb(1,2,3,4,5)', 'hsl(50%,1,1)', 'rgba(1,2,3,0)', 'url(red)', 'red blue', '__proto__']) expect([css, hex(css)]).toEqual([css, undefined])
  })
})

describe('light text on a dark ground', () => {
  test('is on that ground also where an attribute gives it, and a white cell in it is white', async () => {
    const page = (white: string) => `<table bgcolor="navy"><tr><td><font color="${white}">a</font></td><td bgcolor="green"><font color="${white}">b</font></td></tr></table>`
    for (const white of ['white', '#ffffff']) expect(await html(page(white))).toEqual([['a', '#ffffff', '#000080'], ['b', '#ffffff', '#008000']])
    expect(await html('<body bgcolor=black><p><font color=white>a</font> b</p></body>')).toEqual([['a', '#ffffff', '#000000'], [' b', '', '']])
    expect(await html('<table style="background:navy;color:white"><tr><td>a</td><td style="background:white;color:black">b</td></tr></table>')).toEqual([['a', '#ffffff', '#000080'], ['b', '#000000', '#ffffff']])
    expect(await html('<p style="background:navy;color:white">a<span style="background:white;color:navy">b</span></p>')).toEqual([['a', '#ffffff', '#000080'], ['b', '#000080', '#ffffff']])
    // what is typed there gets no color of its own in the file
    for (const src of ['<table bgcolor="navy"><tr><td><font color="white">Edit me</font></td></tr></table>', '<table bgcolor=navy><tr><td bgcolor=green><font color=white>Edit me</font></td></tr></table>'])
      expect(await saved(src, (bs) => void (bs[0].rows[0].cells[0].blocks[0].runs[0].text += ', please'))).toBe(src.replace('me', 'me, please'))
  })

  test('has it in the web page a message is downloaded as, where white text is not read without', async () => {
    const page = docxToHtml(await blocksOf(mail('<p style="background:teal;color:white">line</p><table><tr><td style="background:navy;color:white">cell</td><td>plain</td></tr></table>'), 'a.eml'))
    expect(page).toMatch(/background:#008080[^>]*>(?:<[^>]+>)*line/)
    expect(page).toMatch(/<td[^>]*background:#000080[^>]*>(?:<[^>]+>)*cell/)
    expect(page).toContain('<td>plain')
  })

  test('a link and code on it can be read in that page; on a light one, and without one, they are as they were', async () => {
    const page = async (body: string) => docxToHtml(await blocksOf(mail(body), 'a.eml'))
    const rules = (h: string) => h.slice(h.indexOf('<style>'), h.indexOf('</style>'))
    const plain = rules(await page('<p>see <a href="https://e.org/">this</a>, run <code>ls</code></p>'))
    const text = 'see <a href="https://e.org/">this</a>, run <code>ls</code>'
    const cell = (css: string) => page(`<table><tr><td style="${css}">${text}</td></tr></table>`)
    const over = (fill: string) => `${plain}:is([style*="background:${fill};color"]) a{color:inherit}[style*=";color:#ffffff"] :is(code,pre){color:#222}`
    expect(rules(await cell('background:navy'))).toBe(over('#000080'))
    // (black is the text on this green, and a link's blue is not read on it either)
    expect(rules(await cell('background:#1b6e4f'))).toBe(over('#1b6e4f'))
    for (const light of ['background:yellow', 'background:#eee']) expect(rules(await cell(light))).toBe(plain)
    expect(rules(await page(`<p style="background:yellow">${text}</p>`))).toBe(plain)
    // light text of its own in a paragraph: a link has its fill around it, and code its box without the light color
    const own = await page('<p style="background:navy;color:white">run <a href="https://e.org/" style="color:white">this</a> <code>ls</code></p>')
    expect(own).toMatch(/<span style="background:#000080;color:#ffffff"><a href/)
    expect(own).not.toMatch(/color:#ffffff[^>]*><code>/)
  })
})

describe('<mark>', () => {
  test('is black on yellow, or what its own style says', async () => {
    expect(await html('<p>a<mark>b</mark></p><p style="color:white;background:navy">c<mark>d</mark></p>')).toEqual([['a', '', ''], ['b', '', YELLOW], ['c', '#ffffff', '#000080'], ['d', '#000000', YELLOW]])
    // (as WordPress writes colored text)
    expect(await html('<p>a<mark style="background-color:rgba(0, 0, 0, 0);color:red">b</mark><mark style="background:none">c</mark><mark style="background:lime">d</mark><mark style="background:white">e</mark></p>')).toEqual([
      ['a', '', ''], ['b', RED, ''], ['c', '', ''], ['d', '', '#00ff00'], ['e', '', ''],
    ])
  })

  test('text typed in it stays in it; the highlight taken away takes it away, a class or not', async () => {
    const src = '<p>one <mark class="m">two three</mark> four <mark>five</mark></p>\n'
    expect(await saved(src, (bs) => void (bs[0].runs[1].text = 'two or three'))).toBe(src.replace('two', 'two or'))
    const bare = (r: any) => ({ ...r, s: { ...r.s, hl: undefined }, d: undefined })
    expect(await saved(src, (bs) => void (bs[0].runs = bs[0].runs.map((r: any) => (r.text === 'five' ? bare(r) : r))))).toBe(src.replace('<mark>five</mark>', 'five'))
    const half = await saved(src, (bs) => {
      const [a, b, ...rest] = bs[0].runs
      bs[0].runs = [a, { ...b, text: 'two ' }, bare({ ...b, text: 'three' }), ...rest]
    })
    expect(half).toBe(src.replace('two three</mark>', 'two </mark>three'))
    // another color than its own is written in it
    expect(await html(await saved(src, (bs) => void (bs[0].runs[1].s = { ...bs[0].runs[1].s, hl: '#00ff00' })))).toEqual([['one ', '', ''], ['two three', '', '#00ff00'], [' four ', '', ''], ['five', '', YELLOW]])
  })
})

test('random pages: a name is what its code is, a save without an edit is the file, and one with an edit shows what the document did', async () => {
  let state = 1364
  // (mulberry32)
  const random = () => {
    state = (state + 0x6d2b79f5) | 0
    let t = Math.imul(state ^ (state >>> 15), 1 | state)
    t = (t + Math.imul(t ^ (t >>> 7), 61 | t)) ^ t
    return ((t ^ (t >>> 14)) >>> 0) / 4_294_967_296
  }
  const pick = <T>(xs: T[]) => xs[Math.floor(random() * xs.length)]
  const CODE: Record<string, string> = { red: RED, Yellow: YELLOW, navy: '#000080', WHITE: '#ffffff', black: '#000000', silver: '#c0c0c0', tomato: '#ff6347' }
  const names = Object.keys(CODE)
  let n = 0
  const style = () => {
    const out = [...(random() < 0.5 ? [`color:~${pick(names)}~`] : []), ...(random() < 0.4 ? [`${pick(['background', 'background-color'])}:~${pick(names)}~`] : [])]
    return out.length ? ` style="${out.join(';')}"` : ''
  }
  const inline = (deep = 0): string =>
    Array.from({ length: 1 + Math.floor(random() * 3) }, () => {
      const text = `w${n++}${pick(['', ' ', ' x'])}`
      if (deep > 2 || random() < 0.4) return text
      return pick([() => `<span${style()}>${inline(deep + 1)}</span>`, () => `<mark${pick(['', '', ' class=k', style()])}>${inline(deep + 1)}</mark>`, () => `<font color="~${pick(names)}~">${inline(deep + 1)}</font>`, () => `<b${style()}>${inline(deep + 1)}</b>`])()
    }).join('')
  const fill = () => (random() < 0.3 ? ` bgcolor="~${pick(names)}~"` : '') + (random() < 0.3 ? style() : '')
  // (a row without a look of its own: that is #1362)
  const block = () => pick([() => `<p${style()}>${inline()}</p>`, () => `<div${style()}><p>${inline()}</p></div>`, () => `<ul><li${style()}>${inline()}</li></ul>`, () => `<table${fill()}><tr><td${fill()}>${inline()}</td><td>${inline()}</td></tr></table>`])()
  const paragraphs = (bs: any[]): any[] => bs.flatMap((b) => (b.t === 'tbl' ? b.rows.flatMap((r: any) => r.cells.flatMap((c: any) => paragraphs(c.blocks))) : [b]))
  const files = new Set<string>()
  for (let k = 0; k < 120; k++) {
    const made = `<body${pick(['', '', ' bgcolor="~black~"', style()])}>\n${Array.from({ length: 1 + Math.floor(random() * 3) }, block).join('\n')}\n</body>\n`
    const src = made.replace(/~(\w+)~/g, '$1')
    files.add(src)
    const now = await html(src)
    expect(now).toEqual(await html(made.replace(/~(\w+)~/g, (_, name: string) => CODE[name])))
    expect(await body(made.replace(/~(\w+)~/g, '$1'))).toEqual(await body(made.replace(/~(\w+)~/g, (_, name: string) => CODE[name])))
    expect(await saved(src, () => {})).toBe(src)
    let edited: Seen[] = []
    const text = await saved(src, (bs) => {
      const r = pick(pick(paragraphs(bs).filter((p) => p.runs.length)).runs as any[])
      r.text = r.text.slice(0, 2) + 'Z' + r.text.slice(2)
      edited = seen(bs)
    })
    expect([src, await html(text)]).toEqual([src, edited])
    // (nothing but the letter was put in: it has the look of the text around it)
    expect(text.replace('Z', '')).toBe(src)
  }
  expect(files.size).toBe(120)
}, 60_000)
