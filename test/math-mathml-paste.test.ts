/**
 * MathML from a web page is a formula, with or without its TeX (Chrome leaves the annotation out of what it copies), and
 * what the page writes again for the eye is not text beside it.
 */
import { afterEach, describe, expect, test } from 'bun:test'
import { htmlToParas, htmlToSheets, parseHtml, type LElement, type LNode } from '../src/core/html'
import { saveHtml } from '../src/core/htmlcheck'
import { saveMarkdown } from '../src/core/markdown/save'
import { Engine } from '../src/core/worker/engine'
import { clipRead } from '../src/react/pptx/clipboard'
import { docxBodyHtml } from '../src/react/file/text'
import { mathmlTex } from '../src/core/math/mathml-tex'
import { texMathml } from '../src/core/math/tex'
import { bareDocx, para } from './docx-builder'
import { bodyOf, closeAll, load } from './docx-copies'

afterEach(closeAll)

const read = (html: string) => htmlToParas(html, false, { tables: true, paste: true }).map((p) => p.runs.map((r) => (r.t === 'ref' && r.math ? `${r.math.delim}${r.math.tex}${r.math.delim}` : r.t === 'text' ? r.text : `<${r.t}>`)).join(''))
const mathIn = (n: LNode): LElement | undefined => (n.nodeType !== 1 ? undefined : (n as LElement).tagName.toUpperCase() === 'MATH' ? (n as LElement) : (n as LElement).childNodes.map(mathIn).find(Boolean))
const tex = (mathml: string, display = false) => mathmlTex(mathIn(parseHtml(mathml) as unknown as LNode)!, display)
const math = (inner: string) => `<math xmlns="http://www.w3.org/1998/Math/MathML">${inner}</math>`

const mrow = '<mrow><mi>S</mi><mo>=</mo><mi>π</mi><msup><mi>r</mi><mn>2</mn></msup></mrow>'
const katex = (annotation = '') =>
  `<span class="katex"><span class="katex-mathml">${math(`<semantics>${mrow}${annotation}</semantics>`)}</span><span class="katex-html" aria-hidden="true"><span class="base"><span>S</span><span>=</span><span>π</span><span>r</span><span>2</span></span></span></span>`
const sentence = (formula: string) => `<p>The area of a circle is ${formula}, where r is the radius.</p>`

describe('a formula of a web page', () => {
  test('KaTeX without its annotation, and with it: one formula, no text beside it', () => {
    expect(read(sentence(katex()))).toEqual(['The area of a circle is $S=\\pi r^2$, where r is the radius.'])
    expect(read(sentence(katex('<annotation encoding="application/x-tex">S = \\pi r^2</annotation>')))).toEqual(['The area of a circle is $S = \\pi r^2$, where r is the radius.'])
    expect(read(sentence(katex() + ' and ' + katex()))).toEqual(['The area of a circle is $S=\\pi r^2$ and $S=\\pi r^2$, where r is the radius.'])
  })

  test('MathJax and Wikipedia write theirs twice too', () => {
    const mathjax = `<mjx-container class="MathJax"><mjx-math aria-hidden="true"><mjx-mi>x</mjx-mi></mjx-math><mjx-assistive-mml unselectable="on">${math('<mi>x</mi>')}</mjx-assistive-mml></mjx-container>`
    const wiki = `<span class="mwe-math-element"><span class="mwe-math-mathml-inline mwe-math-mathml-a11y" style="display: none;">${math('<mi>y</mi>')}</span><img src="y.svg" class="mwe-math-fallback-image-inline" aria-hidden="true" alt="{\\displaystyle y}"></span>`
    expect(read(`<p>${mathjax} and ${wiki}.</p>`)).toEqual(['$x$ and $y$.'])
  })

  test('hidden text that is not the picture of a formula beside it stays', () => {
    expect(read('<p>one <span aria-hidden="true">two</span> three</p>')).toEqual(['one two three'])
    expect(read(`<p>${math('<mi>x</mi>')} <span aria-hidden="true">¶</span> and more</p>`)).toEqual(['$x$ ¶ and more'])
  })

  test('the elements of presentation MathML, as TeX', () => {
    const cases: [string, string][] = [
      ['<mfrac><mn>1</mn><mrow><mi>n</mi><mo>+</mo><mn>1</mn></mrow></mfrac>', '\\frac{1}{n+1}'],
      ['<msqrt><mi>x</mi><mo>+</mo><mn>1</mn></msqrt>', '\\sqrt{x+1}'],
      ['<mroot><mi>x</mi><mn>3</mn></mroot>', '\\sqrt[3]{x}'],
      ['<msub><mi>a</mi><mi>i</mi></msub><msubsup><mi>b</mi><mn>1</mn><mn>2</mn></msubsup>', 'a_ib_1^2'],
      ['<msup><mi>f</mi><mo>′</mo></msup>', "f'"],
      ['<munderover><mo>∑</mo><mrow><mi>i</mi><mo>=</mo><mn>1</mn></mrow><mi>n</mi></munderover><mi>i</mi>', '\\sum\\limits_{i=1}^ni'],
      ['<munder><mi>lim</mi><mrow><mi>x</mi><mo>→</mo><mn>0</mn></mrow></munder>', '\\lim\\limits_{x\\to0}'],
      ['<mover accent="true"><mi>x</mi><mo>^</mo></mover><mover><mrow><mi>A</mi><mi>B</mi></mrow><mo stretchy="true">→</mo></mover>', '\\hat{x}\\overrightarrow{AB}'],
      ['<mi>sin</mi><mo>\u2061</mo><mi>x</mi>', '\\sin x'],
      ['<mi mathvariant="double-struck">R</mi><mtext> if </mtext><mspace width="1em"/><mi mathvariant="normal">d</mi>', '\\mathbb{R}\\text{ if }\\quad \\mathrm{d}'],
      ['<mrow><mo fence="true">(</mo><mtable><mtr><mtd><mi>a</mi></mtd><mtd><mi>b</mi></mtd></mtr><mtr><mtd><mi>c</mi></mtd><mtd><mi>d</mi></mtd></mtr></mtable><mo fence="true">)</mo></mrow>', '\\begin{pmatrix}a & b \\\\ c & d\\end{pmatrix}'],
      ['<mrow><mo fence="true">{</mo><mtable><mtr><mtd><mn>1</mn></mtd></mtr></mtable><mo fence="true"></mo></mrow>', '\\begin{cases}1\\end{cases}'],
      ['<mrow><mo fence="true">(</mo><mfrac linethickness="0px"><mi>n</mi><mi>k</mi></mfrac><mo fence="true">)</mo></mrow>', '\\binom{n}{k}'],
      ['<mfenced><mi>a</mi><mi>b</mi></mfenced>', '\\left(a,b\\right)'],
      ['<mstyle displaystyle="true"><mpadded><mi>x</mi></mpadded></mstyle><menclose notation="box"><mi>y</mi></menclose>', 'x\\boxed{y}'],
      ['<mo>{</mo><mi>x</mi><mo>}</mo><mo>%</mo>', '\\{x\\}\\%'],
    ]
    for (const [xml, want] of cases) expect(tex(math(xml))).toBe(want)
  })

  test('what our own converter draws reads back as a formula that draws the same', () => {
    const drawn = (t: string) => texMathml(t, false, false).replace(/<annotation[^]*<\/annotation>/, '')
    for (const t of ['\\frac{a}{b+1}', '\\sqrt[3]{x^2+y_1}', '\\left(\\frac{1}{2}\\right)', '\\alpha\\leq\\beta\\to\\infty', '\\begin{bmatrix}1 & 0 \\\\ 0 & 1\\end{bmatrix}', '\\hat{x}+\\overline{AB}', '\\binom{n}{k}']) {
      expect(drawn(tex(drawn(t))!)).toBe(drawn(t))
    }
  })

  test('too large to read is left as text', () => {
    expect(tex(math('<mi>x</mi>'.repeat(6000)))).toBeNull()
    expect(tex(math('<mrow>'.repeat(60) + '<mi>x</mi>' + '</mrow>'.repeat(60)))).toBeNull()
  })

  test('a cell of a sheet holds its TeX once', () => {
    expect(htmlToSheets(`<table><tr><td>${katex()}</td><td>2</td></tr></table>`)[0].rows).toEqual([['$S=\\pi r^2$', '2']])
  })

  test('pasted into a document it is an equation, once', async () => {
    const d = await load(await bareDocx(para('')))
    d.ed.pasteRich({ a: { pa: '0', o: 0 }, f: { pa: '0', o: 0 } }, { files: [], getData: (t: string) => (t === 'text/html' ? sentence(katex()) : '') } as unknown as DataTransfer)
    for (let i = 0; i < 200 && d.ed.busy; i++) await Bun.sleep(2)
    await Bun.sleep(20)
    const xml = await bodyOf((await d.client.call('save')) as Blob)
    expect(xml.match(/<m:oMath[ >]/g)?.length).toBe(1)
    expect(xml).toContain('<m:sSup>')
    expect(xml).not.toContain('S=πr2')
  })
})

const blocksOf = async (text: string, name: string) => {
  const events: { event: string; data: any }[] = []
  const engine = new Engine((event, data) => events.push({ event, data }))
  await engine.open(new TextEncoder().encode(text), { name })
  await engine.call('docx.start', [])
  return events.filter((e) => e.event === 'docx:blocks').flatMap((e) => e.data)
}

describe('elsewhere', () => {
  test('a slide gets the TeX of a formula, once', () => {
    expect(clipRead(sentence(katex())).map((p) => p.runs.map((r) => r.text).join(''))).toEqual(['The area of a circle is $S=\\pi r^2$, where r is the radius.'])
  })

  test('an HTML file shows the formula, and its MathML stays in the file when text beside it is typed', async () => {
    const src = `<p>Area ${katex()} of it.</p>`
    const blocks = await blocksOf(src, 'a.html')
    const runs = blocks[0].runs
    expect(runs.filter((r: any) => r.math).map((r: any) => r.math.tex)).toEqual(['S=\\pi r^2'])
    expect(runs.map((r: any) => (r.math ? '' : r.text)).join('')).toBe('Area  of it.')
    const save = (b: any[]) => saveHtml(src, b, (t) => docxBodyHtml([t]), new Map(), (t) => blocksOf(t, 'a.html'))
    expect((await save(blocks)).text).toBe(src)
    runs[0] = { ...runs[0], text: 'The area ' }
    blocks[0] = { ...blocks[0], edited: true }
    const after = await save(blocks)
    expect(after.lost).toEqual([])
    expect(after.text).toBe(src.replace('Area ', 'The area '))
  })

  test('pasted into a Markdown file it is written as TeX, once', async () => {
    const d = await load(new File(['start\n'], 'a.md', { type: 'text/markdown' }))
    d.ed.pasteRich({ a: { pa: '0', o: 5 }, f: { pa: '0', o: 5 } }, { files: [], getData: (t: string) => (t === 'text/html' ? sentence(katex()) : '') } as unknown as DataTransfer)
    for (let i = 0; i < 200 && d.ed.busy; i++) await Bun.sleep(2)
    await Bun.sleep(20)
    const { text: out, lost } = saveMarkdown('start\n', d.st.blocks)
    expect(lost).toEqual([])
    expect(out).toContain('$S=\\pi r^2$')
    expect(out).not.toContain('πr2')
  })
})

test('an element with a very long text is left as text at once', () => {
  const started = performance.now()
  const [p] = htmlToParas(`<p><math><mn>${'1'.repeat(300_000)}</mn></math></p>`, false)
  expect(p.runs.map((r) => r.t)).toEqual(['text'])
  expect(performance.now() - started).toBeLessThan(1000)
})
