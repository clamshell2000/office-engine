/**
 * Which way the text of an HTML page runs (#1596): what is pasted into a file, put into one of its tables or written behind
 * an Enter is saved so that the page opens as the document showed it, and says so only where the text around runs the
 * other way.
 */
import { afterAll, describe, expect, test } from 'bun:test'
import { saveHtml, saveMarkdownFile } from '../src/core/htmlcheck'
import { htmlToParas } from '../src/core/html'
import { NOWHERE, placeOf, type Place } from '../src/core/htmlcss'
import type { Block, Paragraph } from '../src/core/docx/types'
import { opEnter, opInsert } from '../src/react/edit/input'
import { fileTable, pictureData } from '../src/react/file/text'
import { Rng } from './collab-fuzz-lib'
import { bareDocx, para } from './docx-builder'
import { caret, load, textOf } from './docx-table-harness'
import { odtFile } from './odt-builder'
import { closeAll, open as openOdt } from './odt-check'

type D = Awaited<ReturnType<typeof load>>
const docs: D[] = []
afterAll(() => {
  docs.forEach((d) => d.close())
  closeAll()
})

async function opened(file: Blob | string, name = 'a.html'): Promise<D> {
  const d = await load(typeof file === 'string' ? new File([file], name) : file)
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  docs.push(d)
  return d
}
/** the paragraphs, by their address */
const paras = (blocks: Block[], pre = ''): [pa: string, p: Paragraph][] =>
  blocks.flatMap((b, i) => (b.t === 'p' ? [[pre + i, b] as [string, Paragraph]] : b.t === 'tbl' ? b.rows.flatMap((r, y) => r.cells.flatMap((c, x) => paras(c.blocks, `${pre}${i}.${y}.${x}.`))) : []))
/** each line with text: which way it runs, and how it is aligned where that is not as it comes */
const shows = (blocks: Block[]) =>
  paras(blocks).flatMap(([, p]) => textOf(p).split('\n').filter((l) => l.trim()).map((l) => `${p.ps.bidi ? '<' : '>'}${p.ps.align && p.ps.align !== (p.ps.bidi ? 'right' : 'left') ? `${p.ps.align} ` : ''}${l.trim()}`))
const paste = async (d: D, html: string, pa: string, o = 0) => {
  d.ed.pasteRich(caret(pa, o), { files: [], getData: (t: string) => (t === 'text/html' ? html : '') } as unknown as DataTransfer)
  await Bun.sleep(2)
  await d.settle()
}
/** the file saved, once it is sure that it opens as the document shows it and that the save says nothing is lost */
async function saved(d: D, src: string, name = 'a.html'): Promise<string> {
  await d.settle()
  const again = (t: string) => d.client.call('text.reread', t, name) as Promise<Block[]>
  const images = await pictureData(d.blocks, (t) => d.client.call('part', t) as Promise<Blob>)
  const { text, lost } = name.endsWith('.md') ? await saveMarkdownFile(src, d.blocks, fileTable(images), images, await again(src), again) : await saveHtml(src, d.blocks, fileTable(images), images, again)
  expect([text, lost]).toEqual([text, []])
  expect(shows((await opened(text, name)).blocks)).toEqual(shows(d.blocks))
  return text
}
const page = (body: string, dir = '') => `<!doctype html>\n<html${dir}>\n<body>\n${body}\n</body>\n</html>\n`

describe('where a block of a page stands', () => {
  const at = (html: string, outer: Place = NOWHERE) => {
    const [, tagName, rest] = /^<(\w+)([^>]*)>/.exec(html)!
    return placeOf({ tagName: tagName.toUpperCase(), getAttribute: (n: string) => new RegExp(`\\s${n}="([^"]*)"`, 'i').exec(rest)?.[1] ?? null } as Parameters<typeof placeOf>[0], outer)
  }
  test('its direction: `direction` counts before `dir`, and what says neither runs as the text around', () => {
    const rtl = at('<div dir="RTL">')
    expect(rtl).toEqual({ align: '', indent: 0, rtl: true })
    expect(at('<p>', rtl)).toBe(rtl)
    expect(at('<p dir="auto">', rtl)).toBe(rtl)
    expect(at('<p dir="ltr">', rtl)).toEqual({ align: '', indent: 0 })
    expect(at('<p dir="rtl" style="color:red; direction: ltr">', rtl)).toEqual({ align: '', indent: 0 })
    expect(at('<p style="flex-direction:rtl">')).toBe(NOWHERE)
  })
  test('start and end are the sides its lines begin and end at', () => {
    for (const [dir, start, end] of [['ltr', 'left', 'right'], ['rtl', 'right', 'left']])
      expect([at(`<p dir="${dir}" style="text-align:start">`).align, at(`<p dir="${dir}" style="text-align:end">`).align]).toEqual([start, end] as Place['align'][])
  })
  test('it stands in from the side its lines begin at, also inside a block that runs the other way', () => {
    expect(at('<p dir="rtl" style="margin-left:9pt;margin-right:36pt">').indent).toBe(36)
    const box = at('<div style="margin-left:36pt;padding-right:72pt">')
    expect(box.indent).toBe(36)
    expect(at('<p dir="rtl">', box).indent).toBe(72)
    expect(at('<p dir="ltr">', at('<div dir="rtl">', box)).indent).toBe(36)
  })
})

describe('pasted into an HTML file', () => {
  test('paragraphs that run the other way say so, those that run as the page does say nothing', async () => {
    const src = page('<p>one</p>\n<p>two</p>')
    const d = await opened(src)
    await paste(d, '<p dir="ltr">a</p><p dir="rtl">שלום</p><p dir="rtl" style="text-align:left">סוף</p>', '1')
    expect(shows(d.blocks)).toEqual(['>one', '>a', '<שלום', '<left סוףtwo'])
    expect(await saved(d, src)).toBe(page('<p>one</p>\n<p>a</p>\n<p dir="rtl">שלום</p>\n<p dir="rtl" style="text-align:left">סוףtwo</p>'))
  })
  test('the other way round in a page that runs right to left', async () => {
    const src = page('<p>אחת</p>\n<p>שתיים</p>', ' dir="rtl"')
    const d = await opened(src)
    await paste(d, '<p dir="rtl">א</p><p dir="ltr">mid</p><p dir="ltr" style="text-align:right">end</p>', '1')
    expect(await saved(d, src)).toBe(page('<p>אחת</p>\n<p>א</p>\n<p dir="ltr">mid</p>\n<p dir="ltr" style="text-align:right">endשתיים</p>', ' dir="rtl"'))
  })
  test('a tag that says the direction already is changed, not given another', async () => {
    const src = page('<p class="x" dir="rtl" align="left">אב</p>\n<p style="letter-spacing:1px;direction:rtl">גד</p>\n<p>end</p>')
    const d = await opened(src)
    for (const pa of ['1', '0']) await paste(d, '<p dir="ltr">a</p><p dir="ltr">b</p>', pa)
    const text = await saved(d, src)
    expect(text).toBe(page('<p class="x" align="left">a</p>\n<p class="x" align="left">bאב</p>\n<p style="letter-spacing:1px">a</p>\n<p style="letter-spacing:1px">bגד</p>\n<p>end</p>'))
  })
  test('a table: a cell says it for all its lines, and its paragraphs where they differ', async () => {
    const html = '<table><tr><td dir="rtl">א</td><td>b</td></tr><tr><td><p>c</p><p dir="rtl">ד</p><p dir="rtl">ה</p></td><td></td></tr></table>'
    const src = page('<p>one</p>')
    const d = await opened(src)
    await paste(d, html, '0')
    expect(await saved(d, src)).toContain('<tr><td dir="rtl">א</td><td>b</td></tr>\n<tr><td><p>c</p><p dir="rtl">ד<br>ה</p></td><td></td></tr>')
    const right = page('<p>אחת</p>', ' dir="rtl"')
    const r = await opened(right)
    await paste(r, html.replace('<table>', '<table dir="ltr">'), '0')
    expect(await saved(r, right)).toContain('<tr><td>א</td><td dir="ltr">b</td></tr>\n<tr><td><p dir="ltr">c</p><p>ד<br>ה</p></td><td></td></tr>')
  })
  test('into its cells, those with text and those with none', async () => {
    const src = page('<table><tr><td>a</td><td></td><td dir="rtl">ג</td></tr></table>\n<p>end</p>')
    const d = await opened(src)
    await paste(d, '<p dir="rtl">א</p><p dir="rtl">ב</p>', '0.0.0.0', 1)
    await paste(d, '<p dir="rtl">ד</p><p dir="rtl">ה</p>', '0.0.1.0')
    await paste(d, '<p dir="ltr">x</p><p dir="ltr">y</p>', '0.0.2.0', 1)
    await saved(d, src)
  })
  test('what stands behind a list does not run as the list says', async () => {
    for (const [list, html] of [[' dir="rtl"', '<table><tr><td>b</td></tr></table>'], ['', '<table><tr><td dir="rtl">ב</td></tr></table>']]) {
      const src = page(`<ul${list}>\n<li>one</li>\n<li>two</li>\n</ul>\n<p>end</p>`)
      const d = await opened(src)
      await paste(d, html, '0', 3)
      await saved(d, src)
    }
  })
})

test('Enter, a row and a column in text that runs right to left', async () => {
  const src = page('<div dir="rtl">\n<p>אב</p>\n<table><tr><td>ג</td><td dir="ltr">d</td></tr></table>\n</div>\n<p>end</p>')
  const d = await opened(src)
  opEnter(d.ed, caret('0', 1))
  await d.settle()
  d.ed.input.lastSel = caret('2.0.1.0', 0)
  d.ed.tableOp('rowBelow')
  await d.settle()
  for (const [pa, text] of [['2.1.0.0', 'ה'], ['2.1.1.0', 'f']]) opInsert(d.ed, caret(pa, 0), text)
  expect(shows(d.blocks)).toEqual(['<א', '<ב', '<ג', '>d', '<ה', '>f', '>end'])
  const text = await saved(d, src)
  expect(text).toContain('<p>א</p>\n<p>ב</p>')
})

test('a block of HTML in a Markdown file: Enter in a paragraph that runs right to left makes two of them', async () => {
  const src = 'a\n\n<p dir="rtl">אב גד</p>\n\nend\n'
  const d = await opened(src, 'a.md')
  opEnter(d.ed, caret('1', 2))
  expect(shows(d.blocks)).toEqual(['>a', '<אב', '<גד', '>end'])
  expect(await saved(d, src, 'a.md')).toBe('a\n\n<p dir="rtl">אב</p>\n<p dir="rtl">&nbsp;גד</p>\n\nend\n')
})

test('in a paragraph of a Markdown file the direction of an own copy is named as lost', async () => {
  const src = 'a\n\nb\n'
  const d = await opened(src, 'a.md')
  const [, p] = paras(d.blocks)[1]
  d.ed.replaceBlocks(1, 1, [{ ...p, ps: { ...p.ps, bidi: true }, pd: { bidi: true }, edited: true }], null)
  await d.settle()
  const again = (t: string) => d.client.call('text.reread', t, 'a.md') as Promise<Block[]>
  expect((await saveMarkdownFile(src, d.blocks, fileTable(new Map()), new Map(), await again(src), again)).lost).toEqual([{ what: 'format', at: 'b' }])
})

describe('pasted into a Word document', () => {
  test('paragraphs that run as those there say nothing of it', async () => {
    const d = await opened(await bareDocx(para('one') + para('two')))
    await paste(d, '<p dir="ltr">a</p><p dir="ltr">b</p><p dir="ltr">c</p>', '0')
    expect(await d.xml()).not.toContain('w:bidi')
  })
  test('at a side of the page it begins at the side its text comes from; what is centered stays so', async () => {
    const d = await opened(await bareDocx(para('one', '<w:jc w:val="left"/>') + para('two', '<w:jc w:val="right"/>') + para('three', '<w:jc w:val="center"/>') + para('ארבע', '<w:bidi/><w:jc w:val="right"/>')))
    for (const pa of ['2', '1', '0']) await paste(d, '<p dir="rtl">א</p><p dir="rtl">ב</p>', pa)
    await paste(d, '<p dir="ltr">x</p><p dir="ltr">y</p>', '6')
    const now = shows(d.blocks)
    expect(now).toEqual(['<א', '<בone', '<א', '<בtwo', '<center א', '<center בthree', '>x', '>yארבע'])
    const again = await d.reopen()
    docs.push(again)
    expect(shows(again.blocks)).toEqual(now)
  })
  test('text-align: end is the side its lines end at', () => {
    const of = (html: string) => htmlToParas(html, false, { tables: true, paste: true }).map((p) => p.align)
    expect(of('<p dir="rtl" style="text-align:end">א</p><p style="text-align:end">b</p><div dir="rtl"><p style="text-align:end">ג</p></div>')).toEqual(['left', 'right', 'left'])
  })
  test('a mail laid out by a table runs as the table and its cells say', () => {
    const inner = '<table><tr><td>a</td><td>b</td></tr></table>'
    const of = (html: string) => htmlToParas(html, false, { tables: true, layout: true }).filter((p) => !p.table).map((p) => !!p.bidi)
    expect(of(`<table dir="rtl"><tr><td>א${inner}</td></tr><tr><td dir="ltr">b</td></tr></table><p>c</p>`)).toEqual([true, false, false])
  })
})

test('pasted into an OpenDocument text: the file has the direction and the side', async () => {
  const d = await openOdt(await odtFile({ body: '<text:p>one</text:p><text:p>two</text:p>' }))
  d.ed.input.sel = () => d.ed.input.lastSel
  d.ed.input.readSel = () => null
  d.ed.pasteRich(caret('1', 0), { files: [], getData: (t: string) => (t === 'text/html' ? '<p dir="ltr">a</p><p dir="rtl">א</p><p dir="rtl" style="text-align:left">ב</p>' : '') } as unknown as DataTransfer)
  await Bun.sleep(2)
  const { blob } = await d.save()
  expect(shows(d.st.blocks)).toEqual(['>one', '>a', '<א', '<left בtwo'])
  expect(shows((await openOdt(blob)).st.blocks)).toEqual(shows(d.st.blocks))
})

test('random pages, pastes and edits: a page saved opens as it was shown, or the save says what it could not write', async () => {
  let silent = 0
  for (let seed = 1; seed <= 120; seed++) {
    const r = new Rng(seed)
    let n = 0
    const word = () => `w${(n++).toString(36)}`
    const attrs = () => {
      const css = [r.int(9) ? '' : `direction:${['rtl', 'ltr'][r.int(2)]}`, r.int(9) ? '' : `text-align:${['left', 'right', 'center', 'start', 'end', 'justify'][r.int(6)]}`, r.int(12) ? '' : `margin-${['left', 'right'][r.int(2)]}:36pt`].filter(Boolean).join(';')
      return `${['', '', '', ' dir="rtl"', ' dir="rtl"', ' dir="ltr"'][r.int(6)]}${css && ` style="${css}"`}`
    }
    const body = (depth: number): string =>
      Array.from({ length: 1 + r.int(3) }, () => {
        const k = depth > 2 ? 0 : r.int(12)
        if (k < 5) return `<p${attrs()}>${word()} ${word()}</p>`
        if (k < 8) return `<div${attrs()}>${r.int(2) ? word() : ''}\n${body(depth + 1)}\n</div>`
        if (k < 10) return `<ul${attrs()}>\n${Array.from({ length: 1 + r.int(3) }, () => `<li${attrs()}>${word()}</li>`).join('\n')}\n</ul>`
        return `<table${attrs()}>${Array.from({ length: 2 }, () => `<tr${attrs()}>${Array.from({ length: 2 }, () => `<td${attrs()}>${r.int(3) ? word() : ''}</td>`).join('')}</tr>`).join('\n')}</table>`
      }).join('\n')
    const src = page(body(0), r.int(4) ? '' : ' dir="rtl"')
    const d = await load(new File([src], 'a.html'))
    d.ed.input.sel = () => d.ed.input.lastSel
    d.ed.input.readSel = () => null
    for (let k = 1 + r.int(3); k > 0; k--) {
      const all = paras(d.blocks)
      const [pa, p] = all[r.int(all.length)]
      const at = caret(pa, r.int(textOf(p).length + 1))
      d.ed.input.lastSel = at
      const what = r.int(6)
      if (!what) opEnter(d.ed, at)
      else if (what === 1) d.ed.setPara({ align: 'right' }, { align: 'right' })
      else if (what === 2 && pa.includes('.')) d.ed.tableOp((['rowBelow', 'colRight'] as const)[r.int(2)])
      else await paste(d, what > 4 ? `<table><tr><td${attrs()}>${word()}</td><td${attrs()}><p${attrs()}>${word()}</p><p${attrs()}>${word()}</p></td></tr></table>` : Array.from({ length: 1 + r.int(3) }, () => `<p${attrs()}>${word()}</p>`).join(''), pa, at.a.o)
      await d.settle()
    }
    const again = (t: string) => d.client.call('text.reread', t, 'a.html') as Promise<Block[]>
    const { text, lost } = await saveHtml(src, d.blocks, fileTable(new Map()), new Map(), again)
    const [a, b] = [shows(d.blocks), shows(await again(text))]
    if (!lost.length && a.join() !== b.join()) expect([seed, b]).toEqual([seed, a])
    if (!lost.length) silent++
    d.close()
  }
  expect(silent).toBeGreaterThan(90)
}, 60_000)
