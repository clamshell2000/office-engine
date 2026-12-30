/** Borders of Word's kinds on screen: a border of CSS where CSS has the kind, else drawn lines, as thick as on paper */
import { expect, test } from 'bun:test'
import { bareDocx, para, table } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const open = async (body: string, sectPr?: string) => {
  const b64 = Buffer.from(await (await bareDocx(body, sectPr ? { sectPr } : {})).arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true }, { viewport: { width: 1200, height: 900 } })
}
const side = (tag: string, val: string, sz: number) => `<w:${tag} w:val="${val}" w:sz="${sz}" w:space="1" w:color="1F497D"/>`
const boxed = (text: string, val: string, sz: number) => `<w:p><w:pPr><w:pBdr>${side('bottom', val, sz)}</w:pBdr><w:spacing w:after="240"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`

test('lines of paragraphs, cells, a run and the page', async () => {
  const lines = [['thinThickSmallGap', 24], ['thickThinSmallGap', 24], ['triple', 8], ['double', 12], ['double', 24], ['wave', 12], ['dotDash', 12], ['dashDotStroked', 24]] as const
  const run = `<w:p><w:r><w:t xml:space="preserve">a </w:t></w:r><w:r><w:rPr><w:bdr w:val="triple" w:sz="4" w:color="C00000"/><w:shd w:val="clear" w:fill="FFFF00"/></w:rPr><w:t>boxed run</w:t></w:r></w:p>`
  const cells = table([['one', 'two'], ['three', 'four']], { tcPr: (r, c) => (r === 0 && c === 0 ? `<w:tcBorders>${['top', 'left', 'bottom', 'right'].map((s) => side(s, 'thinThickSmallGap', 24)).join('')}</w:tcBorders>` : r === 1 && c === 1 ? `<w:tcBorders>${['top', 'left', 'bottom', 'right'].map((s) => side(s, 'triple', 8)).join('')}</w:tcBorders><w:shd w:val="clear" w:fill="DDEEFF"/>` : '') })
  const page = `<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/><w:pgBorders w:offsetFrom="page">${['top', 'left', 'bottom', 'right'].map((s) => `<w:${s} w:val="thinThickSmallGap" w:sz="24" w:space="24" w:color="7F0000"/>`).join('')}</w:pgBorders>`
  const v = await open(lines.map(([val, sz]) => boxed(`${val} ${sz / 8} pt`, val, sz)).join('') + run + cells + para('end'), page)
  await v.page.getByText('end', { exact: true }).waitFor()
  await v.page.waitForTimeout(300)
  if (process.env.SHOT) await v.page.locator('.de-page').first().screenshot({ path: process.env.SHOT })
  const box = await v.page.locator('.de-page p.de-boxed, .de-page .de-p.de-boxed').evaluateAll((ps) => ps.map((p) => getComputedStyle(p, '::before')).map((s) => [s.borderBottomStyle, s.borderBottomWidth, s.backgroundImage.startsWith('url(')]))
  expect(box.slice(0, 5).map(([style, , drawn]) => [style, drawn])).toEqual([['solid', true], ['solid', true], ['solid', true], ['double', false], ['double', false]])
  // (thin-thick of 3 pt is 4.5 pt, a triple of 1 pt 5 pt, doubles of 1.5 and 3 pt 4.5 and 9 pt; the browser snaps them)
  const wide = box.slice(0, 5).map(([, w]) => parseFloat(w as string))
  ;[4.5, 4.5, 5, 4.5, 9].forEach((pt, i) => expect(Math.abs(wide[i] / wide[4] - pt / 9)).toBeLessThan(0.08))
  const cell = v.page.locator('.de-page td[data-lines]').first()
  expect(await cell.evaluate((td) => [getComputedStyle(td).borderTopColor, getComputedStyle(td, '::after').backgroundImage.startsWith('url('), getComputedStyle(td, '::after').position])).toEqual(['rgba(0, 0, 0, 0)', true, 'absolute'])
  expect(v.errors).toEqual([])
})
