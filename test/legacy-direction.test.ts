/** Text and tables that run from right to left, in RTF and OpenDocument text: Word orders a run by what the run says. */
import { describe, expect, test } from 'bun:test'
import { bytesOf, directions, openDoc, textRuns } from './legacy-open'

/** a paragraph as Word writes it: the direction the text has not first, then its own */
const FONTS = String.raw`{\fonttbl{\f1\fswiss\fcharset0 Arial;}{\f2\fswiss\fcharset177 Arial (Hebrew);}{\f3\fswiss\fcharset178 Arial (Arabic);}}`
const rtf = (body: string, head = '') => bytesOf(String.raw`{\rtf1\ansi\ansicpg1252\deff1\deflang1033` + FONTS + head + '\n' + body + '}')
const LTR = String.raw`\rtlch\fcs1 \af1 \ltrch\fcs0 \f1\lang1033 `
const HEBREW = String.raw`\ltrch\fcs1 \af2 \rtlch\fcs0 \f2\lang1037 `

describe('RTF: the direction of a run', () => {
  test('the last of the two directions before the text is its own', async () => {
    const d = await openDoc(rtf(String.raw`\pard\plain\rtlpar {${HEBREW}\'e0\'e1 (\'e2) 56%.}{${LTR}Office}{${HEBREW}\'e3}\par`), 'a.rtf')
    expect(directions(d.xml)).toEqual([['אב (ג) 56%.', true], ['Office', false], ['ד', true]])
    expect(textRuns(d.paras[0]).map((r) => !!r.s?.rtl)).toEqual([true, false, true])
  })

  test('it ends with its group, and with \\plain', async () => {
    const d = await openDoc(rtf(String.raw`\pard\plain a{\rtlch b{\ltrch c}d}e \rtlch f\plain g\par`), 'a.rtf')
    expect(directions(d.xml)).toEqual([['a', false], ['b', true], ['c', false], ['d', true], ['e ', false], ['f', true], ['g', false]])
  })

  test('ordinary text of Word says both directions and has none written', async () => {
    const d = await openDoc(rtf(String.raw`\pard\plain ${LTR}{${LTR}one}{${LTR}\b two}\par`), 'a.rtf')
    expect(d.xml).not.toMatch(/<w:(rtl|cs)\b/)
  })

  test('a style that is right to left, and text of it that is not', async () => {
    const styles = String.raw`{\stylesheet{\s0 ${LTR}Normal;}{\s1\rtlpar ${HEBREW}Hebrew;}}`
    const d = await openDoc(rtf(String.raw`\pard\plain\s1\rtlpar ${HEBREW}\'e0{${LTR}x}\par`, styles), 'a.rtf')
    expect(await d.part('word/styles.xml')).toMatch(/w:styleId="Hebrew">.*?<w:rtl\/>/)
    expect(textRuns(d.paras[0]).map((r) => !!r.s?.rtl)).toEqual([true, false])
    expect(d.xml).toContain('<w:rtl w:val="0"/>')
  })

  test('the language of the text is that of its script', async () => {
    const d = await openDoc(rtf(String.raw`\pard\plain {${HEBREW}\'e0}{\rtlch\fcs0 \af1 \ltrch\fcs1 \f1\lang1054 \u3585?}{${LTR}\lang1031 x}\par`), 'a.rtf')
    expect([...d.xml.matchAll(/<w:lang [^>]*>/g)].map((m) => m[0])).toEqual(['<w:lang w:bidi="he-IL"/>', '<w:lang w:bidi="th-TH"/>', '<w:lang w:val="de-DE"/>'])
    // (Thai is a complex script that runs from left to right)
    expect(d.xml).toMatch(/<w:cs\/><w:lang w:bidi="th-TH"\/>/)
  })

  test('a section that is right to left', async () => {
    const d = await openDoc(rtf(String.raw`\sectd\rtlsect\cols2 \pard\plain a\par`), 'a.rtf')
    expect(d.xml).toMatch(/<w:bidi\/><\/w:sectPr>/)
  })
})
