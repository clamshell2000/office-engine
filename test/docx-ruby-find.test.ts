/** Find over a ruby: its base with the text around it, its guide by itself (#1165) */
import { expect, test } from 'bun:test'
import type { Inline } from '../src/core/docx/types'
import { findAll } from '../src/core/find'
import { runsText, type RRun } from '../src/react/edit/rich'
import { findRuby } from '../src/react/docx/ruby-find'

const text = (t: string): Inline => ({ t: 'text', text: t, s: {} })
const ruby = (base: string, guide: string): Inline => ({ t: 'ref', text: base, s: {}, ruby: { text: guide, s: {} } })
// ab[漢字]cd[東京]e: the paragraph's places are a0 b1 漢字2 c3 d4 東京5 e6
const RUNS = [text('ab'), ruby('漢字', 'かんじ'), text('cd'), ruby('東京', 'とうきょう'), text('e')]
const find = (q: string, runs = RUNS) => findRuby(runs, q, 50, (r) => findAll(runsText(r as RRun[]), q), findAll)

test('the base is found, alone, in part and across the text around it (#1165)', () => {
  expect(find('漢字')).toEqual([{ a: 2, b: 3, ruby: { from: 0, to: 2 } }])
  expect(find('字')).toEqual([{ a: 2, b: 3, ruby: { from: 1, to: 2 } }])
  expect(find('b漢')).toEqual([{ a: 1, b: 3, ruby: { to: 1 } }])
  expect(find('字c')).toEqual([{ a: 2, b: 4, ruby: { from: 1 } }])
  expect(find('b漢字c')).toEqual([{ a: 1, b: 4, ruby: {} }])
  expect(find('漢字cd東京')).toEqual([{ a: 2, b: 6, ruby: { from: 0, to: 2 } }])
})

test('text before and after keeps its own places, and the guide is found by itself (#1165)', () => {
  expect(find('cd')).toEqual([{ a: 3, b: 5 }])
  expect(find('e')).toEqual([{ a: 6, b: 7 }])
  expect(find('うきょ')).toEqual([{ a: 5, b: 6, ruby: { guide: true } }])
  // (a guide is a text of its own: nothing runs from the base into it)
  expect(find('漢字かん')).toEqual([])
  expect(find('a')).toEqual([{ a: 0, b: 1 }])
})

test('a paragraph without a ruby is searched as before (#1165)', () => {
  expect(find('b', [text('abab')])).toEqual([{ a: 1, b: 2 }, { a: 3, b: 4 }])
})
