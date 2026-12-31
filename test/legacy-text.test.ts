/** Text of the older formats that came out as other letters, or not at all: code pages, fields, ruby, notes. */
import { describe, expect, test } from 'bun:test'
import { bytesOf, openDoc, textOf } from './legacy-open'

describe('RTF: the code page of complex script text (#1552)', () => {
  const FONTS = String.raw`{\fonttbl{\f1\fswiss\fcharset0 Arial;}{\f2\fnil\fcharset1 Any;}{\f3\fswiss\fcharset222 Tahoma;}{\f4\fswiss\fcharset204 Arial (Cyrillic);}{\f5\fnil\cpg1251 Old;}{\f6\fnil Bare;}}`
  const text = async (body: string, ansi = 1252) => textOf((await openDoc(bytesOf(String.raw`{\rtf1\ansi\ansicpg${ansi}\deff1` + FONTS + String.raw`\pard\plain ${body}\par}`), 'a.rtf')).paras[0])
  /** as Word writes it: the direction the text has not, then its own with the script and the language */
  const thai = String.raw`\rtlch\fcs0 \afs22 \ltrch\fcs1 \lang1054 `

  test('a font of the Western set, of any set and of none: the language says it', async () => {
    for (const f of [1, 2, 6]) expect(await text(String.raw`{${thai}\f${f} \'c0\'d2\'c9\'d2\'e4\'b7\'c2}`)).toBe('ภาษาไทย')
    // (the same bytes as they are, not escaped)
    expect(await text(`{${thai}\\f1 \xc0\xd2\xc9\xd2}`)).toBe('ภาษา')
  })

  test('Hebrew, Arabic, Persian and Vietnamese too', async () => {
    const rtl = (lang: number, s: string) => text(String.raw`{\ltrch\fcs1 \af1 \rtlch\fcs0 \f1\lang${lang} ${s}}`)
    expect(await rtl(1037, String.raw`\'f9\'ec\'e5\'ed`)).toBe('שלום')
    expect(await rtl(1025, String.raw`\'e5\'d0\'c7`)).toBe('هذا')
    expect(await rtl(1065, String.raw`\'81\'ed`)).toBe('پي')
    expect(await text(String.raw`{\rtlch\fcs0 \af1 \ltrch\fcs1 \f1\lang1066 Vi\'ea\'f2t \'d0\'f5n}`)).toBe('Viê\u0323t Đơn')
  })

  test('a font that names its set, or a page, is read by that', async () => {
    expect(await text(String.raw`{${thai}\f3 \'c0\'d2}`)).toBe('ภา')
    expect(await text(String.raw`{${thai}\f4 \'c0\'d2}`)).toBe('АТ')
    expect(await text(String.raw`{${thai}\f5 \'c0\'d2}`)).toBe('АТ')
  })

  test('text that is of no complex script is read by its font, whatever its language', async () => {
    expect(await text(String.raw`{\rtlch\fcs1 \af1\alang1054 \ltrch\fcs0 \f1\lang1036 \'e9t\'e9}`)).toBe('été')
    expect(await text(String.raw`{\f1\lang1066 \'e3\'f5}`)).toBe('ãõ')
    expect(await text(String.raw`{${thai}\f1 \'c0}{\rtlch\fcs1 \af1 \ltrch\fcs0 \f1 \'c0}`)).toBe('ภÀ')
    // (complex script text in a language that has no code page of its own, or in none that is known)
    expect(await text(String.raw`{\rtlch\fcs0 \af1 \ltrch\fcs1 \f1\lang1081 \u2309?\'e9}`)).toBe('अé')
  })

  test('in a document of another code page', async () => {
    expect(await text(String.raw`{${thai}\f1 \'c0\'d2}`, 932)).toBe('ภา')
  })
})
