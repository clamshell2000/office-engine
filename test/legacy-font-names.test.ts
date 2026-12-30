/** Word and old Windows list a font once for each character set, with an ending: it is no part of the font's name (#1255). */
import { describe, expect, test } from 'bun:test'
import { Bytes } from '../src/core/legacy/doc/bin'
import { readFonts } from '../src/core/legacy/doc/styles'
import { rtfToDocx } from '../src/core/legacy/rtf'
import { fontOfSet } from '../src/core/legacy/rtf/codepage'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'

/** the fonts of the text of a converted document, one paragraph for each font of the table */
async function fonts(table: [charset: number | null, name: string, more?: string][]): Promise<string[]> {
  const body = table.map((_, i) => `\\pard\\plain\\f${i} x\\par`).join('')
  const head = table.map(([cs, name, more], i) => `{\\f${i}\\froman${cs === null ? '' : `\\fcharset${cs}`}\\fprq2 ${more ?? ''}${name};}`).join('')
  const rtf = `{\\rtf1\\ansi\\ansicpg1252\\deff0{\\fonttbl${head}}\n${body}}`
  const zip = await ZipArchive.open(new BlobSource(await rtfToDocx(new TextEncoder().encode(rtf))))
  const xml = await zip.text('word/document.xml')
  return [...xml.matchAll(/<w:p>(.*?)<\/w:p>/gs)].map((p) => /w:ascii="([^"]*)"/.exec(p[1])?.[1] ?? /w:rFonts w:ascii="([^"]*)"/.exec(p[1])?.[1] ?? '(default)')
}

describe('the names of fonts in RTF', () => {
  test('an ending that says what \\fcharset says goes, each of Word’s', async () => {
    // (the first font is the document's own: it is in the styles, so one more stands before those looked at)
    const got = await fonts([
      [0, 'Times New Roman'],
      [238, 'Georgia CE'],
      [204, 'Arial Cyr'],
      [161, 'Calibri Greek'],
      [162, 'Courier New Tur'],
      [177, 'Tahoma (Hebrew)'],
      [178, 'Segoe UI (Arabic)'],
      [186, 'Trebuchet MS Baltic'],
      [163, 'Verdana (Vietnamese)'],
    ])
    expect(got.slice(1)).toEqual(['Georgia', 'Arial', 'Calibri', 'Courier New', 'Tahoma', 'Segoe UI', 'Trebuchet MS', 'Verdana'])
  })

  test('a font really called so keeps its name; without a set the ending is read as before', async () => {
    const got = await fonts([
      [0, 'Times New Roman'],
      [0, 'Arial Greek'],
      [204, 'Euro CE'],
      [null, 'Impact CE'],
      [238, 'Book Antiqua CE', '{\\*\\falt Book Antiqua}'],
    ])
    expect(got.slice(1)).toEqual(['Arial Greek', 'Euro CE', 'Impact', 'Book Antiqua'])
  })

  test('the alternate name of a font in DOC (\\falt in RTF) loses its ending too', () => {
    const utf16 = (s: string) => [...s + '\0'].flatMap((c) => [c.charCodeAt(0), 0])
    const [name, alt] = [utf16('Verdana CE'), utf16('Tahoma CE')]
    // (SttbfFfn with one FFN: family, weight, set, where the alternate name begins, panose and signature, the names)
    const ffn = [0x26, 0x90, 1, 238, name.length / 2, ...new Array(34).fill(0), ...name, ...alt]
    const table = new Uint8Array([1, 0, 0, 0, ffn.length, ...ffn])
    expect(readFonts(new Bytes(table), 0, table.length)[0]).toMatchObject({ name: 'Verdana', alt: 'Tahoma' })
  })

  test('the same rule for the fonts of the binary formats', () => {
    expect(fontOfSet('Times New Roman CE', 238)).toBe('Times New Roman')
    expect(fontOfSet('Times New Roman CE', 0)).toBe('Times New Roman CE')
  })
})
