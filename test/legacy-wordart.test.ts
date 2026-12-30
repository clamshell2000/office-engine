import { describe, expect, test } from 'bun:test'
import { Cfb } from '../src/core/legacy/cfb'
import { pptToPptx } from '../src/core/legacy/ppt'
import { artSize } from '../src/core/legacy/art/wordart'
import { BlobSource } from '../src/core/source'
import { ZipArchive } from '../src/core/zip'
import { defaultMaster, PptBuilder, shape } from './ppt-builder'

const utf16 = (s: string) => new Uint8Array(Buffer.from(`${s}\0`, 'utf16le'))

async function slide(...arts: { spt: number; text: string; at: [number, number, number, number] }[]): Promise<string> {
  const b = new PptBuilder()
  b.master(defaultMaster())
  b.slide({ shapes: arts.map((a) => shape({ spt: a.spt, at: a.at, complex: [[0x00c0, utf16(a.text)], [0x00c5, utf16('Arial')]] })) })
  const zip = await ZipArchive.open(new BlobSource(await pptToPptx(Cfb.open(b.build()))))
  return zip.text('ppt/slides/slide1.xml')
}

describe('WordArt of a .ppt (#1341)', () => {
  test('its text is bent as its shape type says, and no taller than the frame is wide enough for', async () => {
    // (master units, eight to a point: a frame 360 × 72 points)
    const long = 'Annual report 2026, and everything that came with it'
    const xml = await slide({ spt: 136, text: long, at: [400, 400, 2880, 576] }, { spt: 144, text: 'Best team of the year', at: [400, 1200, 2880, 1440] })
    const sizes = [...xml.matchAll(/<a:rPr lang="en-US" sz="(\d+)"/g)].map((m) => Number(m[1]) / 100)
    // 52 characters of about half an em each in 360 points: the height alone would have said 57 points
    expect(sizes[0]).toBeGreaterThan(9)
    expect(sizes[0]).toBeLessThan(15)
    expect(sizes[1]).toBeGreaterThan(25)
    expect(sizes[1]).toBeLessThan(36)
    expect(xml).toContain('<a:prstTxWarp prst="textPlain"><a:avLst><a:gd name="adj" fmla="val 50000"/></a:avLst></a:prstTxWarp>')
    expect(xml).toContain('<a:prstTxWarp prst="textArchUp"><a:avLst><a:gd name="adj" fmla="val 10800000"/></a:avLst></a:prstTxWarp>')
    expect(xml.match(/<a:bodyPr wrap="none" lIns="0" tIns="0" rIns="0" bIns="0"[^>]*fromWordArt="1">/g)).toHaveLength(2)
  })

  test('a short text is as tall as its frame lets it be, and each line has its room', () => {
    expect(artSize(['Sale'], 360, 72)).toBeCloseTo(57.6, 1)
    expect(artSize(['Sale', 'today'], 360, 72)).toBeCloseTo(28.8, 1)
    // (no text, and more text than a frame can take)
    expect(artSize([''], 360, 72)).toBeCloseTo(57.6, 1)
    expect(artSize(['a'.repeat(1_000_000)], 360, 72)).toBeLessThan(1)
  })
})
