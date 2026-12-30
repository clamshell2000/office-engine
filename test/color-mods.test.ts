/** The changes a DrawingML color holds (`a:hueMod` and the rest), as the standard defines them */
import { describe, expect, test } from 'bun:test'
import { drawingColor, sheetColor } from '../src/core/color'
import { sheetElements, wordElements } from '../src/core/pptx/parser'
import { parseXml } from '../src/core/xml'

const color = (hex: string, mods: string) => drawingColor(parseXml(`<a:srgbClr xmlns:a="a" val="${hex}">${mods}</a:srgbClr>`), {})
const mod = (name: string, val?: number) => `<a:${name}${val === undefined ? '' : ` val="${val}"`}/>`

describe('the changes of a color', () => {
  test('hue: set, multiplied, turned and its complement (#1354)', () => {
    // red is at 0°, green at 120°, blue at 240°
    expect(color('FF0000', mod('hueOff', 7200000))).toBe('#00ff00')
    expect(color('0000FF', mod('hueMod', 50000))).toBe('#00ff00')
    expect(color('FF0000', mod('hue', 14400000))).toBe('#0000ff')
    expect(color('FF0000', mod('comp'))).toBe('#00ffff')
    // a hue goes round the circle
    expect(color('0000FF', mod('hueMod', 200000))).toBe('#00ff00')
    expect(color('FF0000', mod('hueOff', -7200000))).toBe('#0000ff')
    // 4472C4 is HSL(218.4°, 52 %, 51.8 %): at 94 % of the hue, 205.3°
    expect(color('4472C4', mod('hueMod', 94000))).toBe('#448ec4')
  })

  test('saturation and luminance: set, multiplied, added', () => {
    // (HSL(0, 100 %, 25 %))
    expect(color('FF0000', mod('lum', 25000))).toBe('#800000')
    expect(color('FF0000', mod('sat', 0))).toBe('#808080')
    expect(color('FF0000', mod('satOff', -50000))).toBe('#bf4040')
    expect(color('800000', mod('lumOff', 10000))).toBe('#b30000')
  })

  test('red, green and blue in linear light, and the gamma of sRGB', () => {
    // half of the light of a full channel is 188 in sRGB
    expect(color('FFFFFF', mod('redMod', 50000))).toBe('#bcffff')
    expect(color('000000', mod('green', 50000))).toBe('#00bc00')
    expect(color('000000', mod('blueOff', 50000))).toBe('#0000bc')
    expect(color('808080', mod('invGamma'))).toBe('#373737')
    expect(color('373737', mod('gamma'))).toBe('#808080')
  })

  test('one after the other, in the order of the file', () => {
    expect(color('FF0000', mod('lumMod', 50000) + mod('lumOff', 25000))).toBe('#ff0000')
    expect(color('FF0000', mod('lumOff', 25000) + mod('lumMod', 50000))).toBe('#bf0000')
  })

  test('opacity: set, multiplied, added, within 0 and 1', () => {
    expect(color('000000', mod('alpha', 80000) + mod('alphaMod', 50000))).toBe('rgba(0,0,0,0.4)')
    expect(color('000000', mod('alpha', 80000) + mod('alphaOff', -30000))).toBe('rgba(0,0,0,0.5)')
    expect(color('000000', mod('alpha', 80000) + mod('alphaOff', 50000))).toBe('#000000')
  })
})

/** documents and workbooks read their DrawingML (shapes, charts) with the same rules; a cell's `tint` is another */
describe('the same in documents and workbooks', () => {
  const theme = { colors: { accent1: '#ff0000' }, major: '', minor: '', fillStyles: [], bgFillStyles: [], lineStyles: [] } as never
  const spPr = '<a:xfrm><a:off x="0" y="0"/><a:ext cx="952500" cy="952500"/></a:xfrm><a:prstGeom prst="rect"/><a:solidFill><a:schemeClr val="accent1"><a:hueOff val="7200000"/></a:schemeClr></a:solidFill>'
  const green = { t: 'solid' as const, c: '#00ff00' }

  test('a shape of a sheet and one of a Word document', () => {
    const sheet = sheetElements(new Map(), theme).read(parseXml(`<sp><nvSpPr><cNvPr id="1"/></nvSpPr><spPr xmlns:a="a">${spPr}</spPr></sp>`))
    const word = wordElements(parseXml(`<wsp><cNvPr id="1"/><spPr xmlns:a="a">${spPr}</spPr></wsp>`), new Map(), theme, (b) => b).els
    expect([sheet[0], word[0]].map((e) => e?.t === 'shape' && e.fill)).toEqual([green, green])
  })

  test('a color of a cell is not a DrawingML color', () => {
    expect(sheetColor({ n: 'color', a: { theme: '4' }, c: [], t: '' }, theme)).toBe('#ff0000')
  })
})
