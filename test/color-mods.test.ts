/** The changes a DrawingML color holds (`a:hueMod` and the rest), as the standard defines them */
import { describe, expect, test } from 'bun:test'
import { drawingColor, shadeRgb, sheetColor, tintRgb } from '../src/core/color'
import { sheetElements, wordElements } from '../src/core/pptx/parser'
import { parseTheme } from '../src/core/theme'
import { parseXml } from '../src/core/xml'
import { book, openBook, rows } from './xlsx-builder'

const color = (hex: string, mods: string) => drawingColor(parseXml(`<a:srgbClr xmlns:a="a" val="${hex}">${mods}</a:srgbClr>`), {})
const mod = (name: string, val?: number) => `<a:${name}${val === undefined ? '' : ` val="${val}"`}/>`

/** a color element as it stands in a file */
const element = (xml: string, ctx = {}) => drawingColor(parseXml(xml.replace(/^<a:\w+/, '$& xmlns:a="a"')), ctx)
/** `mods` as "satMod 200 lumMod 69 inv": the names, each with its value in percent (or degrees, for a hue) */
const mods = (list: string) =>
  [...list.matchAll(/([a-z]+)(?: (-?[\d.]+))?/gi)].map(([, n, v]) => mod(n, v === undefined ? undefined : Math.round(Number(v) * (/^hue(Off)?$/.test(n) ? 60000 : 1000)))).join('')
/** how far a color is from the one PowerPoint draws, in its worst channel: 1 where the two round a half differently */
const off = (got: string | undefined, office: string) => Math.max(...[1, 3, 5].map((i) => Math.abs(parseInt(got!.slice(i, i + 2), 16) - parseInt(office.slice(i, i + 2), 16))))
/** those of `rows` (a color, its changes, what PowerPoint draws) that come out otherwise */
const wrong = (rows: [string, string, string][]) => rows.flatMap(([hex, list, office]) => (off(color(hex, mods(list)), office) > 1 ? [`${hex} ${list}: ${color(hex, mods(list))}, not ${office}`] : []))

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

// The values below are PowerPoint's own: read from the numbers in the PDF it writes, not from a picture of the screen.

describe('preset colors by their names (#1752)', () => {
  test('"medium" in full is the color of the short name', () => {
    const names = ['Aquamarine 66cdaa', 'Blue 0000cd', 'Orchid ba55d3', 'Purple 9370db', 'SeaGreen 3cb371', 'SlateBlue 7b68ee', 'SpringGreen 00fa9a', 'Turquoise 48d1cc', 'VioletRed c71585'].map((n) => n.split(' '))
    expect(names.map(([n]) => element(`<a:prstClr val="medium${n}"/>`))).toEqual(names.map(([, c]) => `#${c}`))
    expect(names.map(([n]) => element(`<a:prstClr val="med${n}"/>`))).toEqual(names.map(([, c]) => `#${c}`))
  })

  test('every name of the standard has a color, the long ones that of the short ones, and "grey" that of "gray"', () => {
    const DARK = 'Blue Cyan Goldenrod Gray Grey Green Khaki Magenta OliveGreen Orange Orchid Red Salmon SeaGreen SlateBlue SlateGray SlateGrey Turquoise Violet'.split(' ')
    const LIGHT = 'Blue Coral Cyan GoldenrodYellow Gray Grey Green Pink Salmon SeaGreen SkyBlue SlateGray SlateGrey SteelBlue Yellow'.split(' ')
    const of = (n: string) => element(`<a:prstClr val="${n}"/>`)
    for (const [short, long, list] of [['dk', 'dark', DARK], ['lt', 'light', LIGHT]] as const) for (const n of list) {
      expect([n, of(short + n)]).toEqual([n, of(long + n)])
      expect([n, of(short + n)]).not.toEqual([n, '#000000'])
      expect([n, of(short + n)]).toEqual([n, of(short + n.replace('Grey', 'Gray'))])
    }
  })
})

describe('colors in linear light (#1751)', () => {
  const sc = (r: string, g: string, b: string, list = '') => element(`<a:scrgbClr r="${r}" g="${g}" b="${b}">${mods(list)}</a:scrgbClr>`)

  test('the parts of `a:scrgbClr`', () => {
    expect(sc('50000', '50000', '50000')).toBe('#bcbcbc')
    expect(sc('20000', '20000', '20000')).toBe('#7c7c7c')
    expect(sc('80000', '20000', '20000')).toBe('#e77c7c')
    expect(sc('10000', '40000', '70000')).toBe('#59aada')
    expect(sc('200', '300', '400')).toBe('#070a0d')
    expect([sc('0', '0', '0'), sc('100000', '100000', '100000')]).toEqual(['#000000', '#ffffff'])
    // its changes go on from the color itself, not from one rounded to 255 steps
    expect(sc('10000', '40000', '70000', 'lumMod 50')).toBe('#1c597d')
    expect(sc('200', '300', '400', 'satMod 200')).toBe('#030a10')
  })

  test('parts below 0 and above 100 %: cut where they are shown, not before a change in linear light', () => {
    expect(sc('150000', '50000', '20000')).toBe('#ffbc7c')
    expect(sc('-20000', '50000', '120000')).toBe('#00bcff')
    expect(sc('150000', '50000', '20000', 'shade 50')).toBe('#e18959')
    expect(sc('150000', '50000', '20000', 'alpha 100 shade 50')).toBe('#e18959')
    expect(sc('150000', '50000', '20000', 'redMod 50')).toBe('#e1bc7c')
    // (what makes it see-through is no change of the color)
    for (const clear of ['alphaMod 50', 'alphaOff -50']) expect(sc('150000', '50000', '20000', `${clear} shade 50`)).toBe('rgba(225,137,89,0.5)')
    // (cut for the others, and what a change leaves is cut too)
    expect(sc('150000', '50000', '20000', 'gray')).toBe('#c5c5c5')
    expect(sc('150000', '50000', '20000', 'hueMod 50')).toBe('#ff9c7c')
    expect(sc('150000', '50000', '20000', 'lumOff -20')).toBe('#ff8716')
    expect(sc('150000', '50000', '20000', 'shade 90 shade 50')).toBe('#bc8255')
    expect(wrong([['E0C080', 'greenOff 80 greenOff -60', '#e0aa80'], ['E0C080', 'redMod 300 redMod 30', '#95c080'], ['FF0000', 'greenOff -90 greenOff 60', '#ffcb00']])).toEqual([])
    // (numbers no color has: still a color)
    expect(sc('1e300', '-1e300', '0', 'inv tint 0')).toMatch(/^#[0-9a-f]{6}$/)
    expect(element('<a:hslClr hue="3000000" sat="1e308" lum="1e308"/>')).toMatch(/^#[0-9a-f]{6}$/)
    // a drawing of Visio mixes its tints with these two, and works on with what they give
    for (const [r, g, b] of [tintRgb([255, 0, 51], 2), shadeRgb([255, 0, 51], 200)]) expect([r <= 255, g, b <= 255 && b >= 0]).toEqual([true, 0, true])
  })

  test('the inverse', () => {
    expect(wrong([['4472C4', 'inv', '#f8ebb3'], ['70AD47', 'inv', '#ecc9f8'], ['808080', 'inv', '#e5e5e5'], ['000000', 'inv', '#ffffff'], ['4472C4', 'inv inv', '#4472c4']])).toEqual([])
  })

  test('the gray of a color has the weights of a gray picture', () => {
    expect(wrong([['FF0000', 'gray', '#363636'], ['9D360E', 'gray', '#494949'], ['70AD47', 'gray', '#999999']])).toEqual([])
  })

  test('percentages with their sign', () => {
    expect(sc('10.0%', '40.0%', '70.0%')).toBe('#59aada')
    expect(element('<a:hslClr hue="7200000" sat="50%" lum="50%"/>')).toBe('#40bf40')
    expect(color('4472C4', '<a:satMod val="50%"/>')).toBe('#647ba4')
    expect(color('4472C4', '<a:lumMod val="12.5%"/>')).toBe('#080e19')
    expect(color('4472C4', '<a:alpha val="50%"/>')).toBe('rgba(68,114,196,0.5)')
  })

  test('a theme gives its colors in any of these ways', () => {
    const theme = parseTheme(
      parseXml(
        '<a:theme xmlns:a="a"><a:themeElements><a:clrScheme name="t"><a:dk2><a:srgbClr/></a:dk2><a:accent1><a:srgbClr val="4F81BD"/></a:accent1><a:accent2><a:scrgbClr r="50000" g="20000" b="10000"/></a:accent2><a:accent3><a:hslClr hue="14400000" sat="50000" lum="40000"/></a:accent3>' +
          '<a:accent4><a:prstClr val="medSeaGreen"/></a:accent4><a:accent5><a:srgbClr val="4472C4"><a:lumMod val="50000"/><a:alpha val="50000"/></a:srgbClr></a:accent5><a:accent6><a:srgbClr val="none"/></a:accent6></a:clrScheme></a:themeElements></a:theme>',
      ),
    )
    expect([1, 2, 3, 4, 5].map((i) => theme.colors[`accent${i}`])).toEqual(['#4f81bd', '#bc7c59', '#333399', '#3cb371', '#203864'])
    // (one that cannot be read, or says nothing: the default)
    expect([theme.colors.accent6, theme.colors.dk2]).toEqual(['#70ad47', '#44546a'])
  })

  test('a style named with a see-through color: its own changes go on from both', () => {
    const ph = (list: string) => element(`<a:schemeClr val="phClr">${mods(list)}</a:schemeClr>`, { phClr: color('4F81BD', mod('alpha', 50000)) })
    expect(ph('')).toBe('rgba(79,129,189,0.5)')
    expect(ph('lumMod 50')).toBe('rgba(37,64,97,0.5)')
    expect(ph('satMod 200 alphaMod 50')).toBe('rgba(24,124,244,0.25)')
  })
})

describe('a saturation past 100 % (#1655)', () => {
  test('is worked with as such, and the color cut before the next change', () => {
    expect(wrong([
      ['9D360E', 'satMod 200', '#e51600'], ['9D360E', 'satMod 200 lumMod 69', '#9e1000'], ['4472C4', 'satMod 200', '#0460ff'], ['4472C4', 'satOff 80', '#0056ff'], ['70AD47', 'satMod 400', '#52ff00'],
      ['FFC000', 'lumMod 50 satMod 300', '#ffa100'], ['4472C4', 'satMod 300 shade 50', '#0037bc'], ['4472C4', 'satMod 300 inv', '#fff600'], ['4472C4', 'satMod 300 satMod 200 satMod 40', '#4d58b3'],
      // the fills of the themes of Office 2007 and 2010
      ['4F81BD', 'tint 50 satMod 300', '#a3c4ff'], ['4F81BD', 'tint 50 shade 100 satMod 350', '#9bc1ff'],
      // one that stays below is the same as before
      ['4472C4', 'satMod 50', '#647ba4'], ['4472C4', 'lumMod 50', '#203864'],
    ])).toEqual([])
    expect(element('<a:scrgbClr r="10000" g="40000" b="70000"><a:satMod val="200000"/></a:scrgbClr>')).toBe('#19baff')
  })

  test('one below 0 gives the opposite color', () => {
    expect(wrong([['4472C4', 'satMod -50', '#a48d64'], ['E0C080', 'satOff -90', '#99a8c7']])).toEqual([])
  })

  test('a luminance past 100 %, too', () => {
    expect(element('<a:hslClr hue="3000000" sat="200000" lum="120000"/>')).toBe('#cceeff')
    expect(element('<a:hslClr hue="3000000" sat="200000" lum="120000"><a:shade val="50000"/></a:hslClr>')).toBe('#95afbc')
  })

  test('a gray that is given a saturation', () => {
    expect(wrong([['808080', 'satOff 30', '#a65a00'], ['808080', 'satOff -30', '#5aa6ff'], ['808080', 'sat 50', '#bf4000'], ['808080', 'satOff 20 lumOff 40 satMod 150', '#ffd943'],
      // as SmartArt turns a gray accent
      ['A5A5A5', 'hueOff 9.0353 satOff 20 lumOff -2.941', '#ae8b45'], ['A5A5A5', 'hueOff 18.0706 satOff 40 lumOff -5.882', '#ab6e00'],
      // one that a change made gray (white, then darker)
      ['4472C4', 'satMod 90 lumMod 200 lumMod 40 satOff -30', '#4785ff'], ['7030A0', 'lumOff 70 lumMod 40', '#666666'], ['4472C4', 'satOff 0 lum 100 lumMod 80', '#cccccc'], ['FFFFFF', 'satOff 40 lumMod 80 gamma', '#e7e7e7'],
      // a factor makes nothing of none
      ['A5A5A5', 'satMod 350', '#a5a5a5'],
    ])).toEqual([])
  })

  test('the hue of a red that was changed is 360°, that of one that was not is 0°', () => {
    expect(wrong([['FF0000', 'hueMod 69', '#ff0000'], ['FF0000', 'lumMod 75 hueMod 69', '#1b00bf'], ['C00000', 'satMod 80 hueMod 69', '#2913ad'], ['C00000', 'lumMod 75 hueMod 150', '#009090']])).toEqual([])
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

  // (Word and Excel draw 138 of the colors measured in PowerPoint, and draw them the same)
  test('a preset name, linear light and a saturation past 100 % there', () => {
    const fills = ['<a:prstClr val="mediumOrchid"/>', '<a:scrgbClr r="10000" g="40000" b="70000"/>', '<a:srgbClr val="4472C4"><a:inv/></a:srgbClr>', '<a:schemeClr val="accent1"><a:lumMod val="50000"/><a:satMod val="200000"/></a:schemeClr>', '<a:srgbClr val="70AD47"><a:satMod val="400000"/></a:srgbClr>']
    const own = (c: string) => spPr.replace(/<a:solidFill>.*<\/a:solidFill>/, `<a:solidFill>${c}</a:solidFill>`)
    const sheet = fills.map((c) => sheetElements(new Map(), theme).read(parseXml(`<sp><nvSpPr><cNvPr id="1"/></nvSpPr><spPr xmlns:a="a">${own(c)}</spPr></sp>`))[0])
    const word = fills.map((c) => wordElements(parseXml(`<wsp><cNvPr id="1"/><spPr xmlns:a="a">${own(c)}</spPr></wsp>`), new Map(), theme, (b) => b).els[0])
    for (const els of [sheet, word]) expect(els.map((e) => (e?.t === 'shape' && e.fill?.t === 'solid' ? e.fill.c : ''))).toEqual(['#ba55d3', '#59aada', '#f8ebb3', '#bf0000', '#52ff00'])
  })

  test('a color of a cell is not a DrawingML color', () => {
    expect(sheetColor({ n: 'color', a: { theme: '4' }, c: [], t: '' }, theme)).toBe('#ff0000')
  })
})

test('a cell in a color of a theme that gives it in one of these ways, and what copies of a room compare (#1751)', async () => {
  const open = async (accent: string) => {
    const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    const styles = `<styleSheet xmlns="${NS}"><fonts><font><sz val="11"/><name val="Calibri"/></font></fonts><fills><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor theme="4"/></patternFill></fill></fills><borders><border/></borders><cellStyleXfs><xf/></cellStyleXfs><cellXfs><xf/><xf fillId="2" applyFill="1"/></cellXfs></styleSheet>`
    const theme = `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:themeElements><a:clrScheme name="t"><a:accent1>${accent}</a:accent1></a:clrScheme></a:themeElements></a:theme>`
    const o = await openBook(
      await book({
        sheets: [{ name: 'A', rows: rows([[{ s: 1, v: 1 }]]) }],
        styles,
        parts: { 'xl/theme/theme1.xml': theme },
        types: '<Override PartName="/xl/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
        rels: '<Relationship Id="rIdT" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>',
      }),
    )
    return { fill: o.info.xlsx.styles[1].background, digest: await o.engine.call('collab.digest', []) }
  }
  // (as Excel fills them)
  const all = await Promise.all(['<a:srgbClr val="4472C4"/>', '<a:scrgbClr r="50000" g="20000" b="10000"/>', '<a:prstClr val="navy"/>', '<a:srgbClr val="4472C4"><a:lumMod val="50000"/></a:srgbClr>'].map(open))
  expect(all.map((x) => x.fill)).toEqual(['#4472c4', '#bc7c59', '#000080', '#203864'])
  // the color is part of what is compared: a copy that reads the theme otherwise has to say so (`OPS_REV`)
  expect(new Set(all.map((x) => x.digest)).size).toBe(4)
})
