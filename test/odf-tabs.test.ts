// Tab stops of an OpenDocument presentation.
import { describe, expect, test } from 'bun:test'
import { convertFlatOdf } from '../src/core/legacy'
import type { SlideModel } from '../src/core/pptx/types'
import { Engine } from '../src/core/worker/engine'

const NS = ['office:office', 'style:style', 'text:text', 'draw:drawing', 'svg:svg-compatible', 'fo:xsl-fo-compatible', 'presentation:presentation', 'config:config']
  .map((n) => `xmlns:${n.split(':')[0]}="urn:oasis:names:tc:opendocument:xmlns:${n.split(':')[1]}:1.0"`)
  .join(' ')

const stops = (inner: string) => `<style:tab-stops>${inner}</style:tab-stops>`
const stop = (pos: string, type?: string) => `<style:tab-stop style:position="${pos}"${type ? ` style:type="${type}"` : ''}/>`
const style = (name: string, props: string, attrs = '') => `<style:style style:name="${name}" style:family="paragraph"><style:paragraph-properties ${attrs}>${props}</style:paragraph-properties></style:style>`

const fodp = (auto: string, box: string, settings = '') =>
  `<?xml version="1.0"?><office:document ${NS} office:mimetype="application/vnd.oasis.opendocument.presentation">${settings}<office:automatic-styles>${auto}</office:automatic-styles>` +
  `<office:body><office:presentation><draw:page><draw:frame svg:x="1cm" svg:y="1cm" svg:width="20cm" svg:height="15cm"><draw:text-box>${box}</draw:text-box></draw:frame></draw:page></office:presentation></office:body></office:document>`

async function paras(src: string) {
  const engine = new Engine(() => {})
  await engine.open(new Blob([src]), { name: 'a.fodp' })
  const slide = (await engine.call('pptx.slide', [0])) as SlideModel
  return slide.els.flatMap((e) => (e.t === 'shape' ? (e.text?.paras ?? []) : []))
}
const px = (cm: number) => Math.round((cm / 2.54) * 96)
const tabs = (p: { tabs?: { pos: number; a: string }[] }) => p.tabs?.map((t) => [Math.round(t.pos), t.a])

describe('odp: tab stops (#1342)', () => {
  const p = '<text:p text:style-name="P1">a<text:tab/>b<text:tab/>c</text:p>'
  const two = stops(stop('16.51cm', 'right') + stop('7.62cm'))

  test('the stops of a paragraph, in order, with their kind', async () => {
    const [one] = await paras(fodp(style('P1', two), p))
    expect(tabs(one)).toEqual([[px(7.62), 'left'], [px(16.51), 'right']])
  })

  test('counted from the indent, unless the file says otherwise', async () => {
    const auto = style('P1', stops(stop('2cm', 'char')), 'fo:margin-left="1cm"')
    expect(tabs((await paras(fodp(auto, p)))[0])).toEqual([[px(3), 'decimal']])
    const settings = '<office:settings><config:config-item-set config:name="ooo:configuration-settings"><config:config-item config:name="TabsRelativeToIndent" config:type="boolean">false</config:config-item></config:config-item-set></office:settings>'
    expect(tabs((await paras(fodp(auto, p, settings)))[0])).toEqual([[px(2), 'decimal']])
  })

  test('the distance of the default stops', async () => {
    const [one] = await paras(fodp(style('P1', '', 'style:tab-stop-distance="2cm"'), p))
    expect(Math.round(one.tabDef!)).toBe(px(2))
  })

  test('hostile stops', async () => {
    const many = stops(stop('1e308cm') + stop('-5cm') + stop('x') + stop('1cm').repeat(100_000))
    const got = await convertFlatOdf(new TextEncoder().encode(fodp(style('P1', many, 'style:tab-stop-distance="1e308cm"'), p.repeat(50))))
    expect(got.file.size).toBeLessThan(200_000)
  })
})

test('a style of very many stops, used very often, is read once', async () => {
  const ns = ['office:office', 'style:style', 'text:text', 'draw:drawing', 'svg:svg-compatible'].map((n) => `xmlns:${n.split(':')[0]}="urn:oasis:names:tc:opendocument:xmlns:${n.split(':')[1]}:1.0"`).join(' ')
  const src =
    `<?xml version="1.0"?><office:document ${ns} office:mimetype="application/vnd.oasis.opendocument.presentation"><office:automatic-styles><style:style style:name="P" style:family="paragraph"><style:paragraph-properties><style:tab-stops>${'<style:tab-stop style:position="1cm"/>'.repeat(20000)}</style:tab-stops></style:paragraph-properties></style:style></office:automatic-styles>` +
    `<office:body><office:presentation><draw:page><draw:frame svg:width="10cm" svg:height="10cm"><draw:text-box>${'<text:p text:style-name="P">a</text:p>'.repeat(1000)}</draw:text-box></draw:frame></draw:page></office:presentation></office:body></office:document>`
  const { convertFlatOdf } = await import('../src/core/legacy')
  await convertFlatOdf(new TextEncoder().encode(src))
}, 3000)
