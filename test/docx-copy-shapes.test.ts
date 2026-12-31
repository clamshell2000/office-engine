/** A shape copied in a document is pasted as a second one (rectangles, arrows, lines, groups), with ids of its own */
import { afterEach, expect, test } from 'bun:test'
import { bareDocx, para } from './docx-builder'
import { clients, openBlob, p, run } from './docx-holds'
import { problems } from './docx-valid'

afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

const WP = 'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"'
const A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
const V = 'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"'
const URI = 'http://schemas.microsoft.com/office/word/2010/'
const FILL = '<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>'
const wsp = (geom: string, id = '') =>
  `<wps:wsp>${id && `<wps:cNvPr id="${id}" name="s${id}"/>`}<wps:cNvSpPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="500000" cy="300000"/></a:xfrm><a:prstGeom prst="${geom}"><a:avLst/></a:prstGeom>${FILL}<a:ln w="12700">${FILL}</a:ln></wps:spPr><wps:bodyPr/></wps:wsp>`
const drawing = (kind: string, inside: string) =>
  `<w:drawing><wp:inline ${WP}><wp:extent cx="500000" cy="300000"/><wp:docPr id="1" name="Shape 1"/><a:graphic ${A}><a:graphicData uri="${URI}${kind}" xmlns:wps="${URI}wordprocessingShape" xmlns:wpg="${URI}wordprocessingGroup">${inside}</a:graphicData></a:graphic></wp:inline></w:drawing>`
const shape = (geom: string) => drawing('wordprocessingShape', wsp(geom))
const GROUP = `<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="500000" cy="300000"/><a:chOff x="0" y="0"/><a:chExt cx="500000" cy="300000"/></a:xfrm></wpg:grpSpPr>${wsp('rect', '5')}${wsp('ellipse', '6')}</wpg:wgp>`
const TYPE = '<v:shapetype id="_x0000_t13" coordsize="21600,21600" o:spt="13" path="m0,0l21600,10800,0,21600xe"/>'
const VML = `<w:pict ${V}>${TYPE}<v:shape id="_x0000_s1026" o:spid="_x0000_s1026" type="#_x0000_t13" style="width:40pt;height:20pt" fillcolor="red"/></w:pict>`
const SHAPES = {
  'a rectangle': shape('rect'),
  'an arrow': shape('rightArrow'),
  'a line': shape('line'),
  'a group': drawing('wordprocessingGroup', GROUP),
  'a VML rectangle': `<w:pict ${V}><v:rect id="r1" style="width:40pt;height:20pt" fillcolor="red"/></w:pict>`,
  'a VML shape of a type': VML,
  'a shape with a fallback': `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:wps="${URI}wordprocessingShape" Requires="wps">${shape('rect')}</mc:Choice><mc:Fallback>${VML}</mc:Fallback></mc:AlternateContent>`,
}

async function open(body: string, parts = {}) {
  const d = await openBlob(await bareDocx(body, parts))
  const data = new Map<string, string>()
  const clip = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
  const copy = (cut = false) => {
    const sel = d.sel(0, d.end())
    d.ed.input.lastSel = sel
    d.ed.copy(sel, clip, cut)
    return d.settle()
  }
  const paste = async () => {
    const at = d.sel(d.end(1), d.end(1), 1)
    d.ed.input.lastSel = at
    d.ed.pasteRich(at, clip)
    await d.settle()
  }
  const save = async () => {
    const blob = (await d.client.call('save')) as Blob
    const { ZipArchive } = await import('../src/core/zip')
    const { BlobSource } = await import('../src/core/source')
    const xml = await (await ZipArchive.open(new BlobSource(blob))).text('word/document.xml')
    expect(problems(xml)).toEqual([])
    return { blob, xml }
  }
  return { ...d, copy, paste, save }
}
const shapes = (runs: { t: string; w?: number }[]) => runs.filter((r) => r.t === 'shape' && r.w).length
const all = (xml: string, re: RegExp) => [...xml.matchAll(re)].map((m) => m[1])
const distinct = (ids: string[]) => expect(new Set(ids).size).toBe(ids.length)

for (const [name, xml] of Object.entries(SHAPES))
  test(`${name} copied and pasted twice: three, each with its own id; undone, one`, async () => {
    const d = await open(p(run('See '), `<w:r>${xml}</w:r>`) + para('End'))
    const was = (await d.save()).xml
    await d.copy()
    await d.paste()
    await d.paste()
    expect(shapes(d.para(1).runs)).toBe(2)
    const now = await d.save()
    const n = (re: RegExp) => (now.xml.match(re) ?? []).length
    expect(n(/<wp:docPr |<w:pict /g)).toBe(3 * xml.match(/<wp:docPr |<w:pict /g)!.length)
    distinct(all(now.xml, /<wp:docPr id="(\d+)"/g))
    distinct(all(now.xml, /<v:(?:shape|rect) id="([^"]+)"/g))
    distinct(all(now.xml, / o:spid="([^"]+)"/g))
    // (what a shape says its type is, is there)
    for (const type of all(now.xml, / type="#([^"]+)"/g)) expect(now.xml).toContain(`<v:shapetype id="${type}"`)
    const again = await openBlob(now.blob)
    expect([0, 1].map((i) => shapes(again.para(i).runs))).toEqual([1, 2])
    d.ed.undo()
    d.ed.undo()
    await d.settle()
    expect((await d.save()).xml).toBe(was)
  })

test('a shape cut and pasted a second time is there twice', async () => {
  const d = await open(p(run('See '), `<w:r>${SHAPES['an arrow']}</w:r>`) + para('End'))
  await d.copy(true)
  await d.paste()
  await d.paste()
  expect([0, 1].map((i) => shapes(d.para(i).runs))).toEqual([0, 2])
  distinct(all((await d.save()).xml, /<wp:docPr id="(\d+)"/g))
})

const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const CHART = {
  files: { 'word/charts/chart1.xml': `<c:chartSpace xmlns:c="${C}"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser></c:barChart></c:plotArea></c:chart></c:chartSpace>` },
  rels: `<Relationship Id="rIdC" Type="${R}/chart" Target="charts/chart1.xml"/>`,
  types: '<Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>',
}
const FRAME = `<wpg:graphicFrame><wpg:cNvPr id="7" name="c"/><wpg:cNvFrPr/><wpg:xfrm><a:off x="0" y="0"/><a:ext cx="500000" cy="300000"/></wpg:xfrm><a:graphic><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" xmlns:r="${R}" r:id="rIdC"/></a:graphicData></a:graphic></wpg:graphicFrame>`
for (const [name, xml] of [
  ['a chart', `<w:drawing><wp:inline ${WP}><wp:extent cx="500000" cy="300000"/><wp:docPr id="1" name="c"/><a:graphic ${A}><a:graphicData uri="${C}"><c:chart xmlns:c="${C}" xmlns:r="${R}" r:id="rIdC"/></a:graphicData></a:graphic></wp:inline></w:drawing>`],
  ['a group with a chart in it', drawing('wordprocessingGroup', GROUP.replace('</wpg:wgp>', `${FRAME}</wpg:wgp>`))],
])
  test(`${name} is still left out of a copy`, async () => {
    const d = await open(p(run('See '), `<w:r>${xml}</w:r>`) + para('End'), CHART)
    await d.copy()
    await d.paste()
    expect(d.text(1)).toBe('EndSee ')
    expect((await d.save()).xml.match(/<c:chart /g)).toHaveLength(1)
  })
