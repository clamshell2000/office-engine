/** Documents with floating objects, as Word writes their anchors: for the tests of where they stand (PDF and screen) */
import type { DocxParts } from './docx-builder'
import { EMU_CM, geom, ln, pic, redBlue, solid, txbx, wsp } from './shapes-fixtures'

const PICTURE = 'http://schemas.openxmlformats.org/drawingml/2006/picture'
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape'
const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup'
const C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const emu = (cm: number) => Math.round(cm * EMU_CM)

/** lengths are cm */
export interface Anchor {
  w: number
  h: number
  hRel?: string
  x?: number
  hAlign?: string
  vRel?: string
  y?: number
  vAlign?: string
  behind?: boolean
  /** the wrap element (default: none, over or behind the text) */
  wrap?: string
  inCell?: boolean
  rot?: number
  /** how high it stands over other floats (`relativeHeight`) */
  z?: number
  /** its height as a share of the page's (`wp14:sizeRelV`) */
  share?: number
}

/** a floating drawing around `data` (the `a:graphicData`) */
export const anchor = (data: string, { w, h, hRel = 'column', x = 0, hAlign, vRel = 'paragraph', y = 0, vAlign, behind, wrap = '<wp:wrapNone/>', inCell = true, z, share }: Anchor) =>
  `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0"${z === undefined ? '' : ` relativeHeight="${z}"`} behindDoc="${behind ? 1 : 0}" layoutInCell="${inCell ? 1 : 0}"><wp:positionH relativeFrom="${hRel}">${hAlign ? `<wp:align>${hAlign}</wp:align>` : `<wp:posOffset>${emu(x)}</wp:posOffset>`}</wp:positionH><wp:positionV relativeFrom="${vRel}">${vAlign ? `<wp:align>${vAlign}</wp:align>` : `<wp:posOffset>${emu(y)}</wp:posOffset>`}</wp:positionV><wp:extent cx="${emu(w)}" cy="${emu(h)}"/>${wrap}<wp:docPr id="1" name="F" descr="float"/><a:graphic>${data}</a:graphic>${share ? `<wp14:sizeRelV xmlns:wp14="http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing" relativeFrom="page"><wp14:pctHeight>${share * 100000}</wp14:pctHeight></wp14:sizeRelV>` : ''}</wp:anchor></w:drawing></w:r>`

const data = (uri: string, inner: string) => `<a:graphicData uri="${uri}">${inner}</a:graphicData>`

export const floatPicture = (a: Anchor, crop = '') =>
  anchor(data(PICTURE, pic(emu(a.w), emu(a.h), a.rot ? geom('rect') : undefined, '', crop).replace('<a:xfrm>', a.rot ? `<a:xfrm rot="${a.rot * 60000}">` : '<a:xfrm>')), a)

/** `grow`: as high as its text; or what its `wps:bodyPr` holds */
export const floatBox = (a: Anchor, lines: string[], grow: boolean | string = false, prst = 'rect', color = 'FFFFCC') =>
  anchor(data(WPS, wsp(geom(prst) + solid(color) + ln('000000'), txbx(...lines), grow ? `<wps:bodyPr>${grow === true ? '<a:spAutoFit/>' : grow}</wps:bodyPr>` : '<wps:bodyPr/>')), a)

export const floatShape = (a: Anchor, prst = 'ellipse', color = '99CCFF') => anchor(data(WPS, wsp(geom(prst) + solid(color) + ln('000000'))), a)

export const floatGroup = (a: Anchor) => {
  const [cx, cy] = [emu(a.w), emu(a.h)]
  const part = (x: number) => `<wps:wsp xmlns:wps="${WPS}"><wps:spPr><a:xfrm><a:off x="${x}" y="0"/><a:ext cx="${cx / 2}" cy="${cy}"/></a:xfrm>${geom('rect') + solid('CCFFCC')}</wps:spPr><wps:bodyPr/></wps:wsp>`
  return anchor(data(WPG, `<wpg:wgp xmlns:wpg="${WPG}"><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/><a:chOff x="0" y="0"/><a:chExt cx="${cx}" cy="${cy}"/></a:xfrm></wpg:grpSpPr>${part(0)}${part(cx / 2)}</wpg:wgp>`), a)
}

export const floatChart = (a: Anchor) => anchor(data(C, `<c:chart xmlns:c="${C}" r:id="rChart"/>`), a)

/** WordArt of a watermark, placed by a VML style (lengths cm) */
export const floatArt = (text: string, w: number, h: number, x: number, y: number) =>
  `<w:r><w:pict xmlns:o="urn:schemas-microsoft-com:office:office"><v:shape id="PowerPlusWaterMarkObject1" type="#_x0000_t136" style="position:absolute;margin-left:${x}cm;margin-top:${y}cm;width:${w}cm;height:${h}cm;z-index:-251654144;mso-position-horizontal-relative:page;mso-position-vertical-relative:page" fillcolor="silver"><v:textpath style="font-family:&quot;Line Test&quot;;font-size:1pt" string="${text}"/></v:shape></w:pict></w:r>`

/** the parts the floats name: the picture, and a chart */
export async function floatParts(): Promise<DocxParts> {
  const rb = await redBlue()
  const chart = `<c:chartSpace xmlns:c="${C}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><c:chart><c:plotArea><c:barChart><c:barDir val="col"/><c:ser><c:idx val="0"/><c:val><c:numLit><c:pt idx="0"><c:v>3</c:v></c:pt></c:numLit></c:val></c:ser><c:axId val="1"/><c:axId val="2"/></c:barChart></c:plotArea></c:chart></c:chartSpace>`
  return {
    files: { ...rb.files, 'word/charts/chart1.xml': chart },
    rels: `${rb.rels}<Relationship Id="rChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/>`,
    types: `${rb.types}<Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`,
  }
}
