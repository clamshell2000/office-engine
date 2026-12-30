/** a workbook with checkboxes, as Excel writes one: the bag part, and formats that name its complement */
import { XF_COMPLEMENT_URI } from '../src/core/xlsx/checkbox'
import { type BookSpec } from './xlsx-builder'

const XFPB = 'http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag'
const BAG_REL = 'http://schemas.microsoft.com/office/2022/11/relationships/FeaturePropertyBag'
const BAG_TYPE = 'application/vnd.ms-excel.featurepropertybag+xml'
const BAG_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<FeaturePropertyBags xmlns="${XFPB}"><bag type="Checkbox"/><bag type="XFControls"><bagId k="CellControl">0</bagId></bag><bag type="XFComplement"><bagId k="XFControls">1</bagId></bag><bag type="XFComplements" extRef="XFComplementsMapperExtRef"><a k="MappedFeaturePropertyBags"><bagId>2</bagId></a></bag></FeaturePropertyBags>`
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const BOX = `<extLst><ext uri="${XF_COMPLEMENT_URI}" xmlns:xfpb="${XFPB}"><xfpb:xfComplement i="0"/></ext></extLst>`
// (the ids every format of a file Excel writes has)
const IDS = 'numFmtId="0" fontId="0" fillId="0" borderId="0"'
/** formats: 0 plain, 1 checkbox, 2 checkbox of an unlocked cell */
export const BOX_STYLES =
  `<styleSheet xmlns="${NS}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill/></fills><borders count="1"><border/></borders>` +
  `<cellXfs count="3"><xf ${IDS}/><xf ${IDS}>${BOX}</xf><xf ${IDS} applyProtection="1"><protection locked="0"/>${BOX}</xf></cellXfs></styleSheet>`

const text = (ref: string, t: string) => `<c r="${ref}" t="inlineStr"><is><t>${t}</t></is></c>`
const box = (ref: string, on: boolean, f = '') => `<c r="${ref}" s="1" t="b">${f}<v>${on ? 1 : 0}</v></c>`

/** B2:B4 ticked, not, ticked; B5 a formula's box; B6 a text in a checkbox's format; B7 counts the ticked ones; B8 an empty box */
export function checks(extra: Partial<BookSpec> = {}): BookSpec {
  const cells = [
    [text('A1', 'Task'), text('B1', 'Done')],
    [text('A2', 'one'), box('B2', true)],
    [text('A3', 'two'), box('B3', false)],
    [text('A4', 'three'), box('B4', true)],
    [text('A5', 'sum'), box('B5', false, '<f>B3</f>')],
    [text('A6', 'note'), `<c r="B6" s="1" t="inlineStr"><is><t>n/a</t></is></c>`],
    [text('A7', 'ticked'), '<c r="B7"><f>COUNTIF(B2:B4,TRUE)</f><v>2</v></c>'],
    [text('A8', 'empty'), '<c r="B8" s="1"/>'],
  ]
  return {
    styles: BOX_STYLES,
    rels: `<Relationship Id="rIdBag" Type="${BAG_REL}" Target="featurePropertyBag/featurePropertyBag.xml"/>`,
    types: `<Override PartName="/xl/featurePropertyBag/featurePropertyBag.xml" ContentType="${BAG_TYPE}"/>`,
    parts: { 'xl/featurePropertyBag/featurePropertyBag.xml': BAG_XML },
    sheets: [{ name: 'S', rows: cells.map((c, i) => `<row r="${i + 1}">${c.join('')}</row>`).join('') }],
    ...extra,
  }
}
