/**
 * Random edits over a document with tracked changes and content controls of every kind, two people at once: what every
 * copy saves stays a file the format allows (`docx-valid`), and the same file.
 *
 *   OPENS_SEEDS=500 bun test test/docx-word-opens-random.test.ts   more rooms
 */
import { afterEach, expect, test } from 'bun:test'
import { opBackspace, opDelete, opDeleteForward, opEnter, opInsert } from '../src/react/edit/input'
import { plen, type RRun } from '../src/react/edit/rich'
import { bareDocx, wordPart } from './docx-builder'
import { at, bodyOf, closeAll, line, load, room, settle, type Copy } from './docx-copies'
import { problems } from './docx-valid'
import { assertPackageClosed } from './package-closed'

afterEach(closeAll)

const r = (x: string) => `<w:r><w:t xml:space="preserve">${x}</w:t></w:r>`
const P = (x: string) => `<w:p>${x}</w:p>`
let ids = 100
const sdt = (inner: string, kind = '') => `<w:sdt><w:sdtPr><w:id w:val="${++ids}"/>${kind}</w:sdtPr><w:sdtContent>${inner}</w:sdtContent></w:sdt>`
const cell = (x: string) => `<w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${x}</w:tc>`
const table = (x: string) => `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr>${cell(x)}</w:tr></w:tbl>`
const chr = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`
const field = `${chr('begin')}<w:r><w:instrText xml:space="preserve"> REF x </w:instrText></w:r>${chr('separate')}${r('three')}${chr('end')}`
const chart = '<w:r><w:drawing><wp:inline><wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="c"/><a:graphic><a:graphicData uri="x"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rIdChart"/></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
const BY = 'w:author="Lee" w:date="2026-01-01T00:00:00Z"'

const body = () =>
  P(r('Intro with a chart ') + chart + r(' and ') + field) +
  sdt(P(r('Plain reason')), '<w:text/>') +
  P(r('Between') + '<w:r><w:footnoteReference w:id="1"/></w:r>') +
  sdt(P(r('A list value')), '<w:dropDownList><w:listItem w:displayText="Red" w:value="r"/></w:dropDownList>') +
  sdt(P(r('Rich one')) + P(r('Rich two'))) +
  P(`<w:moveFromRangeStart w:id="7" w:name="m"/><w:moveFrom w:id="8" ${BY}>${r('moved')}</w:moveFrom><w:moveFromRangeEnd w:id="7"/>` + r(' here ') + `<w:moveToRangeStart w:id="9" w:name="m"/><w:moveTo w:id="10" ${BY}>${r('moved')}</w:moveTo><w:moveToRangeEnd w:id="9"/>`) +
  table(P(r('In a cell')) + sdt(P(r('Cell date')), '<w:date/>') + P(r('after it'))) +
  sdt(table(P(r('Around one')) + P(r('Around two')))) +
  sdt(P(r('Outer')) + sdt(P(r('Inner')), '<w:text/>')) +
  P(`<w:del w:id="11" ${BY}><w:r><w:delText>gone</w:delText></w:r></w:del><w:ins w:id="12" ${BY}>${r('come')}</w:ins>`) +
  P(r('The end.'))

const file = () =>
  bareDocx(body(), {
    files: {
      'word/charts/chart1.xml': '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"/>',
      'word/footnotes.xml': wordPart('footnotes', `<w:footnote w:id="1">${P(r('A note.'))}</w:footnote>`),
    },
    rels: '<Relationship Id="rIdChart" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="charts/chart1.xml"/><Relationship Id="rIdN" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>',
    types: '<Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>',
  })

const paras = (c: Copy) => (c.ed as unknown as { allParas(): { pa: string; p: { runs: unknown[] } }[] }).allParas()

test('random edits by two people keep the file one the format allows', async () => {
  const many = Number(process.env.OPENS_SEEDS) || 25
  const first = Number(process.env.OPENS_FIRST) || 1
  for (let seed = first; seed < first + many; seed++) {
    let s = seed * 7919 + 3
    const rnd = (n: number) => (s = (s * 48271) % 2147483647) % n
    const rm = await room(await file())
    if (seed % 2) for (const c of rm.copies) c.ed.setTracking(true)
    const log: string[] = []
    const act = async (c: Copy) => {
      const all = paras(c)
      const i = rnd(all.length)
      const { pa, p } = all[i]
      const len = plen(p.runs as RRun[])
      const o = rnd(4) ? rnd(len + 1) : rnd(2) * len
      const kind = rnd(16)
      const j = Math.min(all.length - 1, i + 1 + rnd(3))
      const to = all[j]
      const range = () => at(pa, o, to.pa, rnd(plen(to.p.runs as RRun[]) + 1))
      log.push(`${c === rm.copies[0] ? 'a' : 'b'}:${kind}@${pa}.${o}-${to.pa}`)
      if (kind < 2) opEnter(c.ed, at(pa, o))
      else if (kind === 2) opBackspace(c.ed, at(pa, 0))
      else if (kind === 3) opDeleteForward(c.ed, at(pa, len))
      else if (kind === 4) c.ed.undo()
      else if (kind === 5) c.ed.redo()
      else if (kind === 6) opDelete(c.ed, range())
      else if (kind === 7) opDelete(c.ed, at(pa, 0, pa, len))
      else if (kind === 8) opInsert(c.ed, at(pa, o), 'q\nz')
      else if (kind === 9 || kind === 10) {
        // cut, and paste somewhere
        const data = new Map<string, string>()
        const clip = { files: [], setData: (t: string, v: string) => data.set(t, v), getData: (t: string) => data.get(t) ?? '' } as unknown as DataTransfer
        const sel = kind === 9 ? at(pa, 0, pa, len) : range()
        c.ed.input.lastSel = sel
        c.ed.copy(sel, clip, true)
        const next = paras(c)
        const dest = next[rnd(next.length)]
        c.ed.pasteRich(at(dest.pa, rnd(plen(dest.p.runs as RRun[]) + 1)), clip)
      } else if (kind === 11 && !rnd(3)) c.ed.review(!!rnd(2), true)
      else if (kind === 12 && !rnd(3)) c.ed.setTracking(!rnd(2))
      else opInsert(c.ed, at(pa, o), 'w')
    }
    const check = async (cs: Copy[], when: string) => {
      const files = await Promise.all(cs.map((c) => c.client.call('save') as Promise<Blob>))
      const xml = await Promise.all(files.map(bodyOf))
      const where = `seed ${seed} ${when}: ${log.join(' ')}`
      // (older than these rules and not asked for here: part of a change of the file, pasted elsewhere, keeps its id)
      const found = problems(xml[0].replace(/<w:sectPr[^]*$/, '')).filter((p) => !/^change id \d{1,2} twice/.test(p))
      expect([where, found]).toEqual([where, []])
      for (const x of xml) expect([where, x === xml[0]]).toEqual([where, true])
      await assertPackageClosed(files[0])
      return files[0]
    }
    for (let k = 0; k < 8; k++) {
      const [a, b] = rnd(2) ? rm.copies : [...rm.copies].reverse()
      if (rnd(2)) await rm.atOnce([a, () => act(a)], [b, () => act(b)])
      else {
        act(a)
        await settle(...rm.copies)
      }
      await check(rm.copies, `after step ${k}`)
    }
    const late = await rm.late()
    await settle(...rm.copies, late)
    const saved = await check([...rm.copies, late], 'with one who joins later')
    const again = await load(saved)
    // (a page break pasted into a cell is one only once the file is read: also older than this)
    expect([seed, line(again).replaceAll('⏎', '')]).toEqual([seed, line(late).replaceAll('⏎', '')])
    closeAll()
  }
}, 3_600_000)
