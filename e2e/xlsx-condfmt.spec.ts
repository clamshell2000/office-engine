import { describe, expect, test } from 'bun:test'
import { book, rows } from '../test/xlsx-builder'
import { useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const STYLES =
  `<styleSheet xmlns="${NS}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="1"><fill><patternFill patternType="none"/></fill></fills>` +
  '<borders count="1"><border/></borders><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellXfs>' +
  '<dxfs count="1"><dxf><font><color rgb="FF9C0006"/></font><fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf></dxfs></styleSheet>'

const cfvo = '<cfvo type="min"/><cfvo type="max"/>'
const cf = (sqref: string, rule: string) => `<conditionalFormatting sqref="${sqref}">${rule}</conditionalFormatting>`
/** A: over 25 is pink; B: white to red; C: a bar; D: traffic lights; E: pink on even rows, whether a cell is there or not */
const TAIL =
  cf('A1:A4', '<cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>25</formula></cfRule>') +
  cf('B1:B4', `<cfRule type="colorScale" priority="2"><colorScale>${cfvo}<color rgb="FFFFFFFF"/><color rgb="FFFF0000"/></colorScale></cfRule>`) +
  cf('C1:C4', `<cfRule type="dataBar" priority="3"><dataBar minLength="0" maxLength="100">${cfvo}<color rgb="FF638EC6"/></dataBar></cfRule>`) +
  cf('D1:D4', '<cfRule type="iconSet" priority="4"><iconSet iconSet="3TrafficLights1"><cfvo type="percent" val="0"/><cfvo type="percent" val="33"/><cfvo type="percent" val="67"/></iconSet></cfRule>') +
  cf('E1:E6', '<cfRule type="expression" dxfId="0" priority="5"><formula>MOD(ROW(),2)=0</formula></cfRule>')

async function open() {
  const grid = [0, 20, 30, 40].map((v) => [v, v, v, v])
  const blob = await book({ styles: STYLES, sheets: [{ name: 'S', rows: rows(grid), tail: TAIL }] })
  const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
  return viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'rules.xlsx', editable: true, onSave: true })
}

/** what each cell (A1…E6) is painted with */
const painted = (v: Viewer) =>
  v.page.evaluate(() => {
    const out: Record<string, { fill: string; color: string; bar?: number; icon?: string; dot?: string }> = {}
    for (const el of document.querySelectorAll<HTMLElement>('.de-cell')) {
      const name = String.fromCharCode(63 + Number(el.getAttribute('aria-colindex'))) + (Number(el.getAttribute('aria-rowindex')) - 1)
      const bar = el.querySelector('.de-cf-bar')
      const icon = el.querySelector('.de-cf-icon')
      const s = getComputedStyle(el)
      out[name] = {
        fill: s.backgroundColor,
        color: s.color,
        ...(bar ? { bar: Math.round((bar.getBoundingClientRect().width / bar.parentElement!.getBoundingClientRect().width) * 100) } : {}),
        ...(icon ? { icon: icon.getAttribute('aria-label')!, dot: icon.querySelector('path')!.getAttribute('fill')! } : {}),
      }
    }
    return out
  })

const PINK = 'rgb(255, 199, 206)'
const NONE = 'rgba(0, 0, 0, 0)'

/** the color of the pixel at the middle height, `x` of the way across the cell at (row, column) of the grid */
async function pixel(v: Viewer, ref: string, x: number): Promise<number[]> {
  const col = ref.charCodeAt(0) - 63
  const row = Number(ref.slice(1)) + 1
  const box = (await v.page.locator(`.de-cell[aria-rowindex="${row}"][aria-colindex="${col}"]`).boundingBox())!
  const shot = await v.page.screenshot({ clip: { x: Math.floor(box.x + box.width * x), y: Math.floor(box.y + box.height / 2), width: 1, height: 1 } })
  return v.page.evaluate(async (b64) => {
    const image = await createImageBitmap(await (await fetch(`data:image/png;base64,${b64}`)).blob())
    const g = new OffscreenCanvas(1, 1).getContext('2d')!
    g.drawImage(image, 0, 0)
    return [...g.getImageData(0, 0, 1, 1).data].slice(0, 3)
  }, shot.toString('base64'))
}

describe('xlsx: conditional formats', () => {
  test('icons only, none for 0: the cell looks empty, its value is in the formula bar (#1601)', async () => {
    const rule =
      '<x14:cfRule type="iconSet" priority="1" id="{22614FA3-6814-43BC-85E4-CF5B29361B41}"><x14:iconSet showValue="0" custom="1"><x14:cfvo type="percent"><xm:f>0</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>-1</xm:f></x14:cfvo><x14:cfvo type="num"><xm:f>1</xm:f></x14:cfvo>' +
      '<x14:cfIcon iconSet="NoIcons" iconId="0"/><x14:cfIcon iconSet="NoIcons" iconId="0"/><x14:cfIcon iconSet="3Flags" iconId="0"/></x14:iconSet></x14:cfRule><xm:sqref>A1:A3</xm:sqref>'
    const tail =
      '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"><x14:conditionalFormattings>' +
      `<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${rule}</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>`
    const blob = await book({ sheets: [{ name: 'S', rows: rows([[1, 'Bolt'], [0, 'Nut'], [0, 'Washer']]), tail }] })
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${Buffer.from(await blob.arrayBuffer()).toString('base64')}`, name: 'flags.xlsx', editable: true })
    await v.page.waitForSelector('.de-cf-icon')
    /** the width of the value as it is seen (the text for a screen reader is one pixel wide) */
    const seen = (row: number) => v.page.locator(`.de-cell[aria-rowindex="${row + 1}"][aria-colindex="2"] span`).evaluateAll((all) => Math.max(0, ...all.map((e) => e.getBoundingClientRect().width)) > 2)
    expect([await v.page.locator('.de-cf-icon').count(), await seen(2), await seen(3)]).toEqual([1, false, false])
    await v.clickCell('A2')
    await v.page.waitForFunction(() => (document.querySelector('.de-fx-input') as HTMLTextAreaElement).value === '0')
    // typed, the flag comes; the other way round it goes, and the number does not come back
    await v.page.keyboard.type('1')
    await v.page.keyboard.press('Enter')
    await v.page.waitForFunction(() => document.querySelectorAll('.de-cf-icon').length === 2)
    await v.clickCell('A1')
    await v.page.keyboard.type('0')
    await v.page.keyboard.press('Enter')
    await v.page.waitForFunction(() => document.querySelectorAll('.de-cf-icon').length === 1)
    expect(await seen(1)).toBe(false)
    expect(v.errors).toEqual([])
  })

  test('a highlight, a color scale, a data bar, an icon set and a formula on empty cells are drawn; typing changes them', async () => {
    const v = await open()
    await v.page.waitForSelector('.de-cf-icon')
    let p = await painted(v)
    expect([p.A1.fill, p.A2.fill, p.A3.fill, p.A3.color]).toEqual([NONE, NONE, PINK, 'rgb(156, 0, 6)'])
    expect([p.B1.fill, p.B3.fill, p.B4.fill]).toEqual(['rgb(255, 255, 255)', 'rgb(255, 64, 64)', 'rgb(255, 0, 0)'])
    expect([p.C1.bar, p.C2.bar, p.C4.bar]).toEqual([undefined, 50, 100])
    expect([p.D1.icon, p.D2.icon, p.D4.icon]).toEqual(['Icon: level 1 of 3', 'Icon: level 2 of 3', 'Icon: level 3 of 3'])
    expect([p.D1.dot, p.D2.dot, p.D4.dot]).toEqual(['#d64541', '#e8a317', '#3c9a5f'])
    // (rows 5 and 6 hold nothing)
    expect<(string | undefined)[]>([p.E2?.fill, p.E3?.fill, p.E6?.fill]).toEqual([PINK, undefined, PINK])
    // pixels: the bar of C4 lies across its cell (blue), C1 has none, the light of D4 is green
    const [r, g, b] = await pixel(v, 'C4', 0.15)
    expect(b).toBeGreaterThan(r + 40)
    expect(g).toBeGreaterThan(r)
    expect(await pixel(v, 'C1', 0.15)).toEqual([255, 255, 255])
    const icon = (await v.page.locator('.de-cell[aria-rowindex="5"][aria-colindex="5"] .de-cf-icon').boundingBox())!
    const cell = (await v.page.locator('.de-cell[aria-rowindex="5"][aria-colindex="5"]').boundingBox())!
    const light = await pixel(v, 'D4', (icon.x + icon.width / 2 - cell.x) / cell.width)
    expect(light[1]).toBeGreaterThan(light[0] + 40)

    // 80 typed into A1 … D1: A1 is over 25, the largest of each column moves, and what it was the largest for is no more
    for (const ref of ['A1', 'B1', 'C1', 'D1']) {
      await v.clickCell(ref)
      await v.page.keyboard.type('80')
      await v.page.keyboard.press('Enter')
    }
    await v.page.waitForFunction(() => document.querySelector('.de-cell[aria-rowindex="2"][aria-colindex="5"] .de-cf-icon')?.getAttribute('aria-label') === 'Icon: level 3 of 3')
    await v.page.waitForTimeout(200)
    p = await painted(v)
    expect(p.A1.fill).toBe(PINK)
    expect([p.B1.fill, p.B4.fill]).toEqual(['rgb(255, 0, 0)', 'rgb(255, 170, 170)'])
    // smallest 20 now, largest 80
    expect([p.C1.bar, p.C4.bar, p.C2.bar]).toEqual([100, 33, undefined])
    expect([p.D4.icon, p.D2.icon]).toEqual(['Icon: level 2 of 3', 'Icon: level 1 of 3'])
    expect(v.errors).toEqual([])
  })

  test('a rule that reads a value of another sheet, not saved in the file, is drawn once it is computed, with nothing edited', async () => {
    const blob = await book({
      styles: STYLES,
      sheets: [
        { name: 'S', rows: rows([[1]]), tail: cf('A1:A2', '<cfRule type="expression" dxfId="0" priority="1"><formula>T!$A$1=5</formula></cfRule>') },
        { name: 'T', rows: rows([[{ f: '2+3' }]]) },
      ],
    })
    const b64 = Buffer.from(await blob.arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,${b64}`, name: 'waits.xlsx' })
    await v.page.waitForFunction((pink) => getComputedStyle(document.querySelector('.de-cell[aria-rowindex="2"][aria-colindex="2"]') ?? document.body).backgroundColor === pink, PINK)
    const p = await painted(v)
    expect([p.A1.fill, p.A2.fill]).toEqual([PINK, PINK])
    expect(v.errors).toEqual([])
  })
})
