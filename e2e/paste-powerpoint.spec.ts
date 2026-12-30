/** A list copied in PowerPoint, pasted into a slide and into a document (#1267). The HTML is made up, see the unit test */
import { describe, expect, test } from 'bun:test'
import { strFromU8, unzipSync } from 'fflate'
import { bareDocx, para } from '../test/docx-builder'
import { docxParas, paraText, useBrowser, viewer, type Viewer } from './harness'

useBrowser()

const line = (o: string, m: string, text: string) =>
  `<div class=O${o}><div style='margin-left:.3in;text-indent:-.3in'><span style='mso-special-format:bullet;font-family:Arial'>${m}</span><span style='color:black;mso-style-textfill-fill-themecolor:text1'>${text}</span></div></div>`
const CLIP = `<html><head><meta name=ProgId content=PowerPoint.Slide></head><body><!--StartFragment-->${line('', '•', 'Budget')}${line('1', '–', 'Travel')}${line('2', '•', 'Flights')}${line('', '•', 'Schedule')}<!--EndFragment--></body></html>`

/** puts the clipboard of PowerPoint there as a copy does, and pastes with the keys */
async function paste(v: Viewer) {
  await v.page.evaluate(
    (html) =>
      document.addEventListener(
        'copy',
        (e) => {
          e.clipboardData!.setData('text/html', html)
          e.clipboardData!.setData('text/plain', 'Budget\nTravel\nFlights\nSchedule')
          e.preventDefault()
          e.stopImmediatePropagation()
        },
        { once: true, capture: true },
      ),
    CLIP,
  )
  await v.page.keyboard.press('ControlOrMeta+c')
  await v.page.keyboard.press('ControlOrMeta+v')
}

describe('a list copied in PowerPoint', () => {
  test('pasted into a slide: one bullet to a line, at its level, in the colour of the text there', async () => {
    const v = await viewer({ src: 'samples/sample.pptx', editable: true, onSave: true })
    await v.page.locator('.de-ebar').waitFor()
    await v.page.locator('.de-slide-frame[data-slide="1"] .de-txt').first().click()
    await v.page.locator('.de-txt-edit').waitFor()
    await v.page.keyboard.press('ControlOrMeta+a')
    await paste(v)
    await v.page.waitForTimeout(700)
    await v.page.keyboard.press('Escape')
    await v.page.waitForTimeout(500)
    const xml = strFromU8(unzipSync((await v.save()).bytes)['ppt/slides/slide1.xml'])
    const paras = [...xml.matchAll(/<a:p>.*?<\/a:p>/g)].map((m) => m[0]).filter((p) => /Budget|Travel|Flights|Schedule/.test(p))
    expect(paras.map((p) => [[...p.matchAll(/<a:t>([^<]*)<\/a:t>/g)].map((t) => t[1]).join(''), Number(/\slvl="(\d)"/.exec(p)?.[1] ?? 0)])).toEqual([['Budget', 0], ['Travel', 1], ['Flights', 2], ['Schedule', 0]])
    expect(paras.join('')).not.toContain('000000')
    expect(v.errors).toEqual([])
  })

  test('pasted into a document: a list with its levels', async () => {
    const b64 = Buffer.from(await (await bareDocx(para('Above') + para(''))).arrayBuffer()).toString('base64')
    const v = await viewer({ src: `data:application/vnd.openxmlformats-officedocument.wordprocessingml.document;base64,${b64}`, name: 'case.docx', editable: true, onSave: true })
    await v.page.locator('.de-page-inner [data-pa="1"]').click()
    await paste(v)
    await v.page.waitForFunction(() => document.querySelectorAll('.de-page-inner .de-marker').length === 4)
    const paras = (await docxParas((await v.save()).bytes)).filter((p) => p.marker)
    expect(paras.map((p) => [paraText(p), p.ps.indL])).toEqual([['Budget', 36], ['Travel', 72], ['Flights', 108], ['Schedule', 36]])
    expect(v.errors).toEqual([])
  })
})
