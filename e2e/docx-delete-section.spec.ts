/** A landscape section between two upright ones can be deleted from the keyboard, with its page */
import { expect, test } from 'bun:test'
import { bareDocx, para } from '../test/docx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const WIDE = '<w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>'
const TALL = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/>'
const ends = (text: string, sectPr: string) => para(text, `<w:sectPr>${sectPr}</w:sectPr>`)

test('selected and deleted, or the break deleted in its empty paragraph', async () => {
  const body = ends('contents', TALL) + para('figures') + ends('', WIDE) + para('remarks')
  const b64 = Buffer.from(await (await bareDocx(body, { sectPr: TALL })).arrayBuffer()).toString('base64')
  const v = await viewer({ editable: true }, { wait: false, viewport: { width: 1200, height: 900 } })
  await v.page.evaluate((b) => window.__setProps({ src: new Blob([Uint8Array.from(atob(b), (c) => c.charCodeAt(0))]), name: 'case.docx', zoom: 0.5 }), b64)
  await v.ready('docx')
  /** waits until the pages are upright (`U`) and wide (`W`) as said */
  const pages = (want: string) =>
    v.page.waitForFunction((w) => [...document.querySelectorAll('.de-page')].map((p) => (p.getBoundingClientRect().width > p.getBoundingClientRect().height ? 'W' : 'U')).join('') === w, want, { timeout: 10_000 })
  const line = (text: string) => v.page.locator('.de-page-body .de-p', { hasText: text })
  await pages('UWU')
  // (a click left of the first letter: at the start of the line, on any system)
  const start = { x: 1, y: 3 }
  await line('figures').click({ position: start })
  await line('remarks').click({ position: start, modifiers: ['Shift'] })
  await v.page.keyboard.press('Delete')
  await pages('UU')
  expect(await line('figures').count()).toBe(0)
  expect(await line('remarks').count()).toBe(1)
  await v.btn('Undo').click()
  await pages('UWU')
  // the lines of the wide page first, then what is left of it: an empty paragraph, which carries the break
  await line('figures').click({ position: start })
  await line('figures').click({ modifiers: ['Shift'] })
  // the text, then the empty line that is left of it, then the break
  for (let i = 0; i < 3; i++) await v.page.keyboard.press('Delete')
  await pages('UU')
  expect(await line('remarks').count()).toBe(1)
  expect(v.errors).toEqual([])
})
