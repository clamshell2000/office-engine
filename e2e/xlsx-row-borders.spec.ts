/** A row fitted to wrapped text is measured in the box its cell is drawn in: its borders and indent take room (#1311) */
import { expect, test } from 'bun:test'
import { book, cell } from '../test/xlsx-builder'
import { useBrowser, viewer } from './harness'

useBrowser()

const CT = 'application/vnd.openxmlformats-officedocument.spreadsheetml'
const side = (s: string) => `<left style="${s}"/><right style="${s}"/><top style="${s}"/><bottom style="${s}"/>`
const STYLES =
  '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Arial"/></font></fonts>' +
  '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>' +
  `<borders count="3"><border/><border>${side('thick')}</border><border>${side('thin')}</border></borders>` +
  '<cellXfs count="5"><xf/><xf borderId="1" applyBorder="1" applyAlignment="1"><alignment wrapText="1"/></xf><xf borderId="2" applyBorder="1" applyAlignment="1"><alignment wrapText="1"/></xf>' +
  '<xf borderId="1" applyBorder="1" applyAlignment="1"><alignment wrapText="1" horizontal="left" indent="2"/></xf><xf borderId="1" applyBorder="1" applyAlignment="1"><alignment textRotation="90"/></xf></cellXfs></styleSheet>'
const WORDS = ['the', 'end', 'customer', 'blue', 'in', 'noon', 'signed', 'a', 'river', 'of', 'green', 'tall']

test('no wrapped or turned cell with borders is cut off', async () => {
  let seed = 11
  const rnd = (n: number) => (seed = (seed * 48271) % 2147483647) % n
  const COUNT = 30
  const sheet = Array.from({ length: COUNT }, (_, r) => {
    const cells = Array.from({ length: 4 }, (_, c) => {
      const text = c === 3 ? WORDS.slice(0, 1 + rnd(5)).join(' ') : Array.from({ length: 2 + rnd(9) }, () => WORDS[rnd(WORDS.length)]).join(' ')
      return cell('ABCD'[c] + (r + 1), text).replace('<c ', `<c s="${c === 3 ? 4 : 1 + rnd(3)}" `)
    })
    return `<row r="${r + 1}">${cells.join('')}</row>`
  }).join('')
  const file = await book({ styles: STYLES, sheets: [{ name: 'S', rows: sheet, head: '<cols><col min="1" max="4" width="14" customWidth="1"/></cols>' }] })
  const v = await viewer({ src: `data:${CT}.sheet;base64,${Buffer.from(await file.arrayBuffer()).toString('base64')}`, name: 'wrap.xlsx' }, { viewport: { width: 900, height: 2400 } })
  await v.page.waitForTimeout(500)
  const cut = () =>
    v.page.locator('.de-grid [role="gridcell"]').evaluateAll((els) =>
      els.flatMap((el) => {
        const span = el.querySelector(':scope > span')
        if (!span?.textContent) return []
        const box = el.getBoundingClientRect()
        const s = getComputedStyle(el)
        const t = span.getBoundingClientRect()
        const over = Math.max(t.bottom - (box.bottom - parseFloat(s.paddingBottom)), box.top + parseFloat(s.paddingTop) - t.top)
        return over > 1 ? [`${el.getAttribute('aria-rowindex')}:${el.getAttribute('aria-colindex')} ${Math.round(over)} ${span.textContent}`] : []
      }),
    )
  expect(await v.page.locator('.de-grid [role="gridcell"]').count()).toBeGreaterThan(60)
  expect(await cut()).toEqual([])
  expect(v.errors).toEqual([])
}, 90000)
