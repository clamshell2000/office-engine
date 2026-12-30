/** the column of dates of a CSV holds dates, in the order of the viewer's locale where the file does not say it (#1249) */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { useBrowser, viewer, type Params } from './harness'

useBrowser()

const PORT = 20_000 + Math.floor(Math.random() * 1000)
let server: ReturnType<typeof Bun.spawn> | null = null
beforeAll(async () => {
  server = Bun.spawn(['bun', 'scripts/collab-server.ts'], { env: { ...process.env, PORT: String(PORT) }, stdout: 'ignore', stderr: 'inherit' })
  for (let i = 0; i < 100; i++) {
    if (await fetch(`http://localhost:${PORT}`).then((r) => r.ok, () => false)) return
    await Bun.sleep(50)
  }
  throw new Error('collab server did not start')
})
afterAll(() => server?.kill())

const open = (src: string, params: Params = {}) =>
  viewer({ src: 'gen/orders.csv', name: 'orders.csv', editable: true, ...params }, { setup: (v) => v.page.route('**/gen/orders.csv', (r) => r.fulfill({ body: src, contentType: 'text/csv' })) })
const orders = 'order,date\nA1,28/11/2026\nA2,05/12/2026\nA3,11/06/2026\nA4,15/01/2026\nA5,02/12/2026\nA6,30/10/2025\n'

test('the file of the issue: MONTH, the sort, what is shown and downloaded', async () => {
  const v = await open(orders, { locale: 'en-GB' })
  await v.waitShown('B2', '28/11/2026')
  await v.clickCell('D1')
  await v.page.keyboard.type('=MONTH(B6)')
  await v.page.keyboard.press('Enter')
  await v.page.keyboard.type('=ISNUMBER(B2)')
  await v.page.keyboard.press('Enter')
  await v.waitShown('D1', '12')
  await v.waitShown('D2', 'TRUE')
  const p = await v.cellPoint('B2')
  await v.page.mouse.click(p.x, p.y)
  await v.page.mouse.click(p.x, p.y, { button: 'right' })
  await v.page.locator('.de-ctx').getByText(/A → Z/).click()
  await v.waitShown('B1', 'date')
  await v.waitShown('B2', '30/10/2025')
  await v.waitShown('B7', '05/12/2026')
  expect((await v.downloadAs('CSV (current sheet)')).bytes.toString()).toStartWith('order,date,,12\nA6,30/10/2025,,TRUE\n')
  expect(v.errors).toEqual([])
})

test('a file that says nothing is read in the order of the locale', async () => {
  const src = 'order,date\nA1,05/12/2026\nA2,02/01/2026\n'
  for (const [locale, month] of [['en-GB', '12'], ['en-US', '5']] as const) {
    const v = await open(src, { locale })
    await v.waitShown('B2', '05/12/2026')
    await v.clickCell('D1')
    await v.page.keyboard.type('=MONTH(B2)')
    await v.page.keyboard.press('Enter')
    await v.waitShown('D1', month)
    expect((await v.downloadAs('CSV (current sheet)')).bytes.toString()).toBe(`order,date,,${month}\nA1,05/12/2026,,\nA2,02/01/2026,,\n`)
    expect(v.errors).toEqual([])
  }
})

const share = (v: Awaited<ReturnType<typeof open>>, room: string) =>
  v.page.evaluate(([transport, room]) => (window as any).__setProps({ collab: { transport, room, user: { name: 'Ann' } } }), [`ws://localhost:${PORT}/collab`, room])
const month = async (v: Awaited<ReturnType<typeof open>>, shows: string) => {
  await v.clickCell('D1')
  await v.page.keyboard.type('=ISNUMBER(B2)')
  await v.page.keyboard.press('Enter')
  await v.waitShown('D1', shows)
}
const said = (v: Awaited<ReturnType<typeof open>>) => v.page.locator('.de-collab-status')

test('a file opened alone and then shared is read again as the others read it; one edited does not join', async () => {
  const src = 'order,date\nA1,05/12/2026\nA2,02/01/2026\n'
  const v = await open(src, { locale: 'en-GB' })
  await v.waitShown('B2', '05/12/2026')
  await share(v, 'csv-dates-a')
  await v.page.locator('.de-collab-live').waitFor()
  await month(v, 'FALSE')

  const edited = await open(src, { locale: 'en-GB' })
  await edited.waitShown('B2', '05/12/2026')
  await month(edited, 'TRUE')
  await share(edited, 'csv-dates-b')
  await edited.page.locator('.de-collab-error').waitFor()
  expect(await said(edited).getAttribute('title')).toContain('reopen the document')
})
