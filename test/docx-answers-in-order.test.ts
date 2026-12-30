import { afterEach, describe, expect, test } from 'bun:test'
import type { Block, EditResult } from '../src/core/docx/types'
import { DocumentClient } from '../src/core/worker/client'
import { DocxEditor, together, type DocState } from '../src/react/docx/DocxEditor'
import { opBackspace, opEnter } from '../src/react/edit/input'
import { runsText, type RRun, type Sel } from '../src/react/edit/rich'
import { bareDocx, item, listParts, para, table } from './docx-builder'

/**
 * The answer to a write says the numbers of the list items it changed. Several writes made at once (a command, the edits
 * of others that come in together) have their answers taken in as one, or one after the other: the numbers left are those
 * of the last.
 */

const clients: DocumentClient[] = []
afterEach(() => {
  for (const c of clients.splice(0)) c.destroy()
})

async function editor(body: string | Blob) {
  const src = typeof body === 'string' ? await bareDocx(body, listParts('<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/>')) : body
  const client = await DocumentClient.open(src, { worker: false })
  clients.push(client)
  const st: DocState = { blocks: [], heights: new WeakMap(), dirty: new Set(), frontier: 0 }
  client.on('docx:blocks', (blocks) => st.blocks.push(...blocks))
  await client.call('docx.start')
  return { client, st, ed: new DocxEditor(client, st, () => {}) }
}
type Open = Awaited<ReturnType<typeof editor>>
const words = (b: Block): string =>
  b.t === 'p' ? (b.marker?.text ?? '') + runsText(b.runs as RRun[]) : b.t === 'tbl' ? `[${b.rows.map((r) => r.cells.map((c) => c.blocks.map(words).join('/')).join('|')).join(';')}]` : ''
const shown = (x: Open) => x.st.blocks.map(words).join(' ')
const at = (pa: string, o = 0): Sel => ({ a: { pa, o }, f: { pa, o } })
/** what is shown once all is answered: the same as the saved file read again */
async function settled(x: Open) {
  for (let i = 0; x.ed.busy && i < 2000; i++) await Bun.sleep(1)
  await Bun.sleep(5)
  expect(shown(x)).toBe(shown(await editor(await x.client.call('save'))))
  return shown(x)
}
const LIST = item('a') + item('b') + item('c') + item('d')
const plain = (x: Open, pa: string) => x.ed.setPara({ list: 'none' }, {}, at(pa))

describe('the numbers left are those of the last write', () => {
  // an item more above, which makes `b` the third, and then `b` is no item: its own conversion says so
  test('a paragraph converted after its number changed, in one command', async () => {
    const x = await editor(LIST)
    x.ed.together(() => (opEnter(x.ed, at('0', 1)), plain(x, '2')))
    expect(await settled(x)).toBe('1.a 2. b 3.c 4.d')
  })

  test('the same while edits of others come in', async () => {
    const x = await editor(LIST)
    const done = x.ed.hold()
    opEnter(x.ed, at('0', 1))
    await Bun.sleep(5)
    plain(x, '2')
    await Bun.sleep(5)
    done()
    expect(await settled(x)).toBe('1.a 2. b 3.c 4.d')
  })

  test('a command among them, and one after them, with an edit alone before each', async () => {
    const x = await editor(LIST)
    const done = x.ed.hold()
    opEnter(x.ed, at('0', 1))
    x.ed.together(() => plain(x, '2'))
    await Bun.sleep(5)
    done()
    plain(x, '3')
    expect(await settled(x)).toBe('1.a 2. b c 3.d')
  })

  test('a table new to the file among them: it has its look, and the items after it their numbers', async () => {
    const x = await editor(LIST + para('end') + table([['x']]) + para('z'))
    const done = x.ed.hold()
    opEnter(x.ed, at('0', 1))
    x.ed.input.lastSel = at('5')
    x.ed.insertTable(1, 1)
    plain(x, '2')
    done()
    expect(await settled(x)).toBe('1.a 2. b 3.c 4.d end []  [x] z')
    const made = x.st.blocks.filter((b) => b.t === 'tbl')
    expect(made.map((t) => t.t === 'tbl' && !!t.look)).toEqual([true, true])
  })
})

describe('answers that come in another order than their writes', () => {
  /** the calls that answer an edit wait until they are let go, in the order asked for */
  function hold(x: Open) {
    const out: (() => void)[] = []
    const call = x.client.call.bind(x.client) as (m: string, ...a: unknown[]) => Promise<unknown>
    ;(x.client as unknown as { call: typeof call }).call = (m, ...a) => {
      const answer = call(m, ...a)
      return m === 'docx.edit' || m === 'docx.table' ? new Promise((done, fail) => out.push(() => void answer.then(done, fail))) : answer
    }
    return async (order: (n: number) => number = () => 0) => {
      while (out.length) {
        out.splice(order(out.length), 1)[0]()
        await Bun.sleep(3)
      }
    }
  }
  const lastFirst = (n: number) => n - 1

  test('the number told before a conversion that was taken in first is not put over it', async () => {
    const x = await editor(LIST)
    const go = hold(x)
    opEnter(x.ed, at('0', 1))
    plain(x, '2')
    await go(lastFirst)
    expect(await settled(x)).toBe('1.a 2. b 3.c 4.d')
  })

  test('a conversion taken in late has the number told since', async () => {
    const x = await editor(LIST + para('e'))
    const go = hold(x)
    x.ed.setPara({ list: 'number' }, {}, at('4'))
    opEnter(x.ed, at('0', 1))
    await go(lastFirst)
    expect(await settled(x)).toBe('1.a 2. 3.b 4.c 5.d 6.e')
  })

  test('random edits, their answers in any order', async () => {
    for (let seed = 1; seed <= 12; seed++) {
      let s = seed * 7919
      const rnd = (n: number) => ((s = (s * 1103515245 + 12345) & 0x7fffffff), (s >> 8) % n)
      const x = await editor(LIST + para('e') + LIST)
      const go = hold(x)
      for (let k = 0; k < 12; k++) {
        const pa = String(rnd(x.st.blocks.length))
        const what = rnd(6)
        if (what === 0) opEnter(x.ed, at(pa, rnd(2)))
        else if (what === 1) plain(x, pa)
        else if (what === 2) x.ed.setPara({ list: 'number' }, {}, at(pa))
        else if (what === 3) x.ed.setPara({ align: 'right' }, {}, at(pa))
        else if (what === 4) opBackspace(x.ed, at(pa))
        else x.ed.undo()
        if (!rnd(4)) await go(rnd)
      }
      await go(rnd)
      try {
        await settled(x)
      } catch (e) {
        throw new Error(`seed ${seed}: ${(e as Error).message}`)
      }
    }
  })
})

test('answers as one: a number told before a later conversion of the paragraph is not put over it', () => {
  const p = (pid: number, text: string) => ({ [pid]: [{ t: 'p', pid, ps: {}, runs: [], marker: { text } }] }) as unknown as EditResult['blocks']
  const told = (pid: number, text: string) => ({ [pid]: { text } }) as unknown as EditResult['markers']
  const answer = (blocks: EditResult['blocks'], markers: EditResult['markers']): EditResult => ({ blocks, markers })
  expect(together([answer({}, { ...told(1, '3.'), ...told(2, '4.') }), answer(p(1, '1.'), {})]).markers).toEqual(told(2, '4.'))
  // (one told with it, or after it, stays)
  expect(together([answer(p(1, '1.'), told(1, '2.')), answer({}, told(3, '5.'))]).markers).toEqual({ ...told(1, '2.'), ...told(3, '5.') })
  expect(together([answer({}, told(1, '9.')), answer(p(1, '1.'), {}), answer({}, told(1, '2.'))]).markers).toEqual(told(1, '2.'))
})
