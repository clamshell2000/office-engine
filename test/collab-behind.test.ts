/** A collaborator's changes are drawn at once; several that wait are drawn together, or before what the reader does */
import { afterAll, beforeAll, expect, test } from 'bun:test'
import { Behind } from '../src/react/common/behind'

const had = globalThis.window
beforeAll(() => void ((globalThis as { window?: unknown }).window = new EventTarget()))
afterAll(() => void ((globalThis as { window?: unknown }).window = had))

test('several changes are drawn once, at the last', () => {
  let drawn = 0
  const page = new Behind(() => drawn++)
  page.changed(true)
  page.changed(true)
  expect([page.behind, drawn]).toEqual([true, 0])
  page.changed()
  expect([page.behind, drawn]).toEqual([false, 1])
  window.dispatchEvent(new Event('keydown'))
  expect(drawn).toBe(1)
})

test('what the reader does while more is to come draws first, once', () => {
  let drawn = 0
  const page = new Behind(() => drawn++)
  for (const type of ['pointerdown', 'keydown', 'beforeinput', 'compositionstart', 'paste']) {
    page.changed(true)
    const was = drawn
    window.dispatchEvent(new Event(type))
    window.dispatchEvent(new Event(type))
    expect([page.behind, drawn - was]).toEqual([false, 1])
  }
})

test('what was to come and did not does not leave the page behind', async () => {
  let drawn = 0
  const page = new Behind(() => drawn++)
  page.changed(true)
  await Bun.sleep(150)
  expect([page.behind, drawn]).toEqual([false, 1])
  window.dispatchEvent(new Event('keydown'))
  expect(drawn).toBe(1)
})
