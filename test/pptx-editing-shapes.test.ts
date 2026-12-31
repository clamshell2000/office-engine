/** What is done to shapes that are only selected: a turned one flipped (#1642) */
import { describe, expect, test } from 'bun:test'
import type { Box } from '../src/core/pptx/types'
import { flipBox } from '../src/react/pptx/shapes'

describe('a shape flipped', () => {
  // (what PowerPoint saves after Flip Horizontal and Flip Vertical of shapes that stand so)
  test('is turned the other way, as in a mirror', () => {
    const b: Box = { x: 10, y: 20, w: 30, h: 40 }
    expect(flipBox(b, 'flipH')).toEqual({ ...b, flipH: true })
    expect(flipBox({ ...b, rot: 90 }, 'flipH')).toEqual({ ...b, rot: 270, flipH: true })
    expect(flipBox({ ...b, rot: 90 }, 'flipV')).toEqual({ ...b, rot: 270, flipV: true })
    expect(flipBox({ ...b, rot: 30, flipH: true }, 'flipH')).toEqual({ ...b, rot: 330, flipH: false })
    expect(flipBox({ ...b, rot: 200, flipV: true }, 'flipH')).toEqual({ ...b, rot: 160, flipV: true, flipH: true })
    expect(flipBox({ ...b, rot: -90 }, 'flipH').rot).toBe(90)
  })
  test('twice is as it was', () => {
    for (const rot of [0, 20, 90, 180, 315]) for (const side of ['flipH', 'flipV'] as const) expect(flipBox(flipBox({ x: 0, y: 0, w: 1, h: 1, rot }, side), side).rot).toBe(rot)
  })
})
