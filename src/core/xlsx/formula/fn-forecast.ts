/**
 * FORECAST.ETS and its companions: exponential triple smoothing with additive error, trend and season (AAA), the model
 * Excel names. Excel does not publish how it reads the timeline, finds the season and fits the constants: `ets-line.ts`,
 * `ets-season.ts` and `ets-fit.ts` do it by rules measured on its results.
 */
import { type EtsLine, etsLine, stepsTo } from './ets-line'
import { fitEts, type Fit, forecastEts, intervalEts, measuresEts } from './ets-fit'
import { MAX_SEASON, seasonEts } from './ets-season'
import { A, type EagerFn, type Ev, type FnDef, lift } from './fn'
import { ERR, FormulaError, type Value } from './types'
import { maxOf, minOf, num, UnionV, type Val } from './values'

function items(v: Val, ev: Ev): Value[] {
  if (v instanceof UnionV) throw ERR.VALUE
  const out = ev.toArray(v).flat()
  for (const x of out) if (x instanceof FormulaError) throw x
  return out
}

const sum = (xs: number[]) => xs.reduce((s, x) => s + x, 0)
const JOIN: Record<number, (xs: number[]) => number> = {
  1: (xs) => sum(xs) / xs.length,
  2: (xs) => xs.length,
  3: (xs) => xs.length,
  4: maxOf,
  5: (xs) => {
    const s = [...xs].sort((a, b) => a - b)
    const h = s.length >> 1
    return s.length % 2 ? s[h] : (s[h - 1] + s[h]) / 2
  },
  6: minOf,
  7: sum,
}

function series(values: Val, timeline: Val, ev: Ev, completion: number, aggregation: number): EtsLine {
  const ys = items(values, ev)
  const ts = items(timeline, ev)
  if (ys.length !== ts.length) throw ERR.NA
  const join = JOIN[Math.trunc(aggregation)]
  if (!join || (completion !== 0 && completion !== 1)) throw ERR.NUM
  // a pair with a text is left out; an empty value is a missing one, 0 where those are 0
  const points = ts.flatMap((t, i) => {
    const y = ys[i] === null && completion === 0 ? 0 : ys[i]
    const v = typeof y === 'number' ? y : aggregation === 3 && y !== null ? 1 : undefined
    return typeof t === 'number' && v !== undefined ? [{ t, v }] : []
  })
  if (points.length < 2) throw ERR.DIV0
  const line = etsLine(points, completion === 1, join)
  if (!line) throw ERR.NUM
  return line
}

function model(line: EtsLine, seasonality: number): Fit {
  const k = Math.trunc(seasonality)
  if (!(k >= 0 && k <= MAX_SEASON)) throw ERR.NUM
  // (a season asked for that the values are too few for is none)
  return fitEts(line.y, k === 1 ? seasonEts(line.y) : k < Math.floor((7 * line.y.length) / 10) ? k : 0)
}

/** the farthest step Excel forecasts; one more is #NUM! */
const MAX_STEPS = 2 ** 31 - 1

const arg = (a: Val[], i: number, ev: Ev, def: number): number => (a.length > i && a[i] !== null ? num(scalar(a[i], ev)) : def)

function scalar(v: Val, ev: Ev): Value {
  const x = ev.scalar(v)
  if (x instanceof FormulaError) throw x
  return x
}

const finite = (x: number) => {
  if (!Number.isFinite(x)) throw ERR.NUM
  return x
}

/**
 * A result for each value of argument `k`, the date or the kind of statistic, an array of them too
 * (`SUM(FORECAST.ETS({7;8},…))`): `fit` reads the others and fits the values, once for all.
 */
function forEach(k: number, fit: (a: Val[], ev: Ev) => (x: number) => number, known: (x: number) => boolean = () => true): EagerFn {
  const single = (i: number) => i === k
  const each: EagerFn = (args, ev, top) => {
    let of: ((x: number) => number) | undefined
    let error: unknown
    const one: EagerFn = (a) => {
      const x = scalar(a[k], ev)
      if (typeof x === 'number' && !known(x)) throw ERR.NUM
      if (error) throw error
      try {
        of ??= fit(a, ev)
      } catch (e) {
        throw (error = e)
      }
      return of(num(x))
    }
    return lift(single, one)(args, ev, top)
  }
  return Object.assign(each, { single })
}

export const FORECAST: Record<string, FnDef> = {
  'FORECAST.ETS': A(3, 6, forEach(0, (a, ev) => {
    const line = series(a[1], a[2], ev, arg(a, 4, ev, 1), arg(a, 5, ev, 1))
    const f = model(line, arg(a, 3, ev, 1))
    const largest = line.y.reduce((m, y) => Math.max(m, Math.abs(y)), 0)
    return (date) => {
      const h = stepsTo(line, date)
      // (a date among those known has the forecast made for it, up to a step before the first)
      if (!(h <= MAX_STEPS && h > -line.y.length)) throw ERR.NUM
      const v = finite(forecastEts(f, h))
      // (what the rounding leaves of a 0)
      return Math.abs(v) < 3e-7 && Math.abs(v) * 1000 < largest ? 0 : v
    }
  })),
  'FORECAST.ETS.CONFINT': A(3, 7, forEach(0, (a, ev) => {
    const level = arg(a, 3, ev, 0.95)
    if (!(level >= 0 && level < 1)) throw ERR.NUM
    const line = series(a[1], a[2], ev, arg(a, 5, ev, 1), arg(a, 6, ev, 1))
    const f = model(line, arg(a, 4, ev, 1))
    return (date) => {
      const h = stepsTo(line, date)
      if (h > -1 && h < 0) return 0
      if (!(h > 0 && h <= MAX_STEPS)) throw ERR.NUM
      return finite(intervalEts(f, h, level))
    }
  })),
  'FORECAST.ETS.SEASONALITY': A(2, 4, (a, ev) => seasonEts(series(a[0], a[1], ev, arg(a, 2, ev, 1), arg(a, 3, ev, 1)).y)),
  'FORECAST.ETS.STAT': A(3, 6, forEach(2, (a, ev) => {
    const line = series(a[0], a[1], ev, arg(a, 4, ev, 1), arg(a, 5, ev, 1))
    const f = model(line, arg(a, 3, ev, 1))
    return (kind) => {
      const type = Math.trunc(kind)
      if (type === 8) return line.step
      // (what Excel gives for the constant of a season there is not)
      if (type === 3 && f.m === 1) return Number.EPSILON
      if (type <= 3) return f.weights[type - 1]
      const { mase, smape, mae, rmse } = measuresEts(f)
      return finite([mase, smape, mae, rmse][type - 4])
    }
  }, (kind) => kind >= 1 && kind < 9)),
}
