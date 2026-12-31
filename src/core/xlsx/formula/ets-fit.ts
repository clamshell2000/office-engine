/**
 * The model behind FORECAST.ETS: exponential triple smoothing with additive error, trend and season (AAA).
 *
 * Excel does not look for the best smoothing constants: it tries a short list of them and keeps the first that has the
 * smallest error, on the values it learns from and then on the last ones, which it forecasts without learning. The list,
 * the state it starts from and the rule of the last values were measured by others: Univer (`ets-model.ts`, Apache-2.0,
 * © DreamNum), written anew here. It gives the results of Excel that others recorded, to the last digits but a few
 * (`test/xlsx-forecast-ets.test.ts`).
 */
import { normInv } from './special'

type Weights = readonly [alpha: number, beta: number, gamma: number]

const [THIRD, SIXTH, TWELFTH] = [0.333333, 0.166667, 0.0833333]

/** without a season, in the order they are tried: of two that are as good the first is taken */
const PLAIN: Weights[] = (
  [
    [0.9, 0.001], [0.75, 0.001], [0.5, 0.001], [0.25, 0.001], [0.126, 0.001], [0.1, 0.001], [0.002, 0.001],
    [0.833333, TWELFTH], [SIXTH, TWELFTH], [0.998, 0.099], [0.1, 0.099], [0.126, 0.125], [0.666667, SIXTH], [THIRD, SIXTH],
    [0.998, 0.249], [0.25, 0.249], [0.5, 0.25], [0.998, 0.499], [0.5, 0.499], [0.666667, 0.5], [0.998, 0.749], [0.75, 0.749],
    [0.833333, 0.75], [0.998, 0.899], [0.9, 0.899],
  ] as const
).map(([a, b]) => [a, b, 0])

const SEASONAL: Weights[] = [
  [0.751, 0.001, 0.001], [0.501, 0.001, 0.001], [0.251, 0.001, 0.001], [0.126, 0.001, 0.001], [0.998, 0.099, 0.001],
  [0.126, 0.125, 0.001], [0.998, 0.249, 0.001], [0.5, 0.25, 0.001], [0.251, 0.25, 0.001], [0.998, 0.499, 0.001],
  [0.501, 0.5, 0.001], [0.998, 0.749, 0.001], [0.751, 0.75, 0.001], [0.998, 0.899, 0.001],
  [0.833333, TWELFTH, TWELFTH], [SIXTH, TWELFTH, TWELFTH], [0.833333, 0.75, TWELFTH], [0.9, 0.001, 0.099], [0.9, 0.899, 0.099],
  [0.002, 0.001, 0.125], [0.666667, SIXTH, SIXTH], [THIRD, SIXTH, SIXTH], [0.666667, 0.5, SIXTH],
  [0.75, 0.001, 0.249], [0.75, 0.749, 0.249], [0.251, 0.001, 0.25], [0.002, 0.001, 0.25], [0.5, 0.25, 0.25], [0.251, 0.25, 0.25],
  [0.5, 0.001, 0.499], [0.5, 0.499, 0.499], [0.002, 0.001, 0.5], [THIRD, SIXTH, 0.5],
  [0.25, 0.001, 0.749], [0.25, 0.249, 0.749], [0.002, 0.001, 0.75], [SIXTH, TWELFTH, 0.75], [0.1, 0.001, 0.899], [0.1, 0.099, 0.899],
]

/** the slope of the line through the values, less their season */
function slope(y: ArrayLike<number>, season: ArrayLike<number> = [0]): number {
  const n = y.length
  let s = 0
  for (let i = 0; i < n; i++) s += (i - (n - 1) / 2) * (y[i] - season[i % season.length])
  return n > 1 ? (12 * s) / (n * (n * n - 1)) : 0
}

interface State {
  level: number
  trend: number
  season: Float64Array
}

/** the state before the first value: the season as the first five cycles show it, about a mean that moves with them */
function start(y: ArrayLike<number>, m: number): State {
  const season = new Float64Array(m)
  if (m > 1) {
    const seen = new Float64Array(m)
    const middle = Math.floor(m / 2) - 1
    let sum = 0
    for (let i = 0; i < 2 * m; i++) sum += y[i]
    for (let i = 0; i + 2 * m < Math.min(y.length, 5 * m); i++) {
      const k = (i + middle) % m
      season[k] += y[i + middle] - sum / (2 * m)
      seen[k]++
      sum += y[i + 2 * m] - y[i]
    }
    let mean = 0
    for (let k = 0; k < m; k++) mean += (season[k] /= seen[k]) / m
    for (let k = 0; k < m; k++) season[k] -= mean
  }
  const trend = slope(y, season)
  return { level: y[0] - season[0] - trend, trend, season }
}

/** how many of `n` values are learnt from: the ones after them, two seasons or so, say how good the constants are */
const learnt = (n: number, m: number) => (n <= 10 ? n : n - Math.min(Math.floor((2 * n) / 5), Math.max(10, 2 * m, n - Math.floor((4 * n) / 5))))

/** the values, and where they are too few to choose the constants by, more of them: the first cycle again on its trend */
function enough(y: ArrayLike<number>, m: number): ArrayLike<number> {
  const cycle = Math.max(2, m)
  const n = Math.ceil((7 * cycle) / 2)
  if (y.length >= n) return y
  let trend = m > 1 ? 0 : slope(y)
  for (let k = 0; m > 1 && k < cycle; k++) {
    const same: number[] = []
    for (let i = k; i < y.length && same.length < 4; i += cycle) same.push(y[i])
    trend += slope(same) / (cycle * cycle)
  }
  return Float64Array.from({ length: n }, (_, i) => (i < y.length ? y[i] : y[i % cycle] + (i - (i % cycle)) * trend))
}

function choose(y: ArrayLike<number>, m: number, from: State): Weights {
  const tries = m > 1 ? SEASONAL : PLAIN
  const known = learnt(y.length, m)
  const season = new Float64Array(m)
  let best = Infinity
  let out = tries[0]
  for (const w of tries) {
    let { level, trend } = from
    season.set(from.season)
    let error = 0
    for (let i = 0; i < y.length && error <= best; i++) {
      const e = y[i] - (level + trend + season[i % m])
      error += e * e
      level += trend
      if (i < known) {
        level += w[0] * e
        trend += w[1] * e
        season[i % m] += w[2] * e
      }
    }
    if (error < best) [best, out] = [error, w]
  }
  return out
}

export interface Fit extends State {
  y: ArrayLike<number>
  /** the length of a season; 1: none */
  m: number
  weights: Weights
  /** of each value, what it is more than its forecast from the ones before */
  errors: Float64Array
}

export function fitEts(y: ArrayLike<number>, season: number): Fit {
  const m = Math.max(1, season)
  const n = y.length
  const long = enough(y, m)
  const from = start(long, m)
  let weights = choose(long, m, from)
  const out: Fit = { y, m, weights, errors: new Float64Array(n), level: from.level, trend: from.trend, season: from.season }
  // (the trends of the last half: whether they hold together)
  const half = n <= 10 ? 0 : Math.floor(n / 2)
  const count = n <= 10 ? n : half
  let sum = 0
  let squares = 0
  for (let i = 0; i < n; i++) {
    const e = (out.errors[i] = y[i] - (out.level + out.trend + out.season[i % m]))
    out.level += out.trend + weights[0] * e
    out.trend += weights[1] * e
    out.season[i % m] += weights[2] * e
    if (i > half) {
      sum += out.trend
      squares += out.trend * out.trend
    }
  }
  // without a season, trends that are all over the place are given up for the one of the line through the values
  const mean = sum / count
  const spread = Math.sqrt(Math.abs((squares - (sum * sum) / (count - 1)) / (count - 1)))
  if (m === 1 && (mean === 0 || Math.abs(spread / mean) > 1)) {
    out.level = y[n - 1]
    out.trend = from.trend
    out.weights = weights = [weights[0], 0.001, 0]
  }
  return out
}

/** the forecast `h` whole steps after the last value (0: at it, under 0: before it) */
function at(f: Fit, h: number): number {
  const i = f.y.length - 1 + h
  return f.level + h * f.trend + f.season[((i % f.m) + f.m) % f.m]
}

/** The forecast `h` steps after the last value. Between two steps it is on a line: after the last value from the one before to the one after, before it carried back from the two that follow. */
export function forecastEts(f: Fit, h: number): number {
  const lo = Math.floor(h)
  if (lo === h) return at(f, h)
  const base = h < 0 ? lo + 1 : lo
  const v = at(f, base)
  return v + (at(f, base + 1) - v) * (h - base)
}

/**
 * The variance of the forecast `h` whole steps ahead, in those of one step: 1 + Σ c², j = 1..h-1, with c = α + jβ, and γ
 * more at each full season. Summed as powers of j: the date is an argument, and may be billions of steps away.
 */
function spread({ weights: [a, b, g], m }: Fit, h: number): number {
  if (h < 1) return 0
  const n = h - 1
  const k = Math.floor(n / m)
  const v = 1 + n * a * a + a * b * n * (n + 1) + (b * b * n * (n + 1) * (2 * n + 1)) / 6
  return m > 1 ? v + k * g * (2 * a + g) + b * g * m * k * (k + 1) : v
}

/** half the width of the interval the value `h` steps ahead is in, `confidence` of the times */
export function intervalEts(f: Fit, h: number, confidence: number): number {
  let sse = 0
  for (const e of f.errors) sse += e * e
  if (sse === 0 || confidence === 0) return 0
  const lo = Math.floor(h)
  const v = spread(f, lo)
  return normInv(1 - (1 - confidence) / 2) * Math.sqrt((sse / f.errors.length) * (lo === h ? v : v + (h - lo) * (spread(f, lo + 1) - v)))
}

/** the measures of FORECAST.ETS.STAT 4 to 7, over the values that were forecast without being learnt from (all, where there are few) */
export function measuresEts(f: Fit): { mase: number; smape: number; mae: number; rmse: number } {
  const n = f.y.length
  const known = learnt(n, f.m)
  const from = known === n ? 0 : known
  let [mae, squares, smape, naive] = [0, 0, 0, 0]
  for (let i = 1; i < known; i++) naive += Math.abs(f.y[i] - f.y[i - 1])
  for (let i = from; i < n; i++) {
    const e = Math.abs(f.errors[i])
    const size = Math.abs(f.y[i]) + Math.abs(f.y[i] - f.errors[i])
    mae += e
    squares += e * e
    if (size) smape += (2 * e) / size
  }
  const count = n - from
  mae /= count
  return { mase: naive > 0 ? (mae * (known - 1)) / naive : 0, smape: smape / count, mae, rmse: Math.sqrt(squares / count) }
}
