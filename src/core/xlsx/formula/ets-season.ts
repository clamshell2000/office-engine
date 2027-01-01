/**
 * The season Excel finds in a series: AUTOPERIOD (Vlachos, Yu, Castelli: On Periodicity Detection and Structural
 * Periodic Similarity, 2005). The spectrum of the values suggests periods, and one counts where the autocorrelation has
 * a hill at it. The limits, and which of several periods is taken, were measured on recorded results of Excel by DnaCalc
 * (MIT) and described by ClosedXML (MIT); written anew here.
 */
const LEAST = 0.45
/** the longest of the short periods: the hill of one has few lags, and rules of its own */
const SHORT = 5
/** the longest season Excel knows: the hours of a year */
export const MAX_SEASON = 8760
/** up to so many values sums are as fast as a transform, and more exact */
const SUMS = 1024

/** in place, `re.length` a power of 2 */
function fft(re: Float64Array, im: Float64Array): void {
  const n = re.length
  for (let i = 1, j = 0; i < n; i++) {
    let bit = n >> 1
    for (; j & bit; bit >>= 1) j ^= bit
    j ^= bit
    if (i < j) {
      ;[re[i], re[j]] = [re[j], re[i]]
      ;[im[i], im[j]] = [im[j], im[i]]
    }
  }
  for (let size = 2; size <= n; size *= 2) {
    const half = size / 2
    for (let k = 0; k < half; k++) {
      const c = Math.cos((-2 * Math.PI * k) / size)
      const s = Math.sin((-2 * Math.PI * k) / size)
      for (let a = k; a < n; a += size) {
        const b = a + half
        const x = c * re[b] - s * im[b]
        const y = s * re[b] + c * im[b]
        re[b] = re[a] - x
        im[b] = im[a] - y
        re[a] += x
        im[a] += y
      }
    }
  }
}

const powerOf2 = (n: number) => 2 ** Math.ceil(Math.log2(n))

/** the squared size of the waves that go 1, 2, … n / 2 times into the values; [0] is 0 */
function spectrum(x: Float64Array): Float64Array {
  const n = x.length
  const out = new Float64Array((n >> 1) + 1)
  if (n <= SUMS) {
    const cos = Float64Array.from({ length: n }, (_, i) => Math.cos((2 * Math.PI * i) / n))
    const sin = Float64Array.from({ length: n }, (_, i) => Math.sin((2 * Math.PI * i) / n))
    for (let k = 1; k < out.length; k++) {
      let a = 0
      let b = 0
      for (let i = 0, at = 0; i < n; i++, at = at + k < n ? at + k : at + k - n) {
        a += x[i] * cos[at]
        b += x[i] * sin[at]
      }
      out[k] = a * a + b * b
    }
    return out
  }
  // (Bluestein: a transform of any length as a convolution of a length that is a power of 2)
  const size = powerOf2(2 * n)
  const [cos, sin] = [Math.cos, Math.sin].map((f) => Float64Array.from({ length: n }, (_, i) => f((Math.PI * ((i * i) % (2 * n))) / n)))
  const [ar, ai, br, bi] = [0, 0, 0, 0].map(() => new Float64Array(size))
  for (let i = 0; i < n; i++) {
    ar[i] = x[i] * cos[i]
    ai[i] = -x[i] * sin[i]
    br[i] = cos[i]
    bi[i] = sin[i]
    if (i) [br[size - i], bi[size - i]] = [cos[i], sin[i]]
  }
  fft(ar, ai)
  fft(br, bi)
  // (the inverse as a transform of the conjugate)
  for (let i = 0; i < size; i++) {
    const re = ar[i] * br[i] - ai[i] * bi[i]
    ai[i] = -(ar[i] * bi[i] + ai[i] * br[i])
    ar[i] = re
  }
  fft(ar, ai)
  for (let k = 1; k < out.length; k++) out[k] = (ar[k] * ar[k] + ai[k] * ai[k]) / size / size
  return out
}

/** how much the values are like themselves so many steps on, from 0 to `most` steps: the mean product of two, over the mean square */
function likeness(x: Float64Array, most: number): Float64Array {
  const n = x.length
  const out = new Float64Array(most + 1)
  if (n <= SUMS)
    for (let lag = 0; lag <= most; lag++) for (let i = lag; i < n; i++) out[lag] += x[i] * x[i - lag]
  else {
    const re = new Float64Array(powerOf2(2 * n))
    const im = new Float64Array(re.length)
    re.set(x)
    fft(re, im)
    for (let i = 0; i < re.length; i++) {
      re[i] = re[i] * re[i] + im[i] * im[i]
      im[i] = 0
    }
    fft(re, im)
    for (let lag = 0; lag <= most; lag++) out[lag] = re[lag]
  }
  const all = out[0]
  for (let lag = 0; lag <= most; lag++) out[lag] = (out[lag] / all) * (n / (n - lag))
  return out
}

/** a straight line through points that are added one by one */
class Line {
  n = 0
  private mx = 0
  private my = 0
  private xx = 0
  private yy = 0
  private xy = 0
  add(x: number, y: number): void {
    this.n++
    const [dx, dy] = [x - this.mx, y - this.my]
    this.mx += dx / this.n
    this.my += dy / this.n
    this.xx += dx * (x - this.mx)
    this.yy += dy * (y - this.my)
    this.xy += dx * (y - this.my)
  }
  get slope() {
    return this.xy / this.xx
  }
  /** the mean square of what the points are off it */
  get error() {
    return Math.max(this.yy - (this.xy * this.xy) / this.xx, 0) / this.n
  }
}

/** the place of the largest of `a[from]` … `a[to]`, the first of them */
function top(a: ArrayLike<number>, from: number, to: number): number {
  let k = from
  for (let i = from + 1; i <= to; i++) if (a[i] > a[k]) k = i
  return k
}

/** the lags about a period: up to `core` they are nearer to it than to the next wave's, the two after it show the way down */
interface Lags {
  first: number
  core: number
  last: number
}

/** what the values are off the line through them, the largest 1 or -1; undefined where they are all on it */
function residue(y: ArrayLike<number>): Float64Array | undefined {
  const n = y.length
  const mid = (n - 1) / 2
  let mean = 0
  let size = 0
  for (let i = 0; i < n; i++) {
    mean += y[i] / n
    size = Math.max(size, Math.abs(y[i]))
  }
  let xy = 0
  for (let i = 0; i < n; i++) xy += (i - mid) * (y[i] - mean)
  const slope = (12 * xy) / (n * (n * n - 1))
  const out = Float64Array.from({ length: n }, (_, i) => y[i] - mean - slope * (i - mid))
  const most = out.reduce((m, v) => Math.max(m, Math.abs(v)), 0)
  // (what is left of a line is the rounding of its values)
  if (!Number.isFinite(most) || most <= 1e-13 * size || most < 2.3e-308) return undefined
  return out.map((v) => v / most)
}

/** the number of values of a season; 0: none is found */
export function seasonEts(y: ArrayLike<number>): number {
  const n = y.length
  const x = n < 5 ? undefined : residue(y)
  if (!x) return 0
  const longest = Math.min(Math.floor((2 * n) / 5), MAX_SEASON)

  // the first and the last tenth fade out, or the ends would show as waves
  const fade = Math.floor(n / 10)
  const faded = x.map((v, i) => {
    const end = Math.min(i, n - 1 - i)
    return end < fade ? v * 0.5 * (1 - Math.cos((Math.PI * (end + 0.5)) / fade)) : v
  })
  const mean = faded.reduce((s, v) => s + v, 0) / n
  const power = spectrum(faded.map((v) => v - mean))
  const like = likeness(x, n - 1)

  const best = top(power, 1, power.length - 1)
  // (a half is rounded down here, up below)
  const bestPeriod = Math.floor((2 * n + best - 1) / (2 * best))
  let second = 0
  for (let k = 1; k < power.length; k++) if (k !== best) second = Math.max(second, power[k])
  // a short period with about twice the power of every other
  const clear = bestPeriod >= 2 && bestPeriod <= Math.min(longest, SHORT) && second > 0 && power[best] * n >= second * (2 * n - 3)
  if (n <= 10) return clear ? bestPeriod : 0

  const falls = (lag: number) => lag + 2 < n && like[lag + 1] > like[lag + 2]
  const isTop = (lag: number) => lag + 1 < n && like[lag] > like[lag - 1] && like[lag] > like[lag + 1]
  const nearest = (a: number, b: number) => Math.floor((2 * a + b) / (2 * b))
  const lagsOf = (period: number): Lags => {
    const core = nearest(n * period, n - period) - 1
    return { first: Math.max(nearest(n * period, n + period) - 1, 1), core, last: Math.min(core + 2, n - 1) }
  }
  const wide = (w: Lags) => w.last >= w.first + 4
  /** whether the likeness goes up and then down: two lines through the lags that meet where they fit best, against the slope of the lags beside them */
  const isHill = (w: Lags): boolean => {
    if (!wide(w)) return false
    const down: { slope: number; error: number }[] = []
    let line = new Line()
    for (let lag = w.last; lag >= w.first; lag--) {
      line.add(lag, like[lag])
      down[lag - w.first] = { slope: line.slope, error: line.error }
    }
    line = new Line()
    let [least, rise, fall] = [Infinity, 0, 0]
    for (let lag = w.first; lag <= w.last - 2; lag++) {
      line.add(lag, like[lag])
      const other = down[lag - w.first]
      if (lag >= w.first + 2 && line.error + other.error < least) [least, rise, fall] = [line.error + other.error, line.slope, other.slope]
    }
    const beside = new Line()
    const from = Math.max(w.first - 3, 2)
    for (let lag = from; lag < w.first; lag++) beside.add(lag, like[lag])
    if (beside.n) for (let lag = w.core + 1; lag <= Math.min(w.core + 3, n - 1); lag++) beside.add(lag, like[lag])
    const level = beside.n > 1 ? beside.slope : 0
    return rise > level && level > fall
  }
  /** the lag at the top of the hill about a period, 0 where there is none */
  const hillAt = (w: Lags, period: number): number => {
    const inner = top(like, w.first, Math.min(Math.max(w.core, period), n - 1))
    if (!wide(w)) {
      // (too few lags: the two before and after the top)
      const lag = period === 3 ? 3 : inner
      return lag <= SHORT && lag + 2 < n && isHill({ first: Math.max(lag - 2, 0), core: lag + 2, last: lag + 2 }) ? lag : 0
    }
    const crest = top(like, w.first, w.last)
    if (isHill(w)) return period <= 4 && !(period === 4 && like[inner] <= LEAST) ? inner : crest
    // the hill of a short period may be over before the last of its lags
    if (period > SHORT || (crest !== 4 && crest !== 5) || crest >= w.last || !isTop(crest)) return 0
    const less = { ...w, core: w.core - 1, last: w.last - 1 }
    return !wide(less) || isHill(less) || isHill({ ...w, core: w.core - 2, last: w.core }) ? crest : 0
  }
  /** half of a hill at two periods: a sharp pattern is like itself at one lag alone, too narrow for a hill */
  const halfOf = (w: Lags): number => {
    const twice = { first: 2 * w.first, core: 2 * w.last - 2, last: 2 * w.last }
    if (twice.last >= n || !isHill(twice)) return 0
    const crest = top(like, twice.first, twice.last)
    const lag = Math.floor(crest / 2)
    return lag >= 4 && lag <= longest && lag !== w.last && like[lag] > LEAST && isTop(crest) && like[crest] > like[crest - 2] && (lag > SHORT || falls(crest)) ? lag : 0
  }
  /** the last lag of the periods over 3 whose lags begin at 3 or before */
  let overThree = 0
  const isSeason = (lag: number, period: number, w: Lags, strong: boolean): boolean => {
    if (lag < 3 || lag > longest || like[lag] <= LEAST || like[lag] <= like[lag - 1]) return false
    if (lag > SHORT) return strong && lag !== w.first && lag !== w.last
    if (lag === 3 && !overThree) return false
    if (lag === 4 && falls(4)) return true
    if (lag === 5 && isTop(5)) {
      const after = new Line()
      for (let i = 6; i <= 9; i++) after.add(i, like[i])
      if (after.slope < 0) return true
    }
    if (lag > 3 && lag < period) return false
    // else a second hill at two periods
    const from = Math.max(2 * w.first, lag + 2)
    const to = Math.min(2 * (lag === 3 ? Math.max(overThree, w.last) : w.last), n - 1)
    if (w.first < 2 || 2 * w.last >= n || from > to) return false
    const next = top(like, from, to)
    return Math.floor(next / 2) === lag && falls(next)
  }

  // the periods with more power than most
  let all = 0
  for (const p of power) all += p
  const usual = all / (power.length - 1)
  const said: { k: number; period: number }[] = []
  for (let k = 2; k < power.length; k++) {
    const period = Math.floor((2 * n + k) / (2 * k))
    if (power[k] >= usual && period >= 3 && period <= longest) said.push({ k, period })
  }
  const third = said.filter((x) => x.period > 3).map((x) => power[x.k]).sort((a, b) => b - a)[2] ?? 0
  const seasons = new Set<number>()
  for (const { k, period } of said) {
    const w = lagsOf(period)
    if (period > 3 && w.first <= 3) overThree = w.last
    const strong = power[k] >= third || power[k] > 4 * Math.max(power[k - 1], power[k + 1] ?? 0)
    const hill = hillAt(w, period)
    const lag = hill ? (isSeason(hill, period, w, strong) ? hill : 0) : strong ? halfOf(w) : 0
    if (lag) seasons.add(lag)
  }

  /** the power of the wave nearest to a season */
  const powerOf = (lag: number) => {
    const k = Math.floor(n / lag)
    const off = (k: number) => Math.abs(1 / lag - k / n)
    return power[k + 1 < power.length && off(k + 1) < off(k) ? k + 1 : k]
  }
  // of the long ones that most like itself, unless another has more than twice its power
  let long = 0
  for (const s of [...seasons].filter((s) => s > SHORT).sort((a, b) => a - b))
    if (!long || (like[s] > like[long] ? powerOf(long) <= 2 * powerOf(s) : powerOf(s) > 2 * powerOf(long))) long = s
  if (long) {
    const p = powerOf(long)
    const half = Math.floor(long / 2)
    // (two of the clear period make an odd season)
    const twice = long % 2 === 1 && (bestPeriod === half || bestPeriod === half + 1) && like[half] >= LEAST && like[half + 1] >= LEAST
    if (clear && power[best] > 2 * p && (seasons.size > 1 || twice)) return bestPeriod
    if (![...seasons].some((s) => s <= SHORT && (powerOf(s) > 2 * p || (s > 3 && like[s] > like[long] && p <= 2 * powerOf(s))))) return long
  }
  // else the short one with the largest wave, or the period of the spectrum alone where it stands out
  const short = new Set([...seasons].filter((s) => s <= SHORT))
  let squares = 0
  for (const p of power) squares += p * p
  const deviation = Math.sqrt(Math.max(squares / (power.length - 2) - usual * usual, 0))
  if (clear || (bestPeriod > SHORT && bestPeriod <= longest && power[best] - usual > 2.5 * deviation)) short.add(bestPeriod)
  let [season, most] = [0, -1]
  for (const s of short) {
    const used = Math.floor(n / s) * s
    let [a, b] = [0, 0]
    for (let i = 0; i < used; i++) {
      a += y[n - used + i] * Math.cos((2 * Math.PI * (i % s)) / s)
      b += y[n - used + i] * Math.sin((2 * Math.PI * (i % s)) / s)
    }
    const size = Math.hypot(a, b) / used
    if (size > most) [season, most] = [s, size]
  }
  return season
}
