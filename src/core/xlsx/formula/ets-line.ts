/**
 * The timeline of FORECAST.ETS as Excel reads it: its step is the interval most of its times are apart, or near to, and
 * each time has a place that many steps on. The step, what is near it and which steps are months or years were measured
 * on recorded results of Excel by DnaCalc (MIT) and described by ClosedXML (MIT); written anew here.
 */
import { serialToYmd, ymdToSerial } from './dates'
import { maxOf, minOf } from './values'

/** two intervals that differ by less (0.03 seconds) are the same */
const SAME = 3e-7
/** the intervals are counted in bins a 25th of the shortest wide, at most so many */
const LAST_BIN = 2999
/** a time as near to its place as this part of a step is where the next ones are counted from */
const NEAR = 0.1
const MAX_DATE = 2_958_465

interface Step {
  length: number
  /** every interval is about that long */
  all: boolean
  /** the step is where a bin of this width begins, and none of the intervals */
  bin: number
}

/** the intervals counted by their length: bin 0 begins at `from`, each is `width` wide */
class Bins {
  constructor(
    readonly gaps: number[],
    readonly from: number,
    readonly width: number,
  ) {}
  of(gap: number): number {
    return Math.floor((gap - this.from) / this.width)
  }
  start(bin: number): number {
    return this.from + bin * this.width
  }
  count(last: number): number[] {
    const out = new Array<number>(last + 1).fill(0)
    for (const gap of this.gaps) if (this.of(gap) >= 0 && this.of(gap) <= last) out[this.of(gap)]++
    return out
  }
  /** the one interval of a bin, or where the bin begins when it has several */
  step(bin: number): { length: number; bin: number } {
    const own = this.gaps.filter((gap) => this.of(gap) === bin)
    return own.length && own.every((gap) => Math.abs(gap - own[0]) <= SAME) ? { length: own[0], bin: 0 } : { length: this.start(bin), bin: this.width }
  }
}

/** the length more than half of the intervals are near to (`span`: from the shortest to the longest, where the bins hold them all) */
function most(bins: Bins, last: number, span?: number): Step | undefined {
  const total = bins.gaps.length
  const count = bins.count(last)
  const used = count.flatMap((n, bin) => (n ? [bin] : []))
  // (written without a division: a bin right on the edge is near)
  const near = (bin: number, other: number) => (span === undefined ? 10 * Math.abs(other - bin) - bin <= bins.from / bins.width : (10 * Math.abs(other - bin) - bin) * span <= bins.from * last)
  const around = count.map((_, bin) => used.reduce((n, other) => (near(bin, other) ? n + count[other] : n), 0))
  const top = maxOf(around)
  if (2 * top <= total || (top < 3 && top !== total)) return undefined
  const muchMore = (n: number, own: number) => n - own >= 2 && 20 * (n - own) >= 3 * n
  const full = count.indexOf(maxOf(count))
  if (span !== undefined && 2 * count[full] > total && !muchMore(top, count[full])) return { length: bins.step(full).length, all: count[full] === total, bin: 0 }
  let best = around.indexOf(top)
  for (let bin = best + 1; bin <= last; bin++) if (around[bin] === top && count[bin] > count[best]) best = bin
  if (used.some((bin) => count[bin] > count[best] && near(best, bin) && !muchMore(top, count[bin]))) return undefined
  const step = bins.step(best)
  return { length: step.length, all: top === total, bin: top === total ? 0 : step.bin }
}

/** the step of three intervals, too few for most of them to say it: two, or all, are near one length */
function ofThree(bins: Bins, min: number, max: number, count: number): number | undefined {
  const { gaps } = bins
  const same = gaps.find((a) => gaps.filter((b) => Math.abs(a - b) <= Math.min(SAME, 0.01 * Math.min(a, b))).length > 1)
  if (same !== undefined) return same
  const used = [...new Set(gaps.map((gap) => bins.of(gap)))].filter((bin) => bin < count).sort((a, b) => a - b)
  const first = (bin: number) => gaps.find((gap) => bins.of(gap) === bin)
  const all = (bin: number) => min >= 0.9 * bins.start(bin) && max <= 1.1 * bins.start(bin)
  const pair = used.find((bin) => gaps.filter((gap) => bins.of(gap) === bin).length > 1)
  if (pair !== undefined) return bins.step(pair).length
  const middle = used.find(all)
  if (middle !== undefined) return first(middle)
  for (let bin = 0; bin <= Math.min(bins.of(min / 0.9) + 1, count - 1); bin++) if (all(bin)) return bins.start(bin)
  for (const bin of used) {
    // (the longest counts by where its bin begins)
    const far = 10 * Math.abs(bins.of(max) - bin) - bin > bins.from / bins.width
    if (gaps.filter((gap) => bins.of(gap) === bin || (bins.of(gap) > bin && (gap === max ? !far : gap < 1.1 * bins.start(bin)))).length > 1) return first(bin)
  }
  return gaps[0] === min && gaps.filter((gap) => gap < bins.start(3)).length > 1 ? min : undefined
}

function stepOf(gaps: number[]): Step | undefined {
  const [min, max] = [minOf(gaps), maxOf(gaps)]
  if (min === max) return { length: min, all: false, bin: 0 }
  const span = max - min
  const finest = Math.max(min, 1e-5) / 5 / 5
  const count = Math.floor(span / finest) + 1
  if (!Number.isFinite(count)) return undefined
  const bins = new Bins(gaps, min, span / count)
  if (count <= 3) {
    const by = bins.count(count)
    return { length: bins.step(by.indexOf(maxOf(by))).length, all: true, bin: 0 }
  }
  if (gaps.length === 2) return undefined
  if (gaps.length === 3) {
    const length = ofThree(bins, min, max, count)
    return length === undefined ? undefined : { length, all: false, bin: 0 }
  }
  if (span / finest <= LAST_BIN) return most(bins, count, span)
  // one interval is much longer than the others: wide bins, then narrower ones about the step they gave
  let width = span / LAST_BIN
  let step = most(new Bins(gaps, min, width), LAST_BIN)
  while (step?.bin) {
    const reach = (step.length / 5) * 4
    let narrow = finest
    while ((2 * reach) / narrow >= 2900) narrow *= 2
    step = most(new Bins(gaps, step.length - Math.floor((2 * reach) / narrow) * (narrow / 2), narrow), LAST_BIN)
    if (narrow >= width || narrow === finest) break
    width = narrow
  }
  return step
}

/** the months a step of the timeline is, by its days: 1, 3, 6 or whole years; 0: it is as many days as it is */
function monthsOf(step: Step, gaps: number[], first: number, last: number): number {
  if (!(first >= 0 && last <= MAX_DATE)) return 0
  const years = Math.round(step.length / 365)
  if (years >= 1 && years <= 100) {
    const days = 365 * years + Math.floor(years / 4)
    const off = 2 + Math.floor(Math.log2(years))
    if (step.length <= days + off && step.length + step.bin >= days - off) return 12 * years
  }
  const [min, max] = [minOf(gaps), maxOf(gaps)]
  const width = step.bin || (min === max ? 0 : (max - min) / (Math.floor((25 * (max - min)) / min) + 1))
  const months = [[1, 30.5, 0.5], [3, 91, 1], [6, 183, 1.5]].find(([, days, off]) => step.length <= days + off && step.length + width >= days - off)?.[0]
  if (!months || gaps.length < 3 || (width && months === 6)) return months ?? 0
  // times all 30 days apart are days: a year has months of 30 and of 31, and quarters of 90, 91 and 92
  if (!width) return gaps.length === 3 && (months === 1 || (months === 3 && step.length > 90.5)) ? months : 0
  const bin = (days: number) => Math.floor((days - min) / width)
  const about = (from: number, to: number) => gaps.filter((gap) => bin(gap) >= bin(from) && bin(gap) <= bin(to)).length
  const near = (days: number) => about(days - 0.5, days + 0.5)
  if (months === 1) {
    if ((near(30) >= 3 && !near(31)) || (near(31) >= 5 && !near(30))) return 0
    const february = gaps.filter((gap) => bin(gap) >= bin(27.5) && bin(gap) < bin(29.5)).length
    return february <= 2 || about(29.5, 31.5) >= 10 ? 1 : 0
  }
  const [a, b, c] = [near(90), near(91), near(92)]
  return (a >= 3 && (!b || !c)) || (b >= 4 && !c) || (c >= 4 && !b) ? 0 : 3
}

/** how many periods of so many months lie between two dates: the whole ones, and the part of the next that is gone by */
function periods(from: number, to: number, months: number): number {
  const seconds = Math.round((from - Math.floor(from)) * 86400)
  const day = Math.floor(from) + (seconds >= 86400 ? 1 : 0)
  const { y, m, d } = serialToYmd(day)
  // (a day the month does not have is one of the next, as DATE counts)
  const mark = (n: number) => {
    const month = y * 12 + m - 1 + n * months
    return month < 1900 * 12 ? 0 : ymdToSerial(Math.floor(month / 12), (month % 12) + 1, 1) + d - 1 + (seconds % 86400) / 86400
  }
  let n = Math.floor((to - from) / (months * 30.44))
  while (mark(n) > to) n--
  while (mark(n + 1) <= to) n++
  return mark(n + 1) > mark(n) ? n + (to - mark(n)) / (mark(n + 1) - mark(n)) : n
}

/** Which step each time is on. Most timelines are even: the rest of this is for dates that are off by a day or more. */
interface Places {
  /** the place of each time: a whole number of steps from the first */
  place: number[]
  /** the time a place stands for, where that says how a missing value lies between its neighbours */
  mark?: number[]
  /** the time forecasts are counted from */
  last: number
}

/** (a half goes away from 0) */
const whole = (steps: number) => Math.sign(steps) * Math.round(Math.abs(steps))
/** (going back, half a step is none, and one and a half are one) */
const wholeBack = (steps: number) => (steps === -0.5 || steps === -1.5 ? Math.trunc(steps) : whole(steps))
const inOrder = (place: number[]) => place.every((p, i) => !i || p >= place[i - 1])

/** the places counted from the first time on */
function fromFirst(t: number[], step: number): Places {
  const place = [0]
  let last = 0
  for (let i = 1, anchor = 0; i < t.length; i++) {
    const steps = (t[i] - t[anchor]) / step
    const n = i < t.length - 2 && (steps === 0.5 || steps === 1.5) ? Math.trunc(steps) : whole(steps)
    // (only the first place may have several times before the next is counted)
    place[i] = place[i - 1] + n
    if (n) last = i
    if (n || !place[i]) anchor = i
  }
  return { place, last }
}

/** the best run of times a step apart: long, and late */
function runOf(t: number[], gaps: number[], step: number): [number, number] | undefined {
  let best = 0
  let run: [number, number] | undefined
  for (let i = 0, first = 0; i < t.length; i++) {
    if (gaps[i] > (1 - NEAR) * step && gaps[i] < (1 + NEAR) * step) continue
    const score = (i - first) * (t[i] - t[0])
    if (score > best && (i - first >= 2 || first === 0)) [best, run] = [score, [first, i]]
    first = i + 1
  }
  return run
}

/** the places counted both ways from the best run; undefined where that puts times out of order */
function fromRun(t: number[], gaps: number[], { length: step }: Step, months: number): Places | undefined {
  const run = runOf(t, gaps, step)
  if (!run) return undefined
  const [from, to] = run
  const near = (a: number, b: number) => Math.abs(a - b) <= NEAR * step
  const place = new Array<number>(t.length).fill(0)
  if (months) {
    for (const way of [-1, 1])
      for (let i = from + way, anchor = from; i >= 0 && i < t.length; i += way) {
        const n = whole(periods(t[anchor], t[i], months))
        place[i] = place[anchor] + n
        if (n) anchor = i
      }
    return inOrder(place) ? { place, last: place.indexOf(place[t.length - 1]) } : undefined
  }
  const mark = [...t]
  /** counts from `at` one way: a time near its place is where the next are counted from. The time nearest to the last place */
  const count = (at: number, way: 1 | -1): number => {
    let [anchor, nearest, least] = [at, at, 0]
    for (let i = at + way; i >= 0 && i < t.length; i += way) {
      const steps = (t[i] - t[anchor]) / step
      const half = way < 0 && steps % 1 === -0.5 && place[i + 1] - place[anchor] - steps < 2
      place[i] = place[anchor] + (half ? Math.trunc(steps) : whole(steps))
      const off = Math.abs(t[i] - t[anchor] - (place[i] - place[anchor]) * step)
      if (place[i] !== place[anchor] && off <= NEAR * step) {
        ;[anchor, nearest, least] = [i, i, 0]
        continue
      }
      if (place[i] !== place[nearest] || (least !== 0 && off <= least)) [nearest, least] = [i, off]
      mark[i] = mark[i - way] + (place[i] - place[i - way]) * step
    }
    return nearest
  }
  count(to, -1)
  const last = count(from, 1)
  const end = t.length - 1
  if (to < end) {
    // after the run a time off its place, or places without one: the times are counted back from the last
    const next = place[to + 1] - place[to]
    const off = next <= 1 && !near(t[to + 1], t[to] + next * step)
    const after = place.findIndex((p, i) => i > to && p > place[to])
    if (off || (after > 0 && place[after] - place[to] > 1)) {
      const back = countBack(t, step, to, place, mark, near)
      if (inOrder(back.place)) {
        // (the count has to come back to the run)
        if (off || near(back.mark[after] - (back.place[after] - place[to]) * step, t[to])) return inOrder(place.slice(0, to + 1)) ? back : undefined
      } else if (off) return undefined
    }
  }
  if (!inOrder(place)) return undefined
  // beside missing places the two times are a whole number of steps apart
  for (let i = 1, before = 0; i <= end; i++) {
    const n = place[i] - place[before]
    if (!n) continue
    if (i > from && n > 1) {
      if (mark[i] === t[i] && near(t[i], t[before] + n * step)) mark[before] = t[before]
      else mark[i] = mark[before] + n * step
    }
    before = i
  }
  return { place, mark, last }
}

/** the places after time `to` counted back from the last time, which is a whole number of steps from `to` */
function countBack(t: number[], step: number, to: number, places: number[], marks: number[], near: (a: number, b: number) => boolean): Places & { mark: number[] } {
  const place = [...places]
  const mark = [...marks]
  const end = t.length - 1
  const n = wholeBack((t[end] - t[to]) / step)
  let at = t[to] + n * step
  place[end] = place[to] + n
  mark[end] = n && near(t[end], at) ? t[end] : at
  let [nearest, last] = [end, end]
  for (let i = end - 1; i > to; i--) {
    const k = wholeBack((t[i] - mark[i + 1]) / step)
    const own = mark[i + 1] + k * step
    place[i] = place[i + 1] + k
    if (k) [at, nearest] = [own, i]
    else if (Math.abs(t[i] - at) < Math.abs(t[nearest] - at)) {
      nearest = i
      if (place[i] === place[end]) last = i
    }
    mark[i] = nearest === i && near(t[i], at) ? t[i] : own
  }
  if (place[to] === place[end] && Math.abs(t[to] - at) < Math.abs(t[last] - at)) last = to
  return { place, mark, last }
}

export interface EtsLine {
  /** the values at every step, the missing ones filled in */
  y: Float64Array
  /** the time forecasts are counted from */
  last: number
  step: number
  /** the months of a step; 0: it is a number of days */
  months: number
}

/** the steps from the last value to a time; within a thousandth of a step of a place it is there */
export function stepsTo(line: EtsLine, time: number): number {
  if (line.months && time >= 0 && time <= MAX_DATE) return periods(line.last, time, line.months)
  const h = (time - line.last) / line.step
  return Math.abs(h - Math.round(h)) <= 0.001 ? Math.round(h) : h
}

/**
 * The values on an even timeline: sorted, those of one place put together by `join`, the missing ones filled in between
 * their neighbours (`fill`) or 0. Undefined where the times have no step, or more than 30 % of the places no value.
 */
export function etsLine(points: { t: number; v: number }[], fill: boolean, join: (values: number[]) => number): EtsLine | undefined {
  const sorted = [...points].sort((a, b) => a.t - b.t)
  const t: number[] = []
  const at: number[][] = []
  for (const p of sorted) {
    if (t.length && t[t.length - 1] === p.t) at[at.length - 1].push(p.v)
    else {
      t.push(p.t)
      at.push([p.v])
    }
  }
  if (t.length < 2) return undefined
  const gaps = t.slice(1).map((x, i) => x - t[i])
  const step = stepOf(gaps)
  if (!step) return undefined
  const months = monthsOf(step, gaps, t[0], t[t.length - 1])
  const placed = (step.all ? undefined : fromRun(t, gaps, step, months)) ?? (step.all || runOf(t, gaps, step.length) ? fromFirst(t, step.length) : undefined)
  if (!placed) return undefined
  const { place, mark } = placed
  const first = place[0]
  const n = place[t.length - 1] - first + 1
  // (known before the values are laid out: two times far apart ask for 1e9 places)
  if (!(n <= 2 * t.length) || place.some((p, i) => i > 0 && p < place[i - 1])) return undefined
  const y = new Float64Array(n)
  let found = 0
  for (let i = 0, before = 0; i < t.length; ) {
    const start = i
    const all: number[] = []
    for (; i < t.length && place[i] === place[start]; i++) for (const v of at[i]) all.push(v)
    y[place[start] - first] = join(all)
    found++
    const missing = place[start] - place[before]
    // (on the line between the two, by the places or by the times they stand for)
    const [a, b, by] = mark ? [mark[before], mark[start], step.length] : [0, missing, 1]
    const [ya, yb] = [y[place[before] - first], y[place[start] - first]]
    for (let k = 1; fill && k < missing; k++) y[place[start] - first - k] = ya + ((yb - ya) * (b - k * by - a)) / (b - a)
    before = start
  }
  if (found < 2 || n - found > Math.floor((3 * n) / 10)) return undefined
  return { y, last: t[placed.last], step: step.length, months }
}
