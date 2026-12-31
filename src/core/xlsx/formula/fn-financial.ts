/** Financial functions: time value of money, depreciation, securities (day-count bases 0..4 from daycount.ts). */
import { basisDays, basisYear, yearfrac } from './daycount'
import { type DateParts, daysInMonth, serialToYmd, ymdToSerial } from './dates'
import { A, guard, INF, nums, opt, S, type Ev, type FnDef } from './fn'
import { ERR, FormulaError, type Value } from './types'
import { roundHalf } from './format'
import { bool, int, NEARLY, num, str, type Val } from './values'

// ---------------------------------------------------------------- argument helpers

/**
 * a date argument: whole serial; before `least`, or past 31/12/9999 => #NUM!. (A `Date` past its own last day is NaN, and
 * what walks from one coupon date to the next until it meets it would never end.)
 */
const dateFrom = (v: Value, least: number): number => {
  const n = Math.floor(num(v))
  if (n < least || n > ymdToSerial(9999, 12, 31)) throw ERR.NUM
  return n
}

/** a date of a security or a purchase: an empty cell is none, not the first day of the calendar */
const date = (v: Value): number => dateFrom(v, 1)

/** `type` of annuities: any non-zero value counts as 1 */
const typ = (a: Value[], i: number): number => (opt(a, i, 0) !== 0 ? 1 : 0)

const need = (ok: boolean): void => {
  if (!ok) throw ERR.NUM
}

const fin = (x: number): number => {
  if (!Number.isFinite(x)) throw ERR.NUM
  return x
}

const freqOf = (v: Value): number => {
  const f = int(v)
  need(f === 1 || f === 2 || f === 4)
  return f
}

const basisOf = (a: Value[], i: number): number => {
  const b = a.length > i && a[i] !== null ? int(a[i]) : 0
  need(b >= 0 && b <= 4)
  return b
}

/** a function over ranges/arrays whose thrown errors become values (IFERROR & co see them) */
const AG = (min: number, max: number, f: (a: Val[], ev: Ev) => Value): FnDef =>
  A(min, max, (a, ev) => guard(() => f(a, ev)))

// ---------------------------------------------------------------- root finding

/**
 * A root of f near `guess` (x > lo): Newton with a numeric slope, and when it strays or stalls a scan outward from
 * lo for a sign change, bisected, taking the bracket nearest the guess. Excel gives #NUM! where this finds none.
 */
function solve(f: (x: number) => number, guess: number, lo: number): number {
  let x = guess
  for (let i = 0; i < 100; i++) {
    const y = f(x)
    if (y === 0) return x
    if (!Number.isFinite(y) || x <= lo) break
    const h = 1e-7 * (1 + Math.abs(x))
    const d = (f(x + h) - f(x - h)) / (2 * h)
    if (!Number.isFinite(d) || d === 0) break
    const nx = x - y / d
    if (!Number.isFinite(nx)) break
    if (Math.abs(nx - x) <= 1e-13 * (1 + Math.abs(nx))) {
      if (nx > lo) return nx
      break
    }
    x = nx
  }
  // bracket: grid of offsets above lo, geometric
  let best: [number, number] | null = null
  let px = NaN
  let py = NaN
  for (let k = -7; k <= 7; k += 0.05) {
    const cx = lo + Math.pow(10, k)
    const cy = f(cx)
    if (Number.isFinite(cy) && Number.isFinite(py) && (py === 0 || cy === 0 || py < 0 !== cy < 0)) {
      const dist = Math.abs((px + cx) / 2 - guess)
      if (!best || dist < Math.abs((best[0] + best[1]) / 2 - guess)) best = [px, cx]
    }
    px = cx
    py = cy
  }
  if (!best) throw ERR.NUM
  let [a, b] = best
  let fa = f(a)
  for (let i = 0; i < 300; i++) {
    const m = (a + b) / 2
    const fm = f(m)
    if (fm === 0 || b - a <= 1e-15 * (1 + Math.abs(m))) return m
    if (fa < 0 !== fm < 0) b = m
    else {
      a = m
      fa = fm
    }
  }
  return (a + b) / 2
}

// ---------------------------------------------------------------- annuities

/** (1 + r)^n - 1 to its last digit: of a tiny rate, 1 + r keeps few */
const growth = (r: number, n: number): number => (r > -1 ? Math.expm1(n * Math.log1p(r)) : Math.pow(1 + r, n) - 1)

/** what a payment of 1 for each of `n` periods is worth at their end, over what it is worth at their start: `n` without a rate */
const saved = (r: number, n: number, t: number): number => ((1 + r * t) * growth(r, n)) / r

function fv(r: number, n: number, pmt: number, pv: number, t: number): number {
  if (r === 0) return -(pv + pmt * n)
  // (no payments: 0 times a sum that may be infinite)
  return -(pv * Math.pow(1 + r, n) + (pmt === 0 ? 0 : pmt * saved(r, n, t)))
}

/*
 * The parts of a loan are written with what the amounts are worth at its start, (1 + r)^-n, where the rate is above 0:
 * (1 + r)^n is past any number after some periods, and long before that the difference of two such numbers says nothing
 * (IPMT(0.25,252,480,-25000,0,1) was -1250 in one browser and -2199023256802 in another, #1563). Below 0 it is the other
 * way round.
 */

function pvOf(r: number, n: number, pmt: number, f: number, t: number): number {
  if (r === 0) return -(f + pmt * n)
  if (r > 0) return -(f * Math.pow(1 + r, -n) - (pmt * (1 + r * t) * growth(r, -n)) / r)
  return -(f + pmt * saved(r, n, t)) / Math.pow(1 + r, n)
}

function pmtOf(r: number, n: number, pv: number, f: number, t: number): number {
  if (n === 0) throw ERR.NUM
  if (r === 0) return -(pv + f) / n
  if (r > 0) return ((pv + f * Math.pow(1 + r, -n)) * r) / ((1 + r * t) * growth(r, -n))
  return -((f + pv * Math.pow(1 + r, n)) * r) / ((1 + r * t) * growth(r, n))
}

/** interest part of payment `per` (Excel's convention: with payments at the start, period 1 carries none) */
function ipmtOf(r: number, per: number, n: number, pv: number, f: number, t: number): number {
  if (r === 0 || (t === 1 && per <= 1)) return 0
  // what is owed after `k` payments
  const k = per - 1
  const owed =
    r > 0
      ? (pv * growth(r, k - n) - f * Math.pow(1 + r, k - n) * growth(r, -k)) / growth(r, -n)
      : (pv * Math.pow(1 + r, k) * growth(r, n - k) - f * growth(r, k)) / growth(r, n)
  return (-owed * r) / (1 + r * t)
}

/** the rest of payment `per`, what pays the loan off: it grows with the rate from one payment to the next */
function ppmtOf(r: number, per: number, n: number, pv: number, f: number, t: number): number {
  if (r === 0 || (t === 1 && per <= 1)) return pmtOf(r, n, pv, f, t)
  const part = r > 0 ? Math.pow(1 + r, per - 1 - n) / growth(r, -n) : -Math.pow(1 + r, per - 1) / growth(r, n)
  return ((pv + f) * r * part) / (1 + r * t)
}

/**
 * Periods one call may walk through (a schedule of payments, a depreciation): past it the result is #NUM!. The count
 * comes from an argument, and a worker cannot stop a loop of 1e15 turns.
 */
const MAX_PERIODS = 1_000_000

function cum(a: Value[], principal: boolean): number {
  const [r, n, pv, s, e] = [num(a[0]), num(a[1]), num(a[2]), num(a[3]), num(a[4])]
  const t = int(a[5])
  need(r > 0 && n > 0 && pv > 0 && s >= 1 && e >= s && e <= n && (t === 0 || t === 1))
  need(e - s < MAX_PERIODS)
  let sum = 0
  // (the payments between the two, where these are not whole)
  for (let i = Math.ceil(s); i <= e; i++) sum += principal ? ppmtOf(r, i, n, pv, 0, t) : ipmtOf(r, i, n, pv, 0, t)
  return fin(sum)
}

/** IRR-style: sign changes needed, rate > -1 */
function irr(vs: number[], guess: number): number {
  need(vs.some((v) => v > 0) && vs.some((v) => v < 0))
  return solve((r) => vs.reduce((s, v, i) => s + v / Math.pow(1 + r, i), 0), guess, -1)
}

/** values and dates of XNPV / XIRR: same count, none before the first date */
function dated(a: Val[], ev: Ev, vi: number, di: number): [number[], number[]] {
  const vs = ev.toArray(a[vi]).flat().map(num)
  const ds = ev.toArray(a[di]).flat().map((v) => dateFrom(v, 0))
  need(vs.length === ds.length)
  need(ds.every((d) => d >= ds[0]))
  return [vs, ds]
}

// ---------------------------------------------------------------- depreciation

/** DB: declining balance with the rate rounded to 3 decimals, partial first and last year */
function db(cost: number, salv: number, life: number, period: number, month: number): number {
  need(cost >= 0 && salv >= 0 && life > 0 && period > 0 && month >= 1 && month <= 12)
  need(period <= (month < 12 ? life + 1 : life) && period <= MAX_PERIODS)
  if (cost === 0) return 0
  const rate = Math.round((1 - Math.pow(salv / cost, 1 / life)) * 1000) / 1000
  let total = 0
  let dep = 0
  for (let i = 1; i <= period; i++) {
    if (i === 1) dep = (cost * rate * month) / 12
    else if (i > life) dep = ((cost - total) * rate * (12 - month)) / 12
    else dep = (cost - total) * rate
    total += dep
  }
  return dep
}

/**
 * What a thing worth `bal` loses over [s, e] of the `left` periods it has: `f` / `life` of its worth a period, or the
 * straight line over the periods left where that is larger, never below `salv`; and what it is worth at `e`
 */
function declining(bal: number, salv: number, left: number, f: number, life: number, s: number, e: number, noSwitch: boolean): [lost: number, worth: number] {
  let total = 0
  for (let i = 0; i < Math.ceil(e); i++) {
    const room = Math.max(bal - salv, 0)
    // (of a last period shorter than one, the straight line is more than there is to lose: the part up to `e` is not)
    const line = noSwitch ? 0 : room / (left - i)
    const part = f < life ? (bal * f) / life : bal
    const dep = line > part ? line : Math.min(part, room)
    const lo = Math.max(i, s)
    const hi = Math.min(i + 1, e)
    if (hi > lo) total += dep * (hi - lo)
    // (all of it lost, it is worth `salv` to the last digit: nothing is left to lose, not 1E-13)
    bal = hi < i + 1 ? bal - dep * (hi - i) : dep < room ? bal - dep : Math.min(bal, salv)
  }
  return [total, bal]
}

/** VDB: the depreciation over [s, e] */
function vdb(cost: number, salv: number, life: number, s: number, e: number, f: number, noSwitch: boolean): number {
  need(e <= MAX_PERIODS)
  const part = s % 1
  if (noSwitch || !part) return declining(cost, salv, life, f, life, s, e, noSwitch)[0]
  // With the switch, Excel counts the periods anew from a start that is a fraction: the fraction is taken off first,
  // then the whole periods up to the start, then the ones asked for, each with the life that is left by then.
  const lose = (n: number, left: number) => {
    const [lost, worth] = declining(cost, salv, left, f, life, 0, n, false)
    cost = worth
    return lost
  }
  lose(part, life)
  lose(s - part, life - part)
  return lose(e - s, life - s)
}

/**
 * shared checks of AMORLINC / AMORDEGRC; `yf` is the first period's part of a year: with actual days over the length of
 * the year of the purchase or over 365, 29 February being the 28th
 */
function amorArgs(a: Value[]) {
  const cost = num(a[0])
  const bought = date(a[1])
  const first = date(a[2])
  const salv = num(a[3])
  const period = num(a[4])
  const rate = num(a[5])
  const basis = basisOf(a, 6)
  need(basis !== 2 && cost > 0 && salv >= 0 && salv <= cost && period >= 0 && rate > 0 && bought <= first)
  const day = (d: number) => {
    const p = serialToYmd(d)
    return p.m === 2 && p.d === 29 ? d - 1 : d
  }
  const actual = () => (day(first) - day(bought)) / (basis === 1 && daysInMonth(serialToYmd(bought).y, 2) === 29 ? 366 : 365)
  return { cost, salv, period, rate, yf: bought === first ? 0 : basis === 1 || basis === 3 ? actual() : yearfrac(bought, first, basis) }
}

// ---------------------------------------------------------------- coupons

/** the coupon date `steps` periods from the anchor; an anchor on a month end stays on month ends */
function addM(anchor: number, steps: number, months: number): number {
  const p = serialToYmd(anchor)
  const eom = p.d === daysInMonth(p.y, p.m)
  const tot = p.y * 12 + p.m - 1 + steps * months
  const y = Math.floor(tot / 12)
  const m = tot - y * 12 + 1
  const dim = daysInMonth(y, m)
  return ymdToSerial(y, m, eom ? dim : Math.min(p.d, dim))
}

/** length of a regular coupon period in days of the basis (the E of the price formulas) */
const normLen = (ps: number, pe: number, f: number, basis: number) =>
  basis === 1 ? pe - ps : basis === 3 ? 365 / f : 360 / f

interface Coup {
  pcd: number
  ncd: number
  /** coupons still to be paid */
  n: number
  /** days from the previous coupon to settlement */
  A: number
  /** days in the coupon period */
  E: number
  /** days from settlement to the next coupon */
  DSC: number
  /** the part of the period that is still to come, as prices count it: what `A` leaves of `E`, with every basis (#1558) */
  rest: number
}

/**
 * COUPDAYSNC with the US 30/360: the settlement counts as the day it is as an end of the days since the last coupon date,
 * the next coupon date as a 30th on the last of February or on a 31st. For most dates this is what `A` leaves of `E`, but
 * not where a maturity on 28 February of a leap year brings coupon dates to the last of February in other years.
 */
function toCoupon(pcd: number, s: number, ncd: number): number {
  const [p, a, b] = [serialToYmd(pcd), serialToYmd(s), serialToYmd(ncd)]
  const end = (d: DateParts) => d.d === 31 || (d.m === 2 && d.d === daysInMonth(d.y, 2))
  const from = end(a) && (a.m === 2 ? end(p) && p.m === 2 : p.d >= 30) ? 30 : a.d
  return (b.y - a.y) * 360 + (b.m - a.m) * 30 + (end(b) ? 30 : b.d) - from
}

/** coupon dates around settlement counted back from maturity */
function coup(s: number, m: number, f: number, basis: number): Coup {
  const months = 12 / f
  const ys = serialToYmd(s)
  const ym = serialToYmd(m)
  let k = Math.max(0, Math.floor(((ym.y - ys.y) * 12 + ym.m - ys.m) / months) - 1)
  while (addM(m, -k, months) > s) k++
  while (k > 0 && addM(m, -(k - 1), months) <= s) k--
  const pcd = addM(m, -k, months)
  const ncd = addM(m, -(k - 1), months)
  const E = normLen(pcd, ncd, f, basis)
  const A = basisDays(pcd, s, basis)
  const DSC = basis === 0 ? toCoupon(pcd, s, ncd) : basisDays(s, ncd, basis)
  return { pcd, ncd, n: k, A, E, DSC, rest: (E - A) / E }
}

/** common head of the COUP* functions */
function coupArgs(a: Value[]): Coup {
  const s = date(a[0])
  const m = date(a[1])
  const f = freqOf(a[2])
  const b = basisOf(a, 3)
  need(s < m)
  return coup(s, m, f, b)
}

/** PRICE per 100 for a security with regular coupons */
function priceOf(c: Coup, rate: number, yld: number, red: number, f: number): number {
  const cpn = (100 * rate) / f
  const frac = c.rest
  if (c.n === 1) return (red + cpn) / (1 + (frac * yld) / f) - (cpn * c.A) / c.E
  const g = 1 + yld / f
  let p = red / Math.pow(g, c.n - 1 + frac)
  for (let k = 1; k <= c.n; k++) p += cpn / Math.pow(g, k - 1 + frac)
  return p - (cpn * c.A) / c.E
}

function durationOf(c: Coup, coupon: number, yld: number, f: number): number {
  const cpn = (100 * coupon) / f
  const g = 1 + yld / f
  const frac = c.rest
  let pv = 0
  let w = 0
  for (let k = 1; k <= c.n; k++) {
    const t = k - 1 + frac
    const d = (cpn + (k === c.n ? 100 : 0)) / Math.pow(g, t)
    pv += d
    w += (d * t) / f
  }
  return w / pv
}

/** the date `months` from `d`, on the same day or the last one of a shorter month: a row of them stays there (31 August, 28 February, 28 August) */
function step(d: number, months: number): number {
  const p = serialToYmd(d)
  const tot = p.y * 12 + p.m - 1 + months
  const [y, m] = [Math.floor(tot / 12), (tot % 12) + 1]
  return ymdToSerial(y, m, Math.min(p.d, daysInMonth(y, m)))
}

/** how many coupon periods, counted back from `end`, it takes to reach `start` or pass it */
function periodsTo(start: number, end: number, months: number): number {
  let n = 0
  while (addM(end, -n, months) > start) n++
  return n
}

interface OddF {
  s: number
  m: number
  iss: number
  fc: number
  rate: number
  red: number
  f: number
  b: number
}

/**
 * ODDFPRICE: coupons counted back from the first coupon; the odd first period is paid in proportion. Gives the price at a
 * yield: the coupon dates are walked through once, not for each yield that ODDFYIELD tries.
 */
function oddfPrice(o: OddF): (yld: number) => number {
  const months = 12 / o.f
  const cpn = (100 * o.rate) / o.f
  const yf = serialToYmd(o.fc)
  const ym = serialToYmd(o.m)
  // regular coupons after the first one
  const N = Math.max(1, Math.ceil(((ym.y - yf.y) * 12 + ym.m - yf.m) / months - 1e-9))
  const js = periodsTo(o.s, o.fc, months)
  const qs = addM(o.fc, -js, months)
  const qn = addM(o.fc, -(js - 1), months)
  const E = normLen(qs, qn, o.f, o.b)
  const DSC = o.b === 2 || o.b === 3 ? qn - o.s : E - basisDays(qs, o.s, o.b)
  const long = o.iss < addM(o.fc, -1, months)
  // the parts of the first period lie between dates walked back one from the other
  let first = 0
  let accrued = 0
  let late = o.fc
  for (let i = periodsTo(o.iss, o.fc, months); i >= 1; i--) {
    const early = step(late, -months)
    const nl = normLen(early, late, o.f, o.b)
    first += i > 1 || (!long && early === o.iss) ? 1 : basisDays(o.iss, late, o.b) / nl
    const [lo, hi] = [Math.max(o.iss, early), Math.min(o.s, late)]
    if (hi > lo) accrued += basisDays(lo, hi, o.b) / nl
    late = early
  }
  first *= cpn
  accrued *= cpn
  // Of a long first period Excel counts the whole periods from the settlement on. Where the first coupon ends its month, it
  // counts them from the end of the month of the settlement, and takes the way there for a period of its own (#1567)
  let whole = 0
  if (long) {
    const last = (p: { y: number; m: number; d: number }) => p.d === daysInMonth(p.y, p.m)
    const p = serialToYmd(o.s)
    const eom = last(yf) || (yf.m !== 2 && yf.d > 28 && last(p))
    const start = eom ? ymdToSerial(p.y, p.m, daysInMonth(p.y, p.m)) : o.s
    if (o.s < start) whole++
    for (let d = start; (d = eom ? addM(d, 1, months) : step(d, months)) < o.fc; ) whole++
  }
  const t1 = whole + DSC / E
  return (yld) => {
    const g = 1 + yld / o.f
    let p = o.red / Math.pow(g, N + t1) + first / Math.pow(g, t1)
    for (let k = 1; k <= N; k++) p += cpn / Math.pow(g, k + t1)
    return p - accrued
  }
}

function oddfArgs(a: Value[]) {
  const s = date(a[0])
  const m = date(a[1])
  const iss = date(a[2])
  const fc = date(a[3])
  const rate = num(a[4])
  const y = num(a[5])
  const red = num(a[6])
  const f = freqOf(a[7])
  const b = basisOf(a, 8)
  need(rate >= 0 && red > 0 && m > fc && fc > s && s > iss)
  const o: OddF = { s, m, iss, fc, rate, red, f, b }
  return { o, y }
}

/**
 * ODDLPRICE / ODDLYIELD pieces: the last coupon period is paid in proportion, all discounted at once. Its regular periods
 * are counted back from maturity and walked from the last interest date: what is over is in the last of them. Each is
 * measured by its own length, not by a normal one (#1566).
 */
function oddlParts(s: number, m: number, li: number, f: number, b: number) {
  const months = 12 / f
  let [full, toSettle, rest] = [0, 0, 0]
  let early = li
  for (let i = periodsTo(li, m, months); i >= 1; i--) {
    const late = step(early, months)
    const len = basisDays(early, late, b, true)
    const paid = i > 1 ? 1 : basisDays(early, m, b, true) / len
    full += paid
    if (late < s) toSettle += paid
    else if (early < s) toSettle += basisDays(early, s, b) / len
    const [lo, hi] = [Math.max(s, early), Math.min(m, late)]
    if (hi > lo) rest += basisDays(lo, hi, b) / len
    early = late
  }
  return { full, toSettle, rest }
}

// ---------------------------------------------------------------- security helpers

/**
 * The years from issue to maturity (`whole`), to settlement (`past`) and from there on (`rest`): two are counted and the
 * third is their difference, all by the length of a year from issue to settlement (#1568). An issue date may follow the
 * settlement: `past` is negative then.
 */
function matSpans(iss: number, s: number, m: number, b: number): { whole: number; past: number; rest: number } {
  const days = (x: number, y: number) => (x <= y ? basisDays(x, y, b) : -basisDays(y, x, b))
  const year = iss <= s ? basisYear(iss, s, b) : basisYear(s, iss, b)
  const whole = days(iss, m) / year
  const past = days(iss, s) / year
  return { whole, past, rest: whole - past }
}

/**
 * The coupon periods ACCRINT pays from issue to settlement (#1565): the days since the last interest date (before the first
 * one: since a period before it, less than none if the settlement is earlier still) over the length of the period that ends
 * at the first interest date, and the periods before: a whole one is 1, the one the issue date is in goes by its days.
 *
 * With `calc` FALSE, Excel's page speaks of the interest since the first interest date. What Excel does (#1564): it counts
 * the days since a period before the first interest date, in one, and leaves out the whole periods before that.
 */
function accrued(iss: number, first: number, s: number, f: number, b: number, calc: boolean): number {
  const months = 12 / f
  let k = -1
  if (calc) while (addM(first, k + 1, months) <= s) k++
  let from = addM(first, k, months)
  let n = basisDays(Math.max(iss, from), s, b) / normLen(addM(first, -1, months), first, f, b)
  while (from > iss) {
    const before = addM(first, --k, months)
    if (iss > before) n += basisDays(iss, from, b) / normLen(before, from, f, b)
    else if (calc) n++
    from = before
  }
  return n
}

/** head of the discount-security functions: settlement < maturity, basis */
function discArgs(a: Value[]) {
  const s = date(a[0])
  const m = date(a[1])
  const x = num(a[2])
  const y = num(a[3])
  const b = basisOf(a, 4)
  need(s < m && x > 0 && y > 0)
  return { x, y, f: yearfrac(s, m, b) }
}

/** T-bill head: days to maturity, at most a year */
function tbill(a: Value[]): number {
  const s = date(a[0])
  const m = date(a[1])
  const p = serialToYmd(s)
  need(s < m && m <= ymdToSerial(p.y + 1, p.m, Math.min(p.d, daysInMonth(p.y + 1, p.m))))
  return m - s
}

export const FINANCIAL: Record<string, FnDef> = {
  // ---- annuities
  FV: S(3, 5, (a) => fin(fv(num(a[0]), num(a[1]), num(a[2]), opt(a, 3, 0), typ(a, 4)))),
  PV: S(3, 5, (a) => fin(pvOf(num(a[0]), num(a[1]), num(a[2]), opt(a, 3, 0), typ(a, 4)))),
  PMT: S(3, 5, (a) => fin(pmtOf(num(a[0]), num(a[1]), num(a[2]), opt(a, 3, 0), typ(a, 4)))),
  NPER: S(3, 5, (a) => {
    const [r, p, pv] = [num(a[0]), num(a[1]), num(a[2])]
    const f = opt(a, 3, 0)
    const t = typ(a, 4)
    if (r === 0) {
      need(p !== 0)
      return fin(-(pv + f) / p)
    }
    const z = (p * (1 + r * t)) / r
    return fin(Math.log1p(-(f + pv) / (z + pv)) / Math.log1p(r))
  }),
  RATE: S(3, 6, (a) => {
    const [n, p, pv] = [num(a[0]), num(a[1]), num(a[2])]
    const f = opt(a, 3, 0)
    const t = typ(a, 4)
    need(n > 0)
    // By what the amounts are worth at the start, not at the end: there all that was lent comes to 0 near -100 %, which is
    // no rate but was taken for one (#1562)
    const off = (r: number) => pv - pvOf(r, n, p, f, t)
    const guess = opt(a, 5, 0.1)
    // (what is paid all one way has no rate; nor is there one to tell when all is paid back at once: every rate fits)
    need([pv, p, f].some((x) => x > 0) && [pv, p, f].some((x) => x < 0))
    const none = 1e-12 * (Math.abs(p) + Math.abs(pv) + Math.abs(f))
    need(Math.abs(off(guess)) > none || Math.abs(off(guess + 0.5)) > none)
    const found = guard(() => solve(off, guess, -1))
    if (typeof found === 'number') return fin(found)
    // two rates close to each other (money comes at both ends): the search from the other end sees them, but there -100 %
    // looks like a rate as well
    const r = solve((x) => off(x) * Math.pow(1 + x, n), guess, -1)
    need(Math.abs(off(r)) <= 1e-9 * (n * Math.abs(p) + Math.abs(pv) + Math.abs(f)))
    return fin(r)
  }),
  IPMT: S(4, 6, (a) => {
    const [r, per, n] = [num(a[0]), num(a[1]), num(a[2])]
    need(per >= 1 && per <= n)
    return fin(ipmtOf(r, per, n, num(a[3]), opt(a, 4, 0), typ(a, 5)))
  }),
  PPMT: S(4, 6, (a) => {
    const [r, per, n] = [num(a[0]), num(a[1]), num(a[2])]
    need(per >= 1 && per <= n)
    return fin(ppmtOf(r, per, n, num(a[3]), opt(a, 4, 0), typ(a, 5)))
  }),
  ISPMT: S(4, 4, (a) => {
    const [r, per, n, pv] = [num(a[0]), num(a[1]), num(a[2]), num(a[3])]
    if (n === 0) throw ERR.DIV0
    return fin(pv * r * (per / n - 1))
  }),
  CUMIPMT: S(6, 6, (a) => cum(a, false)),
  CUMPRINC: S(6, 6, (a) => cum(a, true)),
  NPV: AG(2, INF, (a, ev) => {
    const r = num(ev.scalar(a[0]))
    if (r === -1) throw ERR.DIV0
    const vs = nums(a.slice(1), ev)
    return fin(vs.reduce((s, v, i) => s + v / Math.pow(1 + r, i + 1), 0))
  }),
  IRR: AG(1, 2, (a, ev) => {
    const g = a.length > 1 ? ev.scalar(a[1]) : null
    return fin(irr(nums([a[0]], ev), g === null ? 0.1 : num(g)))
  }),
  MIRR: AG(3, 3, (a, ev) => {
    const vs = nums([a[0]], ev)
    const fr = num(ev.scalar(a[1]))
    const rr = num(ev.scalar(a[2]))
    const n = vs.length
    if (!vs.some((v) => v > 0) || !vs.some((v) => v < 0)) throw ERR.DIV0
    let pos = 0
    let neg = 0
    vs.forEach((v, i) => {
      if (v > 0) pos += v * Math.pow(1 + rr, n - 1 - i)
      else neg += v / Math.pow(1 + fr, i)
    })
    return fin(Math.pow(pos / -neg, 1 / (n - 1)) - 1)
  }),
  XNPV: AG(3, 3, (a, ev) => {
    const r = num(ev.scalar(a[0]))
    const [vs, ds] = dated(a, ev, 1, 2)
    need(r > -1)
    return fin(vs.reduce((s, v, i) => s + v / Math.pow(1 + r, (ds[i] - ds[0]) / 365), 0))
  }),
  XIRR: AG(2, 3, (a, ev) => {
    const [vs, ds] = dated(a, ev, 0, 1)
    const g = a.length > 2 ? ev.scalar(a[2]) : null
    need(vs.some((v) => v > 0) && vs.some((v) => v < 0))
    const f = (r: number) => vs.reduce((s, v, i) => s + v / Math.pow(1 + r, (ds[i] - ds[0]) / 365), 0)
    return fin(solve(f, g === null ? 0.1 : num(g), -1))
  }),
  FVSCHEDULE: AG(2, 2, (a, ev) => {
    let p = num(ev.scalar(a[0]))
    for (const v of ev.toArray(a[1]).flat()) {
      if (v instanceof FormulaError) throw v
      if (v === null) continue
      if (typeof v !== 'number') throw ERR.VALUE
      p *= 1 + v
    }
    return fin(p)
  }),
  EFFECT: S(2, 2, ([r, n]) => {
    const [nom, p] = [num(r), int(n)]
    need(nom > 0 && p >= 1)
    return fin(growth(nom / p, p))
  }),
  NOMINAL: S(2, 2, ([r, n]) => {
    const [eff, p] = [num(r), int(n)]
    need(eff > 0 && p >= 1)
    return fin(p * growth(eff, 1 / p))
  }),
  RRI: S(3, 3, ([n, pv, f]) => {
    const [np, p, fu] = [num(n), num(pv), num(f)]
    need(np > 0 && p !== 0)
    return fin(Math.pow(fu / p, 1 / np) - 1)
  }),
  PDURATION: S(3, 3, ([r, pv, f]) => {
    const [rate, p, fu] = [num(r), num(pv), num(f)]
    need(rate > 0 && p > 0 && fu > 0)
    return fin((Math.log(fu) - Math.log(p)) / Math.log1p(rate))
  }),
  DOLLARDE: S(2, 2, ([d, f]) => {
    const x = num(d)
    const fr = int(f)
    need(fr >= 0)
    if (fr === 0) throw ERR.DIV0
    const whole = Math.trunc(x)
    const digits = Math.ceil(Math.log10(fr))
    return Number((whole + ((x - whole) * Math.pow(10, digits)) / fr).toPrecision(15))
  }),
  DOLLARFR: S(2, 2, ([d, f]) => {
    const x = num(d)
    const fr = int(f)
    need(fr >= 0)
    if (fr === 0) throw ERR.DIV0
    const whole = Math.trunc(x)
    const digits = Math.ceil(Math.log10(fr))
    return Number((whole + ((x - whole) * fr) / Math.pow(10, digits)).toPrecision(15))
  }),

  // ---- depreciation
  SLN: S(3, 3, ([c, s, l]) => {
    const life = num(l)
    if (life === 0) throw ERR.DIV0
    return fin((num(c) - num(s)) / life)
  }),
  SYD: S(4, 4, ([c, s, l, p]) => {
    const [cost, salv, life, per] = [num(c), num(s), num(l), num(p)]
    need(life > 0 && per > 0 && per <= life)
    return fin(((cost - salv) * (life - per + 1) * 2) / (life * (life + 1)))
  }),
  DB: S(4, 5, (a) => {
    // (a period below 1 is the first)
    const per = num(a[3])
    return fin(db(num(a[0]), num(a[1]), num(a[2]), per > 0 ? Math.max(1, Math.trunc(per)) : 0, Math.floor(opt(a, 4, 12) + NEARLY)))
  }),
  DDB: S(4, 5, (a) => {
    const [cost, salv, life, per] = [num(a[0]), num(a[1]), num(a[2]), num(a[3])]
    const f = opt(a, 4, 2)
    need(cost >= 0 && salv >= 0 && life > 0 && per > 0 && per <= life && f > 0)
    // Excel puts a period that is not whole into its formula as it is; one below 1 is the first (#1674)
    const rate = Math.min(f / life, 1)
    const worth = cost * Math.pow(1 - rate, Math.max(per, 1) - 1)
    return fin(Math.max(Math.min(worth * rate, worth - salv), 0))
  }),
  VDB: S(5, 7, (a) => {
    const [cost, salv, life, s, e] = [num(a[0]), num(a[1]), num(a[2]), num(a[3]), num(a[4])]
    const f = opt(a, 5, 2)
    const ns = a.length > 6 && a[6] !== null ? bool(a[6]) : false
    need(cost >= 0 && salv >= 0 && life > 0 && s >= 0 && e >= s && e <= life && f >= 0)
    return fin(vdb(cost, salv, life, s, e, f, ns))
  }),
  AMORLINC: S(6, 7, (a) => {
    const { cost, salv, period, rate, yf: y0 } = amorArgs(a)
    const one = cost * rate
    const first = Math.min(y0 * one, cost - salv)
    if (period === 0) return first
    // (between the first period and the next Excel gives a whole one, even where nothing is left)
    if (period < 1) return one
    return Math.min(one, Math.max(0, cost - salv - first - one * (Math.trunc(period) - 1)))
  }, [1, 2]),
  AMORDEGRC: S(6, 7, (a) => {
    const { cost, salv, period, rate, yf: y0 } = amorArgs(a)
    const life = 1 / rate
    // Microsoft: lives of 0-3 and 4-5 years have no coefficient
    need(life >= 3 && !(life > 4 && life < 5) && period <= MAX_PERIODS)
    const k = life <= 4 ? 1.5 : life <= 6 ? 2 : 2.5
    const r = rate * k
    // the last two periods of the life share what is left before them, then there is nothing (#1675); a thing worth less than
    // its salvage value loses no more
    const end = Math.ceil(life - 1e-9)
    if (cost === salv || period >= end || (period > 0 && period < 1)) return 0
    const whole = (x: number) => Math.floor(Number(x.toPrecision(13)) + 0.5)
    let dep = whole(Math.min(y0 * r * cost, cost - salv))
    let c = cost - dep
    for (let n = 1; n <= period; n++) {
      dep = c < salv ? 0 : n >= end - 2 ? (n === end - 2 ? c / 2 : c) : r * c
      c -= dep
    }
    return whole(dep)
  }, [1, 2]),

  // ---- coupons
  COUPDAYBS: S(3, 4, (a) => coupArgs(a).A, [0, 1]),
  COUPDAYS: S(3, 4, (a) => coupArgs(a).E, [0, 1]),
  COUPDAYSNC: S(3, 4, (a) => coupArgs(a).DSC, [0, 1]),
  COUPNCD: S(3, 4, (a) => coupArgs(a).ncd, [0, 1]),
  COUPPCD: S(3, 4, (a) => coupArgs(a).pcd, [0, 1]),
  COUPNUM: S(3, 4, (a) => coupArgs(a).n, [0, 1]),

  // ---- securities with periodic interest
  PRICE: S(6, 7, (a) => {
    const [s, m, rate, yld, red] = [date(a[0]), date(a[1]), num(a[2]), num(a[3]), num(a[4])]
    const f = freqOf(a[5])
    const b = basisOf(a, 6)
    need(yld >= 0 && rate >= 0 && red > 0 && s < m)
    return fin(priceOf(coup(s, m, f, b), rate, yld, red, f))
  }, [0, 1]),
  YIELD: S(6, 7, (a) => {
    const [s, m, rate, pr, red] = [date(a[0]), date(a[1]), num(a[2]), num(a[3]), num(a[4])]
    const f = freqOf(a[5])
    const b = basisOf(a, 6)
    need(rate >= 0 && pr > 0 && red > 0 && s < m)
    const c = coup(s, m, f, b)
    if (c.n === 1) {
      const acc = pr / 100 + ((c.A / c.E) * rate) / f
      return fin((((red / 100 + rate / f - acc) / acc) * f) / c.rest)
    }
    return fin(solve((y) => priceOf(c, rate, y, red, f) - pr, rate > 0 ? rate : 0.05, -f))
  }, [0, 1]),
  DURATION: S(5, 6, (a) => {
    const [s, m, cp, yld] = [date(a[0]), date(a[1]), num(a[2]), num(a[3])]
    const f = freqOf(a[4])
    const b = basisOf(a, 5)
    need(cp >= 0 && yld >= 0 && s < m)
    return fin(durationOf(coup(s, m, f, b), cp, yld, f))
  }, [0, 1]),
  MDURATION: S(5, 6, (a) => {
    const [s, m, cp, yld] = [date(a[0]), date(a[1]), num(a[2]), num(a[3])]
    const f = freqOf(a[4])
    const b = basisOf(a, 5)
    need(cp >= 0 && yld >= 0 && s < m)
    return fin(durationOf(coup(s, m, f, b), cp, yld, f) / (1 + yld / f))
  }, [0, 1]),

  // ---- odd first / last period
  ODDFPRICE: S(8, 9, (a) => {
    const { o, y } = oddfArgs(a)
    need(y >= 0)
    return fin(oddfPrice(o)(y))
  }, [0, 1, 2, 3]),
  ODDFYIELD: S(8, 9, (a) => {
    const { o, y: pr } = oddfArgs(a)
    need(pr > 0)
    const price = oddfPrice(o)
    return fin(solve((y) => price(y) - pr, o.rate > 0 ? o.rate : 0.05, -o.f))
  }, [0, 1, 2, 3]),
  ODDLPRICE: S(7, 8, (a) => {
    const [s, m, li, rate, yld, red] = [date(a[0]), date(a[1]), date(a[2]), num(a[3]), num(a[4]), num(a[5])]
    const f = freqOf(a[6])
    const b = basisOf(a, 7)
    need(rate >= 0 && yld >= 0 && red > 0 && m > s && s > li)
    const c = (100 * rate) / f
    const q = oddlParts(s, m, li, f, b)
    return fin((red + c * q.full) / (1 + (q.rest * yld) / f) - c * q.toSettle)
  }, [0, 1, 2]),
  ODDLYIELD: S(7, 8, (a) => {
    const [s, m, li, rate, pr, red] = [date(a[0]), date(a[1]), date(a[2]), num(a[3]), num(a[4]), num(a[5])]
    const f = freqOf(a[6])
    const b = basisOf(a, 7)
    need(rate >= 0 && pr > 0 && red > 0 && m > s && s > li)
    const c = (100 * rate) / f
    const q = oddlParts(s, m, li, f, b)
    const dirty = pr + c * q.toSettle
    return fin((((red + c * q.full - dirty) / dirty) * f) / q.rest)
  }, [0, 1, 2]),

  // ---- securities at maturity / discount
  ACCRINT: S(6, 8, (a) => {
    const [iss, first, s, rate] = [date(a[0]), date(a[1]), date(a[2]), num(a[3])]
    const par = a[4] === null ? 1000 : num(a[4])
    const f = freqOf(a[5])
    const b = basisOf(a, 6)
    const calc = a.length > 7 ? bool(a[7]) : true
    need(rate > 0 && par > 0 && iss < s)
    return fin(((par * rate) / f) * accrued(iss, first, s, f, b, calc || s <= first))
  }, [0, 1, 2]),
  ACCRINTM: S(4, 5, (a) => {
    const [iss, s, rate] = [date(a[0]), date(a[1]), num(a[2])]
    const par = a[3] === null ? 1000 : num(a[3])
    const b = basisOf(a, 4)
    need(rate > 0 && par > 0 && iss < s)
    return fin(par * rate * yearfrac(iss, s, b))
  }, [0, 1]),
  DISC: S(4, 5, (a) => {
    const { x, y, f } = discArgs(a)
    return fin((y - x) / y / f)
  }, [0, 1]),
  PRICEDISC: S(4, 5, (a) => {
    const { x, y, f } = discArgs(a)
    return fin(y - x * y * f)
  }, [0, 1]),
  YIELDDISC: S(4, 5, (a) => {
    const { x, y, f } = discArgs(a)
    return fin((y - x) / x / f)
  }, [0, 1]),
  INTRATE: S(4, 5, (a) => {
    const { x, y, f } = discArgs(a)
    return fin((y - x) / x / f)
  }, [0, 1]),
  RECEIVED: S(4, 5, (a) => {
    const { x, y, f } = discArgs(a)
    return fin(x / (1 - y * f))
  }, [0, 1]),
  PRICEMAT: S(5, 6, (a) => {
    const [s, m, iss, rate, yld] = [date(a[0]), date(a[1]), date(a[2]), num(a[3]), num(a[4])]
    const b = basisOf(a, 5)
    need(rate >= 0 && yld >= 0 && s < m)
    const y = matSpans(iss, s, m, b)
    return fin((100 + y.whole * rate * 100) / (1 + y.rest * yld) - y.past * rate * 100)
  }, [0, 1, 2]),
  YIELDMAT: S(5, 6, (a) => {
    const [s, m, iss, rate, pr] = [date(a[0]), date(a[1]), date(a[2]), num(a[3]), num(a[4])]
    const b = basisOf(a, 5)
    need(rate >= 0 && pr > 0 && s < m)
    const y = matSpans(iss, s, m, b)
    const dirty = pr / 100 + y.past * rate
    return fin((1 + y.whole * rate - dirty) / dirty / y.rest)
  }, [0, 1, 2]),
  TBILLPRICE: S(3, 3, (a) => {
    const d = num(a[2])
    const days = tbill(a)
    need(d > 0)
    const p = 100 * (1 - (d * days) / 360)
    need(p > 0)
    return p
  }, [0, 1]),
  TBILLYIELD: S(3, 3, (a) => {
    const pr = num(a[2])
    const days = tbill(a)
    need(pr > 0)
    return fin((((100 - pr) / pr) * 360) / days)
  }, [0, 1]),
  TBILLEQ: S(3, 3, (a) => {
    const d = num(a[2])
    const days = tbill(a)
    need(d > 0)
    if (days <= 182) {
      need(360 - d * days > 0)
      return fin((365 * d) / (360 - d * days))
    }
    // more than half a year: the bond-equivalent yield solves a quadratic
    const p = 100 * (1 - (d * days) / 360)
    need(p > 0)
    const t = days / 365
    return fin((-t + Math.sqrt(t * t - (2 * t - 1) * (1 - 100 / p))) / (t - 0.5))
  }, [0, 1]),
  EUROCONVERT: S(3, 5, (a) => {
    const n = num(a[0])
    const from = EURO[str(a[1]).toUpperCase()]
    const to = EURO[str(a[2]).toUpperCase()]
    const full = a.length > 3 && a[3] !== null ? bool(a[3]) : false
    const tri = a.length > 4 && a[4] !== null ? int(a[4]) : undefined
    if (!from || !to || (tri !== undefined && tri < 3)) throw ERR.VALUE
    if (from === to) return n
    // through the euro: the amount in euros (rounded when asked), then in the currency asked
    let euro = n / from[0]
    if (tri !== undefined && from[0] !== 1) euro = roundHalf(euro, tri)
    const res = euro * to[0]
    return fin(full ? res : roundHalf(res, to[1]))
  }),
}

/** the currencies the euro replaced: how many make one euro (the rates the EU fixed), and the decimals an amount is computed to */
const EURO: Record<string, [number, number]> = {
  BEF: [40.3399, 0],
  LUF: [40.3399, 0],
  DEM: [1.95583, 2],
  ESP: [166.386, 0],
  FRF: [6.55957, 2],
  IEP: [0.787564, 2],
  ITL: [1936.27, 0],
  NLG: [2.20371, 2],
  ATS: [13.7603, 2],
  PTE: [200.482, 0],
  FIM: [5.94573, 2],
  GRD: [340.75, 0],
  SIT: [239.64, 2],
  EUR: [1, 2],
}
