/** Special functions the statistical and engineering functions are made of: gamma, error function, incomplete gamma and beta, the normal law. */

const EPS = 1e-16
const TINY = 1e-300
const SQRT2 = Math.SQRT2
const SQRT2PI = Math.sqrt(2 * Math.PI)
const LN_SQRT2PI = 0.5 * Math.log(2 * Math.PI)

// Lanczos approximation (g = 7, 9 terms): about 15 significant digits
const LG = 7
const LC = [
  0.99999999999980993, 676.5203681218851, -1259.1392167224028, 771.32342877765313, -176.61502916214059, 12.507343278686905, -0.13857109526572012,
  9.9843695780195716e-6, 1.5056327351493116e-7,
]

/** ln |Γ(x)|. Infinity at 0 and the negative integers. */
export function gammaln(x: number): number {
  if (x <= 0 && Number.isInteger(x)) return Infinity
  // reflection: Γ(x) Γ(1 - x) = π / sin(πx)
  if (x < 0.5) return Math.log(Math.PI / Math.abs(Math.sin(Math.PI * x))) - gammaln(1 - x)
  const z = x - 1
  let a = LC[0]
  for (let i = 1; i < 9; i++) a += LC[i] / (z + i)
  const t = z + LG + 0.5
  return LN_SQRT2PI + (z + 0.5) * Math.log(t) - t + Math.log(a)
}

const FACT: number[] = [1]
for (let i = 1; i <= 170; i++) FACT.push(FACT[i - 1] * i)

/** n! for an integer 0 ≤ n ≤ 170 (exact as far as a number goes); Infinity past it */
export function factorial(n: number): number {
  return n <= 170 ? FACT[n] : Infinity
}

/** Γ(x). NaN at 0 and the negative integers, ±Infinity where it overflows. */
export function gamma(x: number): number {
  if (Number.isInteger(x)) {
    if (x <= 0) return NaN
    if (x <= 171) return FACT[x - 1]
    return Infinity
  }
  if (x < 0.5) return Math.PI / (Math.sin(Math.PI * x) * gamma(1 - x))
  if (x > 171.7) return Infinity
  const z = x - 1
  let a = LC[0]
  for (let i = 1; i < 9; i++) a += LC[i] / (z + i)
  const t = z + LG + 0.5
  // (t^(z+0.5) alone overflows before the product does)
  const p = Math.pow(t, (z + 0.5) / 2)
  return SQRT2PI * p * Math.exp(-t) * p * a
}

// Γ of a large argument is a very large number, and what the laws below take of it is the small difference of a few of
// them: gammaln(1e10) - gammaln(1e10 - 0.5) has six digits left. From here on the large parts are taken out by hand.
const SMALL = 10

/** ln Γ(z) less Stirling's formula, (z - 1/2) ln z - z + ln √(2π): 1 / 12z and smaller */
function stirling(z: number): number {
  if (z < 15) return gammaln(z) - (z - 0.5) * Math.log(z) + z - LN_SQRT2PI
  const q = 1 / (z * z)
  return (1 / 12 - (1 / 360 - (1 / 1260 - (1 / 1680 - q / 1188) * q) * q) * q) / z
}

/** x ln(x / m) - x + m, 0 where x is m. `d` is x - m: near each other that is all that counts, and the caller knows it better. */
function deviance(x: number, m: number, d: number): number {
  if (m <= 0) return Infinity
  if (Math.abs(d) >= 0.1 * (x + m)) return x * Math.log(x / m || TINY) - d
  const v = d / (x + m)
  let sum = d * v
  let term = 2 * x * v
  for (let k = 3; k < 100; k += 2) {
    term *= v * v
    const next = sum + term / k
    if (next === sum) break
    sum = next
  }
  return sum
}

/** ln B(a, b) */
export function lnBeta(a: number, b: number): number {
  if (a + b < SMALL) return gammaln(a) + gammaln(b) - gammaln(a + b)
  if (a < b) return lnBeta(b, a)
  return LN_SQRT2PI + (b - 0.5) * Math.log(b) - b * Math.log(a) - (a + b - 0.5) * Math.log1p(b / a) + stirling(a) + stirling(b) - stirling(a + b)
}

/** x^a e^-x / Γ(a), what the densities of the gamma, chi-square and Poisson laws are made of. `d` is a - x. */
export function gammaPower(a: number, x: number, d = a - x): number {
  if (x <= 0) return 0
  if (a < SMALL) return Math.exp(-x + a * Math.log(x) - gammaln(a))
  return Math.sqrt(a / (2 * Math.PI)) * Math.exp(-stirling(a) - deviance(a, x, d))
}

/** x^a y^b / B(a, b) with y = 1 - x, the same for the beta, F, t and binomial laws. `d` is a y - b x: 0 at the mean. */
export function betaPower(x: number, y: number, a: number, b: number, d = a * y - b * x): number {
  if (x <= 0 || y <= 0) return 0
  const n = a + b
  if (n < SMALL) return Math.exp(a * Math.log(x) + b * Math.log(y) - lnBeta(a, b))
  return Math.sqrt((a * (b / n)) / (2 * Math.PI)) * Math.exp(stirling(n) - stirling(a) - stirling(b) - deviance(a, n * x, d) - deviance(b, n * y, -d))
}

/**
 * The area under a density from a point outwards: `f(u)` at the distance u, falling on a scale of about `scale`. For
 * the laws with very large parameters, whose series take a term for each of √a steps: these are 59 for any of them.
 */
function tail(f: (u: number) => number, scale: number): number {
  let sum = 0
  // u = e^(t - e^-t): the sum over equal steps of t has all digits
  for (let k = -28; k <= 30; k++) {
    const e = Math.exp(-k / 8)
    const u = scale * Math.exp(k / 8 - e)
    sum += f(u) * u * (1 + e)
  }
  return sum / 8
}
/** from here on (for the beta law: both parameters) by `tail` */
const LARGE = 1e4

/** C(n, k) for integers (exact while it fits a number) */
export function choose(n: number, k: number): number {
  if (k < 0 || k > n) return 0
  k = Math.min(k, n - k)
  let r = 1
  for (let i = 1; i <= k && r !== Infinity; i++) r = (r * (n - k + i)) / i
  return Math.round(r) === r || r > 2 ** 53 ? r : Math.round(r)
}

/** regularized lower incomplete gamma P(a, x), a > 0 */
export function gammaP(a: number, x: number): number {
  if (x <= 0) return 0
  if (a > LARGE) return x < a ? gammaTail(a, x) : 1 - gammaTail(a, x)
  if (x < a + 1) return gammaSeries(a, x)
  return 1 - gammaCf(a, x)
}

/** regularized upper incomplete gamma Q(a, x) = 1 - P(a, x), a > 0: keeps its digits where P is close to 1 */
export function gammaQ(a: number, x: number): number {
  if (x <= 0) return 1
  if (a > LARGE) return x < a ? 1 - gammaTail(a, x) : gammaTail(a, x)
  if (x < a + 1) return 1 - gammaSeries(a, x)
  return gammaCf(a, x)
}

/** the smaller side: P(a, x) below a, Q(a, x) from a on */
function gammaTail(a: number, x: number): number {
  const d = a - x
  const out = d > 0 ? -1 : 1
  const f = (u: number) => {
    const at = x + out * u
    return at > 0 ? gammaPower(a, at, d - out * u) / at : 0
  }
  return f(0) && tail(f, 1 / (Math.abs(d) / x + 1 / Math.sqrt(a)))
}

function gammaSeries(a: number, x: number): number {
  const p = gammaPower(a, x)
  if (p === 0) return 0
  let ap = a
  let del = 1 / a
  let sum = del
  for (let n = 0; n < 100000; n++) {
    ap++
    del *= x / ap
    sum += del
    if (Math.abs(del) < Math.abs(sum) * EPS) break
  }
  return sum * p
}

function gammaCf(a: number, x: number): number {
  const p = gammaPower(a, x)
  if (p === 0) return 0
  // modified Lentz
  let b = x + 1 - a
  let c = 1 / TINY
  let d = 1 / b
  let h = d
  for (let i = 1; i < 100000; i++) {
    const an = -i * (i - a)
    b += 2
    d = an * d + b
    if (Math.abs(d) < TINY) d = TINY
    c = b + an / c
    if (Math.abs(c) < TINY) c = TINY
    d = 1 / d
    const del = d * c
    h *= del
    if (Math.abs(del - 1) < EPS) break
  }
  return p * h
}

/** error function */
export function erf(x: number): number {
  if (x === 0) return 0
  if (!Number.isFinite(x)) return x > 0 ? 1 : -1
  const ax = Math.abs(x)
  let r: number
  if (ax < 2.5) {
    // Maclaurin series: 2/√π Σ (-1)^n x^(2n+1) / (n! (2n+1))
    const x2 = ax * ax
    let term = ax
    let sum = ax
    for (let n = 1; n < 200; n++) {
      term *= -x2 / n
      const add = term / (2 * n + 1)
      sum += add
      if (Math.abs(add) < Math.abs(sum) * EPS) break
    }
    r = (2 / Math.sqrt(Math.PI)) * sum
  } else r = 1 - gammaCf(0.5, ax * ax)
  return x < 0 ? -r : r
}

/** complementary error function 1 - erf(x), with its digits kept in the tail */
export function erfc(x: number): number {
  if (x < 0) return 2 - erfc(-x)
  if (x < 0.5) return 1 - erf(x)
  if (x > 27) return 0
  return gammaQ(0.5, x * x)
}

/** regularized incomplete beta I_x(a, b), a, b > 0. `y` is 1 - x, for a caller who knows it with more digits. */
export function betaI(x: number, a: number, b: number, y = 1 - x): number {
  if (x <= 0) return 0
  if (y <= 0) return 1
  if (a > LARGE && b > LARGE) return a * y > b * x ? betaTail(x, y, a, b) : 1 - betaTail(y, x, b, a)
  const p = betaPower(x, y, a, b)
  // the fraction ends soon for an x below (a + 1) / (a + b + 2): asked this way, for an x that differs from 1 in `y` only
  const below = a * y - b * x + 1 > 2 * x
  if (p === 0) return below ? 0 : 1
  if (below) return Math.min(p / betaCf(x, y, a, b), 1)
  const rest = 1 - p / betaCf(y, x, b, a)
  // (next to nothing all the same, for a very small b: only the rounding of 1 is left there. Near x = 1 the fraction asked
  // the other way does not end)
  return rest < 0.01 && y > 1e-4 ? p / betaCf(x, y, a, b) : Math.max(rest, 0)
}

/** I_x(a, b) below the mean */
function betaTail(x: number, y: number, a: number, b: number): number {
  const n = a + b
  const d = a * y - b * x
  const f = (u: number) => (u < x ? betaPower(x - u, y + u, a, b, d + n * u) / ((x - u) * (y + u)) : 0)
  return f(0) && tail(f, 1 / (d / (x * y) + Math.sqrt(n / (x * y))))
}

/**
 * The continued fraction I_x(a, b) is `betaPower` divided by (its even part, modified Lentz). The common form begins
 * with 1 - (a + b) x / (a + 1), which has no digits left when a is large and x next to 1; here that is a y - b x.
 */
function betaCf(x: number, y: number, a: number, b: number): number {
  const d = a * y - b * x
  let h = (a * (d + 1)) / (a + 1)
  if (h === 0) h = TINY
  let c = h
  let e = 0
  for (let m = 1; m < 100000; m++) {
    const k = a + 2 * m
    // (m - 1 first: an `a` of 1e-20 is lost in a + 1)
    const before = a + (2 * m - 1)
    const t = (m * (b - m) * x) / before
    const an = (((a + (m - 1)) / before) * (a + b + (m - 1)) * x) * t
    const bn = m + t + ((a + m) / (k + 1)) * (d + 1 + m * (1 + y))
    e = bn + an * e
    if (Math.abs(e) < TINY) e = TINY
    c = bn + an / c
    if (Math.abs(c) < TINY) c = TINY
    e = 1 / e
    const del = c * e
    h *= del
    if (Math.abs(del - 1) < EPS) break
  }
  return h
}

/** density of the standard normal law */
export function normPdf(z: number): number {
  return Math.exp(-0.5 * z * z) / SQRT2PI
}

/** distribution function of the standard normal law */
export function normCdf(z: number): number {
  return 0.5 * erfc(-z / SQRT2)
}

const NA = [-3.969683028665376e1, 2.209460984245205e2, -2.759285104469687e2, 1.38357751867269e2, -3.066479806614716e1, 2.506628277459239]
const NB = [-5.447609879822406e1, 1.615858368580409e2, -1.556989798598866e2, 6.680131188771972e1, -1.328068155288572e1]
const NC = [-7.784894002430293e-3, -3.223964580411365e-1, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783]
const ND = [7.784695709041462e-3, 3.224671290700398e-1, 2.445134137142996, 3.754408661907416]

/** inverse of the standard normal distribution function, 0 < p < 1 (Acklam's approximation, refined to full precision) */
export function normInv(p: number): number {
  if (p <= 0) return -Infinity
  if (p >= 1) return Infinity
  let x: number
  if (p < 0.02425) {
    const q = Math.sqrt(-2 * Math.log(p))
    x = (((((NC[0] * q + NC[1]) * q + NC[2]) * q + NC[3]) * q + NC[4]) * q + NC[5]) / ((((ND[0] * q + ND[1]) * q + ND[2]) * q + ND[3]) * q + 1)
  } else if (p <= 1 - 0.02425) {
    const q = p - 0.5
    const r = q * q
    x = ((((((NA[0] * r + NA[1]) * r + NA[2]) * r + NA[3]) * r + NA[4]) * r + NA[5]) * q) / (((((NB[0] * r + NB[1]) * r + NB[2]) * r + NB[3]) * r + NB[4]) * r + 1)
  } else {
    const q = Math.sqrt(-2 * Math.log1p(-p))
    x = -(((((NC[0] * q + NC[1]) * q + NC[2]) * q + NC[3]) * q + NC[4]) * q + NC[5]) / ((((ND[0] * q + ND[1]) * q + ND[2]) * q + ND[3]) * q + 1)
  }
  // two steps of Halley's method on the distribution function
  for (let k = 0; k < 2; k++) {
    const e = normCdf(x) - p
    const u = e * SQRT2PI * Math.exp((x * x) / 2)
    x -= u / (1 + (x * u) / 2)
  }
  return x
}

/**
 * The x in [lo, hi] where the increasing function `f` is `target`: bisection, for the inverses of distribution
 * functions (always converges, to neighbouring numbers). `lo` may be -Infinity: the bracket is grown first. From 0 on
 * the size of the result is found before its digits, so one of 1e-200 or 1e200 has as many as one near 1. Infinity: it is
 * larger than any number.
 */
export function invert(f: (x: number) => number, target: number, lo: number, hi: number): number {
  if (hi === Infinity) {
    hi = Number.MAX_VALUE
    if (f(hi) < target) return Infinity
  }
  if (!Number.isFinite(lo)) {
    lo = Math.min(-1, hi - 1)
    for (let k = 0; k < 2000 && f(lo) > target; k++) {
      hi = lo
      lo *= 2
    }
    if (hi > 0 && f(0) < target) lo = 0
    else hi = Math.min(hi, 0)
  }
  if (lo === 0) {
    lo = Number.MIN_VALUE
    if (f(lo) >= target) return 0
  }
  for (let k = 0; k < 400; k++) {
    const mid = lo > 0 && hi / lo > 4 ? Math.sqrt(lo) * Math.sqrt(hi) : lo + (hi - lo) / 2
    if (mid === lo || mid === hi) break
    if (f(mid) < target) lo = mid
    else hi = mid
  }
  return lo + (hi - lo) / 2
}
