/** loans, bonds, depreciation and dates against results of Excel (#1558, #1562 to #1568, #1670, #1671, #1674, #1675, #1680, #1681, #1685) */
import { describe, expect, test } from 'bun:test'
import { evaluateFormula, FormulaError, type CellProvider, type Value } from '../src/core/xlsx/formula'
import { ymdToSerial } from '../src/core/xlsx/formula/dates'

const day = (s: string) => {
  const [y, m, d] = s.split('-').map(Number)
  return ymdToSerial(y, m, d)
}
/** the cells E2, E3, … of an issue's sheet; a date as a text */
type Cells = Record<string, string | number | { text: string }>
function value(formula: string, cells: Cells = {}): Value {
  const at = (r: number, c: number): Value => {
    const v = cells[String.fromCharCode(65 + c) + (r + 1)]
    return v === undefined ? null : typeof v === 'object' ? v.text : typeof v === 'string' ? day(v) : v
  }
  const provider: CellProvider = { value: (_s, r, c) => at(r, c), bounds: () => ({ rows: 20, cols: 10 }), hasSheet: () => true }
  const v = evaluateFormula(formula, { provider, sheet: 'Sheet1', r: 49, c: 5 })
  return v instanceof FormulaError ? v.code : v
}
/** each result to the digits Excel is quoted with */
function check(cells: Cells, table: Record<string, number | string>) {
  const got: Record<string, Value> = {}
  for (const [f, want] of Object.entries(table)) {
    const v = value(f, cells)
    const digits = typeof want === 'number' ? String(want).replace(/^-?0?\.?0*/, '').replace(/[-.]|e.*$/g, '').length : 0
    // (within one of the last digit: the quoted numbers are rounded, and so are the cells they were made from)
    // (a whole number is one: a count of days is not right within a day)
    const near = typeof want === 'number' && typeof v === 'number' && Math.abs(v - want) <= (Number.isInteger(want) ? 1e-9 * Math.max(1, Math.abs(want)) : Math.pow(10, Math.floor(Math.log10(Math.abs(want) || 1)) - digits + 1))
    got[f] = near ? want : v
  }
  expect(got).toEqual(table)
}
/** each result as the full number Excel has */
function same(table: Record<string, number>) {
  const got: Record<string, Value> = {}
  for (const [f, want] of Object.entries(table)) {
    const v = value(f)
    got[f] = typeof v === 'number' && Math.abs(v - want) <= 1e-9 * Math.max(1, Math.abs(want)) + (String(want).length < 13 ? 1e-7 : 0) ? want : v
  }
  expect(got).toEqual(table)
}

describe('bonds', () => {
  test('a price, a yield and a duration with basis 2 and 3 count what the elapsed days leave of the period (#1558)', () => {
    check({ E2: '2027-09-15', E3: '2033-08-15', E4: 0.085, E5: 0.078 }, {
      'PRICE(E2,E3,E4,E5,100,1,0)': 103.1957104,
      'PRICE(E2,E3,E4,E5,100,1,1)': 103.19476,
      'PRICE(E2,E3,E4,E5,100,1,2)': 103.1937792,
      'PRICE(E2,E3,E4,E5,100,1,3)': 103.1945987,
      'PRICE(E2,E3,E4,E5,100,1,4)': 103.1957104,
      'YIELD(E2,E3,E4,103,100,1,2)': 0.078412984,
      'DURATION(E2,E3,E4,E5,1,2)': 4.873118124,
      'MDURATION(E2,E3,E4,E5,1,2)': 4.52051774,
    })
  })
  test('ACCRINT: a whole period is one, a started one goes by its days (#1565), and FALSE leaves out whole quarters only (#1564)', () => {
    check({ E2: '2024-01-01', E3: '2024-07-01', E4: '2025-03-01', E5: 0.1, E6: 1000 }, {
      'ACCRINT(E2,E3,E4,E5,E6,2,0)': 116.6666667,
      'ACCRINT(E2,E3,E4,E5,E6,2,1)': 116.2087912,
      'ACCRINT(E2,E3,E4,E5,E6,2,2)': 116.3888889,
      'ACCRINT(E2,E3,E4,E5,E6,2,3)': 116.1643836,
      'ACCRINT(E2,E3,E4,E5,E6,2,4)': 116.6666667,
      'ACCRINT(E2,E3,E4,E5,E6,4,2)': 116.3888889,
      'ACCRINT(E2,E3,E4,E5,E6,4,3)': 116.1643836,
      'ACCRINT(E2,E3,E4,E5,E6,2,0,TRUE)': 116.6666667,
      'ACCRINT(E2,E3,E4,E5,E6,2,0,FALSE)': 116.6666667,
      'ACCRINT(E2,E3,E4,E5,E6,1,0,TRUE)': 116.6666667,
      'ACCRINT(E2,E3,E4,E5,E6,1,0,FALSE)': 116.6666667,
      'ACCRINT(E2,E3,E4,E5,E6,4,0,TRUE)': 116.6666667,
      'ACCRINT(E2,E3,E4,E5,E6,4,0,FALSE)': 91.66666667,
    })
  })
  test('a long last period is measured by the length its parts have (#1566)', () => {
    check({ E2: '2021-01-21', E3: '2021-08-11', E4: '2020-02-28', E5: 0.062, E6: 0.05, E7: 103.345 }, {
      'ODDLPRICE(E2,E3,E4,E5,E6,100,2,0)': 100.5307317,
      'ODDLPRICE(E2,E3,E4,E5,E6,100,2,1)': 100.4990336,
      'ODDLPRICE(E2,E3,E4,E5,E6,100,2,2)': 100.4990336,
      'ODDLPRICE(E2,E3,E4,E5,E6,100,2,3)': 100.4990336,
      'ODDLPRICE(E2,E3,E4,E5,E6,100,2,4)': 100.4983033,
      'ODDLYIELD(E2,E3,E4,E5,E7,100,2,0)': 0.002043132,
      'ODDLYIELD(E2,E3,E4,E5,E7,100,2,1)': 0.001717578,
      'ODDLYIELD(E2,E3,E4,E5,E7,100,2,2)': 0.001717578,
      'ODDLYIELD(E2,E3,E4,E5,E7,100,2,3)': 0.001717578,
      'ODDLYIELD(E2,E3,E4,E5,E7,100,2,4)': 0.001643592,
    })
  })
  test('a long first period that ends with its month (#1567)', () => {
    check({ E2: '2020-09-09', E3: '2027-02-28', E4: '2020-06-23', E5: '2022-02-28', E6: 0.0858, E7: 0.0327, E8: 110 }, {
      'ODDFPRICE(E2,E3,E4,E5,E6,E7,100,1,0)': 126.1338052,
      'ODDFPRICE(E2,E3,E4,E5,E6,E7,100,1,1)': 126.1519701,
      'ODDFPRICE(E2,E3,E4,E5,E6,E7,100,1,2)': 126.1847381,
      'ODDFPRICE(E2,E3,E4,E5,E6,E7,100,1,3)': 126.1617898,
      'ODDFPRICE(E2,E3,E4,E5,E6,E7,100,1,4)': 126.1452415,
      'ODDFYIELD(E2,E3,E4,E5,E6,E8,100,1,0)': 0.05489154,
      'ODDFYIELD(E2,E3,E4,E5,E6,E8,100,1,1)': 0.054927694,
      'ODDFYIELD(E2,E3,E4,E5,E6,E8,100,1,2)': 0.054951555,
      'ODDFYIELD(E2,E3,E4,E5,E6,E8,100,1,3)': 0.054941258,
      'ODDFYIELD(E2,E3,E4,E5,E6,E8,100,1,4)': 0.054916386,
    })
  })
  test('interest at maturity: three spans are two and their difference (#1568)', () => {
    check({ E2: '2025-03-01', E3: '2027-09-30', E4: '2024-08-31', E5: 0.05, E6: 0.07, E7: 99 }, {
      'PRICEMAT(E2,E3,E4,E5,E6,0)': 95.24391644,
      'PRICEMAT(E2,E3,E4,E5,E6,1)': 95.24240069,
      'PRICEMAT(E2,E3,E4,E5,E6,2)': 95.18119619,
      'PRICEMAT(E2,E3,E4,E5,E6,3)': 95.24240069,
      'PRICEMAT(E2,E3,E4,E5,E6,4)': 95.24391644,
      'YIELDMAT(E2,E3,E4,E5,E7,0)': 0.053071688,
      'YIELDMAT(E2,E3,E4,E5,E7,1)': 0.05307809,
      'PRICEMAT(DATE(2022,12,31),DATE(2028,4,30),DATE(2021,7,8),0.0421,0.02,0)': 110.0450879,
    })
  })
  test('30/360 from the end of February to a 31st is a day longer (#1670)', () => {
    check({ E2: '2024-02-29', E3: '2024-08-31', F2: '2024-01-31', F3: '2025-02-28' }, {
      'YEARFRAC(E2,E3)*360': 181,
      'ACCRINTM(E2,E3,0.05,1000000)': 25138.88889,
      'DISC(E2,E3,97,100)': 0.059668508,
      'PRICEDISC(E2,E3,0.0525,100)': 97.36041667,
      'YIELDDISC(E2,E3,97,100)': 0.061513926,
      'RECEIVED(E2,E3,1000000,0.05)': 1025787.149,
      'COUPDAYBS(F2,F3,1)': 331,
      'DAYS360(E2,E3)': 180,
    })
  })
  test('a settlement that is not filled in is no date (#1671)', () => {
    const none = '#NUM!'
    check({ E3: '2032-06-30', E4: 0.05, E5: 0.06 }, {
      'PRICE(E2,E3,E4,E5,100,2)': none,
      'YIELD(E2,E3,E4,98,100,2)': none,
      'DURATION(E2,E3,E4,E5,2)': none,
      'COUPNUM(E2,E3,2)': none,
      'RECEIVED(E2,E3,1000,0.05)': none,
      'ACCRINT(E2,E3,E3,E4,1000,2)': none,
    })
    // (the dates of a row of payments are not a security's)
    expect(typeof value('XNPV(0.1,{100,-50},{0,400})')).toBe('number')
  })
})

describe('loans', () => {
  test('a loan that is not filled in has no rate, nor one that is not paid back (#1562)', () => {
    check({ E2: 12 }, {
      'RATE(E2,E3,E4)': '#NUM!',
      'RATE(12,0,0)': '#NUM!',
      'RATE(48,0,8000)': '#NUM!',
      'RATE(48,-200,0,0,1)': '#NUM!',
      'RATE(48,-200,8000)': 0.007701472,
      // payments at the start and many of them: it was -1
      'RATE(327,-65470,377600,0,1)': 0.2097523468,
      // paid back at once
      'RATE(1,-100,100,0,1)': '#NUM!',
      // (no payments, but an amount paid back at the end)
      'RATE(2,0,-100,121)': 0.1,
      // (a rate left empty after its comma is a guess of 0)
      'RATE(48,-200,8000,,,)': 0.007701472,
    })
  })
  test('a high rate over many periods, and a tiny one (#1563)', () => {
    check({}, {
      'IPMT(0.25,252,480,-25000,0,1)': 5000,
      'IPMT(0.03,1300,1500,-250000)': 7480.285803,
      'PPMT(0.03,1300,1500,-250000)': 19.71419725,
      'IPMT(0.05,700,720,-1000)': 32.05288177,
      'CUMIPMT(0.2,360,1000,153,332,0)': -35993.93368,
      'CUMPRINC(0.2,360,1000,153,332,0)': -6.066317136,
      'PMT(1E-12,120,-50000)': 416.6666667,
      'IPMT(0.01,300,360,-1000)': 4.680191227,
      'PMT(0.05,20000,-1000)': 50,
      'PV(0.05,20000,-1000)': 20000,
      'PV(1E-12,120,-100)': 12000,
      'FV(1E-12,120,-100)': 12000,
      'NPER(1E-12,-100,12000)': 120,
    })
  })
  test('the parts of each payment make the payment, and the loan is paid off at its end', () => {
    // against the plain way: the interest of what is owed, period by period
    let seed = 7
    const rnd = () => (seed = (seed * 48271) % 2147483647) / 2147483647
    for (let i = 0; i < 300; i++) {
      const r = [0, 0.004, 0.03, 0.2, -0.01, -0.3, 1.5][Math.floor(rnd() * 7)]
      const n = 1 + Math.floor(rnd() * 40)
      const pv = Math.round(rnd() * 2000 - 1000)
      const f = rnd() < 0.5 ? 0 : Math.round(rnd() * 2000 - 1000)
      const t = rnd() < 0.5 ? 0 : 1
      const pay = value(`PMT(${r},${n},${pv},${f},${t})`) as number
      let owed = pv
      for (let k = 1; k <= n; k++) {
        const interest = t === 1 && k === 1 ? 0 : -owed * r
        const got = [value(`IPMT(${r},${k},${n},${pv},${f},${t})`), value(`PPMT(${r},${k},${n},${pv},${f},${t})`)] as number[]
        const size = 1e-9 * (Math.abs(pv) + Math.abs(f) + 1) * Math.pow(1 + Math.abs(r), n)
        expect([i, k, Math.abs(got[0] - interest) < size, Math.abs(got[0] + got[1] - pay) < size]).toEqual([i, k, true, true])
        owed += pay - interest
      }
      // (payments at the start: a last period of interest is left)
      const left = (t === 1 ? owed * (1 + r) : owed) + f
      expect(Math.abs(left)).toBeLessThan(1e-8 * (Math.abs(pv) + Math.abs(f) + 1) * Math.pow(1 + Math.abs(r), n))
    }
  })
})

describe('depreciation', () => {
  test('DDB takes a period as it is, and an empty argument is 0 (#1674)', () => {
    check({}, {
      'DDB(1000,100,10,0.5)': 200,
      'DDB(1000,100,10,2.7,1.5)': 113.7898259,
      'DDB(1000,100,10,1.5)': 178.8854382,
      'DDB(1000,100,10,2)': 160,
      'VDB(1000,100,10,0,2,,FALSE)': 180,
      'VDB(1000,100,10,0,2)': 360,
      'DDB(1000,100,10,2,)': '#NUM!',
      'DB(1000,100,10,1,)': '#NUM!',
      'DB(1000,100,10,1)': 206,
      // a factor above the life takes all of it in the first period
      'DDB(1000,100,10,1,20)': 900,
      'DDB(1000,100,10,2,20)': 0,
      // of the last value only what is above the salvage value
      'DDB(1000,300,5,3)': 60,
      'DDB(1000,300,5,4)': 0,
    })
  })
  test('AMORDEGRC: the last two periods of the life share the rest (#1675)', () => {
    check({ E2: 80000, E3: '2024-01-01', E4: '2024-07-01', E5: 0, E6: 0.25, F2: 100000, F3: '2024-01-01', F4: '2024-12-31', F5: 10000, F6: 0.3 }, {
      'AMORDEGRC(E2,E3,E4,E5,0,E6,0)': 15000,
      'AMORDEGRC(E2,E3,E4,E5,1,E6,0)': 24375,
      'AMORDEGRC(E2,E3,E4,E5,2,E6,0)': 20313,
      'AMORDEGRC(E2,E3,E4,E5,3,E6,0)': 20313,
      'AMORDEGRC(E2,E3,E4,E5,4,E6,0)': 0,
      'AMORDEGRC(F2,F3,F4,F5,0,F6,3)': 45000,
      'AMORDEGRC(F2,F3,F4,F5,1,F6,3)': 24750,
      'AMORDEGRC(F2,F3,F4,F5,2,F6,3)': 15125,
      'AMORDEGRC(F2,F3,F4,F5,3,F6,3)': 15125,
      'AMORDEGRC(F2,F3,F4,F5,4,F6,3)': 0,
      // (Microsoft's own example, a life of seven years)
      'AMORDEGRC(2400,DATE(2008,8,19),DATE(2008,12,31),300,1,0.15,1)': 776,
    })
  })
})

describe('dates', () => {
  test('DATEDIF "YD" counts in the year of the first date (#1685)', () => {
    const d = (a: string, b: string) => `DATEDIF(DATE(${a}),DATE(${b}),"YD")`
    check({}, {
      [d('2024,2,29', '2026,2,28')]: 365,
      [d('2024,2,29', '2028,2,28')]: 365,
      [d('2024,2,29', '2026,3,31')]: 31,
      [d('2024,2,29', '2026,12,31')]: 306,
      [d('2000,1,1', '2025,12,31')]: 365,
      [d('2023,1,1', '2024,12,31')]: 364,
      [d('2024,2,29', '2025,2,28')]: 365,
      [d('2024,2,29', '2026,3,1')]: 0,
      [d('2024,3,15', '2026,2,28')]: 350,
      // (over a new year, from a month with 31 days)
      [d('2023,12,31', '2025,1,30')]: 30,
    })
  })
  test('a text among the holidays is an error, not a day less (#1680)', () => {
    check({ D2: '2026-12-25', D3: { text: 'New Year' }, D4: '2026-12-24', E2: '2026-12-14', E3: '2026-12-31' }, {
      'NETWORKDAYS(E2,E3,D2:D4)': '#VALUE!',
      'NETWORKDAYS.INTL(E2,E3,1,D2:D4)': '#VALUE!',
      'WORKDAY(E2,10,D2:D4)': '#VALUE!',
      'WORKDAY.INTL(E2,10,1,D2:D4)': '#VALUE!',
      'NETWORKDAYS(E2,E3,D4)': 13,
      // (empty cells are passed over)
      'NETWORKDAYS(E2,E3,D4:D9)': 13,
    })
  })
  test('a time less than half a second before midnight is the next day (#1681)', () => {
    check({}, {
      'YEAR(46022.9999999)': 2026,
      'MONTH(46022.9999999)': 1,
      'DAY(46022.9999999)': 1,
      'WEEKDAY(46022.9999999)': 5,
      'HOUR(46022.9999999)': 0,
      'TEXT(46022.9999999,"yyyy-mm-dd")': '2026-01-01',
      'DAY(46022.99999)': 31,
      'YEAR(2958465.9999999)': '#NUM!',
    })
  })
})

describe('what Excel 2010 gave', () => {
  // Taken from the results that ExcelFinancialFunctions (github.com/fsprojects/ExcelFinancialFunctions, Apache-2.0) keeps with
  // its tests: some 200,000 of them, all of which these functions give. Dates are written as Excel's day numbers.
  test('bonds with regular periods', () => {
    same({
      'COUPDAYSNC(29266,39507,4,4)': 14,
      'COUPDAYSNC(37666,39507,4,4)': 14,
      'COUPDAYSNC(29676,39507,1,0)': 329,
      'COUPDAYBS(34334,39507,1,0)': 301,
      'COUPDAYBS(29676,36584,4,0)': 31,
      'COUPDAYBS(29676,39507,4,0)': 31,
      'PRICE(29266,37755,0.1,0.03,100,2,2)': 216.531905115,
      'PRICE(34334,40087,0.1,0.03,100,2,3)': 187.345965058,
      'PRICE(29676,36584,0.1,0.03,130,2,0)': 217.553627072,
      'DURATION(29266,37755,23,0.1,1,3)': 7.53686497047,
      'DURATION(34334,40087,23,0.1,2,2)': 6.00873435157,
      'DURATION(29676,36584,200,0.03,2,2)': 8.77545280827,
      'PRICEMAT(34334,37755,32936,0.07,0.03,1)': 123.369827009,
      'PRICEMAT(39386,40359,34028,0.1,0.1,1)': 69.1345194044,
      'PRICEMAT(38077,40359,32936,0.1,0.03,1)': 114.614032329,
      'YIELDMAT(34334,37755,32936,0.07,75,0)': 0.0949962942823,
      'YIELDMAT(39386,40359,34850,0.1,100,1)': 0.044603938073,
      'YIELDMAT(38077,40359,32936,0.1,130,0)': 0.0191980266596,
      'YEARFRAC(34028,35155,0)': 3.08611111111,
      'YEARFRAC(34028,35885,0)': 5.08611111111,
      'YEARFRAC(34758,35155,0)': 1.08611111111,
      'COUPDAYSNC(29266,36584,1,0)': 13,
      'COUPDAYSNC(34334,36584,2,0)': 59,
      'COUPDAYSNC(39386,39507,1,4)': 119,
    })
  })
  test('bonds with an odd first or last period, and interest due', () => {
    same({
      'ODDFPRICE(36219,39507,28249,36585,0.07,0.1,67,1,3)': 54.6909409926,
      'ODDFPRICE(34303,36584,28249,36219,0.07,0.1,100,2,2)': 32.0427241079,
      'ODDFPRICE(39629,40359,35489,39994,0.1,0.03,100,2,3)': 109.982744587,
      'ODDFPRICE(37025,38077,36660,37711,0.07,0.1,100,2,0)': 86.0541884003,
      'ODDLPRICE(36219,37755,35854,0.1,0.03,67,2,0)': 95.8329207453,
      'ODDLPRICE(34303,40359,28249,0.07,0.03,67,1,2)': 83.7109663229,
      'ODDLPRICE(37025,40359,33938,0.1,0.03,67,1,3)': 106.087246274,
      'ODDLPRICE(37346,39507,35489,0.1,0.1,100,1,0)': 81.2030974194,
      'ODDLYIELD(36219,37755,35854,0.1,130,100,4,2)': 0.0205375011913,
      'ODDLYIELD(34303,39507,33938,0.1,67,67,4,3)': 0.129803287563,
      'ODDLYIELD(37025,40359,36660,0.07,67,100,4,3)': 0.143450833984,
      'ODDLYIELD(37346,39507,33938,0.07,130,100,1,3)': 0.00988104924783,
      'ACCRINT(32936,40364,34759,0.1,10000,1,2)': 4786.11111111,
      'ACCRINT(32936,37258,35154,0.07,12030.34,2,2)': 5052.7428,
      'ACCRINT(34028,37258,34758,0.07,10000,4,2)': 1331.94444444,
      'ACCRINT(36613,40364,40334,0.07,10000,1,2)': 7143.88888889,
      'ODDFPRICE(DATE(1998,2,28),DATE(2000,2,28),DATE(1997,2,28),DATE(1999,2,28),0.1,0.1,130,1,4)': 123.8842975,
      'ODDFPRICE(DATE(1999,2,28),DATE(2010,6,30),DATE(1998,2,28),DATE(2009,6,30),0.07,0.03,100,1,1)': 127.9949333,
      'ODDFPRICE(DATE(2001,5,14),DATE(2003,5,14),DATE(2000,5,14),DATE(2002,5,14),0.1,0.03,130,2,3)': 141.4110516,
      'ODDLPRICE(DATE(1999,2,28),DATE(2000,2,28),DATE(1998,2,28),0.07,0.03,100,2,0)': 103.7180732,
      'ODDLPRICE(DATE(2002,3,31),DATE(2008,2,29),DATE(1997,2,28),0.1,0.03,100,1,1)': 127.5251643,
      'ODDLYIELD(DATE(1999,2,28),DATE(2008,2,29),DATE(1998,2,28),0.1,130,100,1,3)': 0.0476407915,
      'ACCRINT(DATE(1990,3,4),DATE(1993,3,31),DATE(1992,3,4),0.07,10000,1,2)': 1400,
      'ACCRINT(DATE(2000,3,28),DATE(2010,7,5),DATE(2010,6,5),0.07,10000,1,1)': 7131.810016,
    })
  })
  test('depreciation', () => {
    same({
      'AMORDEGRC(100,35489,36585,50,0,0.3,4)': 50,
      'AMORDEGRC(100,28249,34668,0,1,0.07,4)': 0,
      'AMORDEGRC(200,35489,36585,10,0,0.15,3)': 190,
      'AMORDEGRC(200,28249,34668,0,1,0.3,3)': 0,
      'AMORLINC(100,35489,36585,50,2,0.1,3)': 10,
      'AMORLINC(100,28249,28979,10,0.3,0.1,4)': 10,
      'AMORLINC(200,35489,36585,10,11.3,0.07,1)': 8,
      'AMORLINC(200,28249,28979,50,0.3,0.1,1)': 20,
      'DB(100,10,12.7,0.3,1)': 1.38333333333,
      'DB(100,0,1,0.3,1)': 8.33333333333,
      'DB(200,10,12.7,0.3,1)': 3.5,
      'DB(200,0,1,0.3,1)': 16.6666666667,
      'DDB(100,10,12.7,0.3,1)': 7.87401574803,
      'DDB(100,0,1,0.3,1)': 100,
      'DDB(200,10,12.7,0.3,1)': 15.7480314961,
      'DDB(200,0,1,0.3,1)': 200,
      'AMORDEGRC(100,DATE(1998,2,28),DATE(1999,2,28),50,1,0.15,4)': 23,
      'AMORDEGRC(100,DATE(1997,2,28),DATE(2002,5,14),0,13,0.07,3)': 0,
    })
  })
  test('the interest and the principal of several payments, also with parts of a number', () => {
    same({
      'CUMIPMT(0.6,2.7,100,1.3,2,0)': -45.9228088431,
      'CUMIPMT(0.6,10,100,2.5,7,1)': -175.290661742,
      'CUMIPMT(1.5,2.7,100,1.3,2,0)': -129.3001672,
      'CUMIPMT(1.5,10,100,2.5,7,1)': -297.497409264,
      'CUMPRINC(0.6,2.7,100,1.3,2,1)': -23.4619852616,
      'CUMPRINC(0.6,10,100,2.5,7,1)': -13.9302928148,
      'CUMPRINC(1.5,2.7,100,1.3,2,1)': -13.7998885336,
      'CUMPRINC(1.5,10,100,2.5,7,1)': -2.53405131454,
    })
  })
})
