/**
 * FORECAST.ETS and its companions against numbers that Excel gave (#1560). Those of the issue
 * were known to none of the sources the rules come from. Those of Excel for Mac were recorded by formulon (Apache-2.0),
 * the timelines and the seasons by DnaCalc (MIT); the rest of what those projects recorded was compared outside of this file.
 */
import { describe, expect, test } from 'bun:test'
import { evaluateFormula, FormulaError, type CellProvider, type Value } from '../src/core/xlsx/formula'
import { ymdToSerial } from '../src/core/xlsx/formula/dates'

/** D: times, E: values */
function sheetOf(times: number[], values: Value[]): (formula: string) => Value {
  const provider: CellProvider = {
    value: (_, r, c) => (c === 3 ? times[r] : c === 4 ? values[r] : null) ?? null,
  }
  const [t, v] = [`D1:D${times.length}`, `E1:E${times.length}`]
  return (formula) => {
    const x = evaluateFormula(formula.replace('VALUES', v).replace('TIMES', t), { provider, sheet: 'Sheet1', r: 0, c: 0 })
    return x instanceof FormulaError ? x.code : x
  }
}

/** equal in the first ten digits: Excel's own were recorded with all of them */
function same(got: Value, want: number) {
  expect(typeof got).toBe('number')
  expect(Math.abs((got as number) - want)).toBeLessThanOrEqual(1e-10 * Math.max(1, Math.abs(want)))
}

const count = (n: number, from = 1) => Array.from({ length: n }, (_, i) => from + i)

test('three years of monthly sales: the constants, the forecasts, a date among the known ones, the intervals', () => {
  const sales = [112, 118, 132, 129, 121, 135, 148, 148, 136, 119, 104, 118, 115, 126, 141, 135, 125, 149, 170, 170, 158, 133, 114, 140, 145, 150, 178, 163, 172, 178, 199, 199, 184, 162, 146, 166]
  const f = sheetOf(sales.map((_, i) => ymdToSerial(2023 + Math.floor(i / 12), (i % 12) + 1, 1)), sales)
  const issue: [string, number][] = [
    ['FORECAST.ETS(DATE(2026,1,1),VALUES,TIMES)', 163.3912213],
    ['FORECAST.ETS(DATE(2026,3,1),VALUES,TIMES)', 187.6648049],
    ['FORECAST.ETS(DATE(2025,6,1),VALUES,TIMES)', 177.2712442],
    ['FORECAST.ETS.CONFINT(DATE(2026,1,1),VALUES,TIMES)', 11.94221335],
    ['FORECAST.ETS.CONFINT(DATE(2026,12,1),VALUES,TIMES)', 70.25758379],
    ['FORECAST.ETS.STAT(VALUES,TIMES,1)', 0.666667],
    ['FORECAST.ETS.STAT(VALUES,TIMES,2)', 0.166667],
    ['FORECAST.ETS.STAT(VALUES,TIMES,3)', 0.166667],
  ]
  for (const [formula, want] of issue) expect([formula, Number((f(formula) as number).toPrecision(10))]).toEqual([formula, want])
})

describe('as Excel for Mac', () => {
  const up = [10, 12.5, 11, 14, 13.5, 16, 15, 18.5, 17, 20, 19.5, 22]

  test('without a season: between two steps, among the known times, at the farthest step it takes', () => {
    const f = sheetOf(count(12), up)
    same(f('FORECAST.ETS(13.5,VALUES,TIMES,0)'), 22.56794634344145)
    same(f('FORECAST.ETS(14.5,VALUES,TIMES,0)'), 23.574108766155803)
    same(f('FORECAST.ETS(3,VALUES,TIMES,0)'), 12.003240904940714)
    same(f('FORECAST.ETS.CONFINT(13.5,VALUES,TIMES,0.95,0)'), 1.9490820308059253)
    same(f('FORECAST.ETS.CONFINT(14.5,VALUES,TIMES,0.9,0)'), 1.6357314266737304)
    same(f('FORECAST.ETS(2958465,VALUES,TIMES,0)'), 2976705.2966692615)
    same(f('FORECAST.ETS(1E+9,VALUES,TIMES,0)'), 1006162431.699109)
    same(f('FORECAST.ETS(2147483659,VALUES,TIMES,0)'), 2160717370.063682)
    expect(f('FORECAST.ETS(2147483660,VALUES,TIMES,0)')).toBe('#NUM!')
    expect(f('FORECAST.ETS(0,VALUES,TIMES,0)')).toBe('#NUM!')
    expect(f('FORECAST.ETS.CONFINT(5,VALUES,TIMES)')).toBe('#NUM!')
    expect(f('FORECAST.ETS.CONFINT(13,VALUES,TIMES,0)')).toBe(0)
    expect(f('FORECAST.ETS.CONFINT(13,VALUES,TIMES,1)')).toBe('#NUM!')
    // (the last constant it has, for a trend that is not steady)
    same(sheetOf(count(12), [20.68, 23.387, 21.379, 23.614, 22.256, 23.242, 25.997, 24.128, 25.926, 25.877, 26.359, 26.985])('FORECAST.ETS(26,VALUES,TIMES)'), 33.8297434775792)
  })

  test('a season that is found, or given', () => {
    const f = sheetOf(count(16), [10, 12, 14, 11, 12, 14, 16, 13, 14, 16, 18, 15, 16, 18, 20, 17])
    expect(f('FORECAST.ETS.SEASONALITY(VALUES,TIMES)')).toBe(4)
    same(f('FORECAST.ETS(17,VALUES,TIMES)'), 18)
    same(f('FORECAST.ETS(17,VALUES,TIMES,4)'), 18)
    expect(f('FORECAST.ETS.STAT(VALUES,TIMES,1)')).toBe(0.751)
    expect(sheetOf(count(12), [10, 15, 20, 12, 17, 22, 14, 19, 24, 16, 21, 26])('FORECAST.ETS.SEASONALITY(VALUES,TIMES)')).toBe(3)
    expect(sheetOf(count(10), count(10))('FORECAST.ETS.SEASONALITY(VALUES,TIMES)')).toBe(0)
  })

  test('months: the first of each or the last, and a day within one', () => {
    const sales = [100, 104, 109, 103, 108, 114, 107, 113, 119, 111, 118, 125]
    const f = sheetOf(sales.map((_, i) => ymdToSerial(2023, i + 1, 1)), sales)
    same(f('FORECAST.ETS(DATE(2024,1,1),VALUES,TIMES,0)'), 122.06854734505528)
    same(f('FORECAST.ETS(DATE(2024,1,16),VALUES,TIMES,0)'), 122.92389789279682)
    same(f('FORECAST.ETS.CONFINT(DATE(2024,2,1),VALUES,TIMES,0.95,0)'), 7.309925665120638)
    expect(f('FORECAST.ETS.STAT(VALUES,TIMES,8)')).toBe(31)
    same(sheetOf(sales.map((_, i) => ymdToSerial(2023, i + 2, 1) - 1), sales)('FORECAST.ETS(DATE(2024,1,31),VALUES,TIMES,0)'), 122.06854734505528)
  })

  test('missing times, and several values of one', () => {
    const gap = sheetOf([1, 2, 3, 4, 7, 8, 9, 10, 11, 12], [10, 12, 14, 13, 17, 19, 18, 21, 23, 22])
    same(gap('FORECAST.ETS(13,VALUES,TIMES,0,1)'), 23.797998489528826)
    same(gap('FORECAST.ETS(13,VALUES,TIMES,0,0)'), 23.546862593009674)
    const twice = sheetOf([5, 3, 1, 2, 3, 4, 3, 6, 7, 8, 9, 10], [14.5, 12.25, 10.5, 11, 13.75, 12.5, 11.5, 16, 18, 15.5, 19, 21.5])
    for (const [how, want] of [[1, 21.54142795852091], [2, 0.7544725192564488], [4, 21.497995309190685], [5, 21.57703172041051], [6, 21.626440799021236], [7, 18.434583549355068]]) same(twice(`FORECAST.ETS(11,VALUES,TIMES,0,1,${how})`), want)
    expect(twice('FORECAST.ETS(11,VALUES,TIMES,0,1,8)')).toBe('#NUM!')
    expect(sheetOf(count(1), [10])('FORECAST.ETS(2,VALUES,TIMES,0)')).toBe('#DIV/0!')
    expect(sheetOf([5, 5, 5], [1, 2, 3])('FORECAST.ETS(6,VALUES,TIMES,0)')).toBe('#NUM!')
  })
})

// (the step, a date and its forecast)
const TIMELINES: [string, number, number, number, number[], number[]][] = [
  ['working days', 1, 38186, 765.4472724781036, [38166, 38167, 38168, 38169, 38170, 38173, 38174, 38175, 38176, 38177, 38180, 38181, 38182], [789, 816, 810, 804, 775, 776, 783, 776, 769, 800, 764, 788, 772]],
  ['weeks, one a day late', 7, 42545.5, 739.2778370291805, [42502, 42509, 42516, 42523, 42531], [808, 801, 782, 774, 764]],
  ['months, one missing', 30, 34451, 93.32427839585824, [34043, 34074, 34135, 34165, 34196, 34227, 34257, 34288, 34318, 34349], [191, 225, 210, 178, 175, 151, 144, 170, 133, 123]],
  ['quarters, one missing', 89, 44896, 565.6801121589639, [43312, 43404, 43496, 43585, 43677, 43769, 43861, 43951, 44043, 44135, 44316, 44408, 44500], [479, 460, 491, 475, 521, 523, 516, 516, 496, 539, 509, 564, 527]],
  ['every three years', 1095, 24079, 773.7840673060008, [18599, 19694, 20792, 21887], [673, 688, 689, 739]],
  ['readings about every ten', 10.055714285714288, 242.31, 741.1539055034218, [100.02, 111.04, 120.16, 131.18, 138.6, 148.2, 158.4, 168.46, 179.98, 191.5, 201.82, 211.2, 221.98], [721, 699, 723, 709, 714, 707, 759, 759, 739, 751, 710, 714, 724]],
]
for (const [name, step, at, want, times, values] of TIMELINES)
  test(`the step of a timeline that is not even: ${name}`, () => {
    const f = sheetOf(times, values)
    same(f('FORECAST.ETS.STAT(VALUES,TIMES,8,0)'), step)
    same(f(`FORECAST.ETS(${at},VALUES,TIMES,0)`), want)
  })

test('the season of values with noise in them, and none where there is only noise', () => {
  const week = [7215, 7524, 9193, 7782, 8114, 7401, 8055, 7094, 7419, 9049, 7670, 7952, 7240, 7825, 6947, 7232, 8878, 7509, 7845, 7173, 7685, 6857, 7018, 8730, 7360, 7717, 7025, 7555, 6657, 6920, 8600, 7269, 7588, 6817, 7416, 6564, 6784, 8431, 7105, 7412, 6683, 7288, 6417, 6656, 8302, 6925, 7239, 6534, 7081, 6274, 6556, 8142, 6785, 7154]
  const noise = [7760, 7768, 7765, 7727, 7743, 7792, 7731, 7775, 7728, 7778, 7767, 7761, 7759, 7772, 7804, 7798, 7724, 7790, 7720, 7758]
  const trend = [381.14, 383.52, 383.5, 384.54, 382.51, 387.65, 390.9, 392.6, 390.41, 393.57, 386.67, 385.92, 385.26, 390.1, 394.48, 399.2, 396.42, 393.9, 394.14, 397.21, 398.41, 404.55, 408.56, 404.94, 409.94, 410.12, 409.15, 409.36, 405.34, 408.8, 407.63, 409.8, 410.93, 408.82, 414.57, 417.49, 417.22, 413.47, 416.78, 419.75, 422.85, 424.62, 423.67]
  const season = (values: number[]) => sheetOf(count(values.length), values)('FORECAST.ETS.SEASONALITY(VALUES,TIMES)')
  expect([season(week), season(noise), season(trend)]).toEqual([7, 0, 0])
})

test('a text or an empty cell among the values', () => {
  const f = sheetOf(count(8), [1, 2, 'n/a', 4, null, 6, 7, 8])
  // (missing: on the line between its neighbours, or 0)
  same(f('FORECAST.ETS(9,VALUES,TIMES,0)'), 9)
  expect(f('FORECAST.ETS(9,VALUES,TIMES,0,0)')).not.toBe(9)
})

test('twelve weeks of hours, more than sums are quick for: the week is found, and in no time', () => {
  let seed = 7
  const noise = () => (seed = (seed * 48271) % 2147483647) / 2147483647
  // (a day's wave, and the days of the week apart)
  const values = count(2016, 0).map((i) => 500 + i / 50 + 40 * Math.sin((2 * Math.PI * i) / 24) + [0, 90, 20, 70, 10, -80, -110][Math.floor(i / 24) % 7] + 6 * noise())
  const f = sheetOf(count(2016), values)
  const start = performance.now()
  expect(f('FORECAST.ETS.SEASONALITY(VALUES,TIMES)')).toBe(168)
  // (the same hour of a week ago, a week's growth added)
  expect(Math.abs((f('FORECAST.ETS(2017,VALUES,TIMES)') as number) - values[2016 - 168] - 168 / 50)).toBeLessThan(12)
  expect(performance.now() - start).toBeLessThan(1500)
})

// Numbers of Excel that were published with the values they were made from, and that none of the sources of the rules had.
describe('as Excel in published examples', () => {
  test('three weeks of days: the week is found; forecasts, intervals and all the measures', () => {
    const visits = [118488, 140502, 141652, 144538, 122812, 42171, 40437, 133362, 147998, 148258, 147562, 134396, 47386, 44434, 141173, 152409, 157249, 154527, 130636, 45896, 43801]
    const f = sheetOf(count(21, 43514), visits)
    const week = [137663.40962059228, 152752.87501221875, 152873.97597469675, 153826.79987087427, 136360.84623981369, 52361.22058444799, 49606.963864468838]
    const around = [6441.2164989691337, 7207.2693844682508, 7902.0181403443421, 8542.8817793087383, 9141.2050722853783, 9704.8635695646462, 10239.587504613972]
    week.forEach((want, i) => same(f(`FORECAST.ETS(${43535 + i},VALUES,TIMES)`), want))
    around.forEach((want, i) => same(f(`FORECAST.ETS.CONFINT(${43535 + i},VALUES,TIMES)`), want))
    const measures = [0.501, 0.001, 0.001, 0.11158326632721841, 0.034257648772962605, 3150.776691281666, 3699.194210095442, 1]
    measures.forEach((want, i) => same(f(`FORECAST.ETS.STAT(VALUES,TIMES,${i + 1})`), want))
    expect(f('FORECAST.ETS.SEASONALITY(VALUES,TIMES)')).toBe(7)
  })

  test('three years of quarters: the measures', () => {
    const f = sheetOf(count(12, 0).map((i) => ymdToSerial(2020, 1 + 3 * i, 1)), [125, 175, 245, 225, 110, 225, 290, 220, 140, 250, 325, 225])
    const measures = count(8).map((k) => Number((f(`FORECAST.ETS.STAT(VALUES,TIMES,${k})`) as number).toPrecision(7)))
    expect(measures.map((v, i) => (i === 3 || i === 4 ? Number(v.toFixed(6)) : Number(v.toFixed(5))))).toEqual([0.501, 0.001, 0.001, 0.395707, 0.131403, 28.54741, 33.75738, 90])
  })

  test('a range that goes on into the months to come: an empty value is no value', () => {
    const sales = [5672, 4793, 9742, 1379, 3843, 1379, 7389, 34872, 78943, 34792, 98492, 47923, null, null]
    // (the formula filled down, its ranges moving with it)
    const got = [0, 1, 2].map((k) => {
      const f = sheetOf(count(12, k).map((i) => ymdToSerial(2022, 1 + i, 1)), sales.slice(k, k + 12))
      return Number((f(`FORECAST.ETS.CONFINT(${ymdToSerial(2023, 1 + k, 1)},VALUES,TIMES,85%)`) as number).toFixed(2))
    })
    expect(got).toEqual([49795.46, 83084.58, 36063.48])
  })
})

describe('the rarer rules, each in a case of its own', () => {
  test('trends that are all over the place are given up for the one of the line', () => {
    same(sheetOf([1, 2, 2, 3, 4, 5, 6, 7], [2, 3, 5, 7, 11, 13, 17, 19])('FORECAST.ETS(8,VALUES,TIMES,0,1,2)'), 0.9285714285714287)
  })

  test('three intervals; times that drift away at the end; one interval much longer than the others', () => {
    expect(sheetOf([0, 1, 110.99, 231.95], [1, -5, 13, 4])('FORECAST.ETS.SEASONALITY(VALUES,TIMES)')).toBe(0)
    same(sheetOf([0, 98, 201, 304, 351, 397], [0, 1, 2, 3, 4, 4])('FORECAST.ETS(1400,VALUES,TIMES,0,1)'), 13.737864077669903)
    same(sheetOf([1, 1.25, 1178.45, 2219.4, 5218.4, 6417.599999999999], count(6))('FORECAST.ETS.STAT(VALUES,TIMES,8)'), 1089.8391363787928)
  })

  test('a short season: by its second hill, and before a longer one with less power', () => {
    const season = (values: number[]) => sheetOf(count(values.length), values)('FORECAST.ETS.SEASONALITY(VALUES,TIMES)')
    expect(season([1622, 1610, 1845, 1553, 1199, 1721, 1714, 1897, 1716, 1274, 1821, 1785, 1815, 1764, 1464, 1798, 1745])).toBe(5)
    expect(season([763.8, 688.5, 778.1, 1057.6, 1013.9, 744.1, 947.9, 1161.8, 988.9, 652.4, 672.4, 915.8, 1090.5, 894.4, 865.8, 1052.2, 1082.5, 935.3, 659.5, 834.6, 1075.1, 988.2, 855.9, 1018.1, 1113.4, 1039.7, 752, 712, 1035.6, 1097.7])).toBe(4)
  })

  test('what rounding leaves of a 0 is 0, and an empty value is one where missing ones are', () => {
    expect(sheetOf(count(3), [0.3, 0.2, 0.1])('FORECAST.ETS(4,VALUES,TIMES,0)')).toBe(0)
    const f = (v: Value) => sheetOf(count(10), [1, 4, 2, 2, 4, 1, 0, 1, 4, v])
    same(f(null)('FORECAST.ETS(12,VALUES,TIMES,1,0)'), f(0)('FORECAST.ETS(12,VALUES,TIMES,1,0)') as number)
    expect(f(null)('FORECAST.ETS(12,VALUES,TIMES,1,1)')).not.toBe(f(0)('FORECAST.ETS(12,VALUES,TIMES,1,1)'))
  })
})

test('an array of dates, or of kinds of statistic, gives a result for each: the values are fitted once', () => {
  const f = sheetOf([], [])
  const [values, times] = ['{3;1;4;1;5;9}', '{1;2;3;4;5;6}']
  // (the two results of Excel, recorded by ClosedXML)
  same(f(`SUM(FORECAST.ETS({7;8},${values},${times}))`), 8.845371484715333 + 10.16470092894023)
  same(f(`INDEX(FORECAST.ETS({7,8},${values},${times}),1,2)`), 10.16470092894023)
  const one = (formula: string) => f(formula) as number
  same(f(`SUM(FORECAST.ETS.CONFINT({7;8},${values},${times}))`), one(`FORECAST.ETS.CONFINT(7,${values},${times})`) + one(`FORECAST.ETS.CONFINT(8,${values},${times})`))
  same(f(`SUM(FORECAST.ETS.STAT(${values},${times},{1;4;8}))`), [1, 4, 8].reduce((n, k) => n + one(`FORECAST.ETS.STAT(${values},${times},${k})`), 0))
  // one that has no result is an error by itself
  expect(f(`IFERROR(INDEX(FORECAST.ETS({7;"x"},${values},${times}),2),"none")`)).toBe('none')
  same(f(`INDEX(FORECAST.ETS({7;"x"},${values},${times}),1)`), 8.845371484715333)
  expect(f(`INDEX(FORECAST.ETS.STAT(${values},${times},{0;1}),1)`)).toBe('#NUM!')
  // ten thousand dates over a thousand values
  const many = sheetOf(count(1000), count(1000).map((i) => 100 + i + 20 * Math.sin(i / 2)))
  const t = performance.now()
  expect(many('COUNT(FORECAST.ETS(SEQUENCE(10000,1,1001),VALUES,TIMES))')).toBe(10000)
  expect(performance.now() - t).toBeLessThan(3000)
})
