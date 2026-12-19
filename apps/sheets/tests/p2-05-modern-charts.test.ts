import { describe, expect, it } from 'vitest'

import {
  computeErrorBarDeltas,
  computeTrendlineRegression,
  parseSeriesAnalytics,
  serializeSeriesAnalytics,
} from '../src/renderer/WorkbookVisuals'

describe('P2-05: Trendline regression math (all 6 types + R^2 + equation)', () => {
  it('computes exact Linear regression and R^2 = 1', () => {
    const points = [
      { x: 1, y: 5 },
      { x: 2, y: 8 },
      { x: 3, y: 11 },
      { x: 4, y: 14 },
    ]
    const reg = computeTrendlineRegression('linear', points)!
    expect(reg.coefficients[1]).toBeCloseTo(3, 6)
    expect(reg.coefficients[0]).toBeCloseTo(2, 6)
    expect(reg.rSquared).toBeCloseTo(1, 6)
    expect(reg.equation).toContain('3x')
  })

  it('computes exact Exponential regression y = a * e^(bx) and R^2 = 1', () => {
    const points = [1, 2, 3, 4, 5].map((x) => ({ x, y: 2 * Math.exp(0.5 * x) }))
    const reg = computeTrendlineRegression('exp', points)!
    expect(reg.coefficients[0]).toBeCloseTo(2, 5)
    expect(reg.coefficients[1]).toBeCloseTo(0.5, 5)
    expect(reg.evaluate(3)).toBeCloseTo(2 * Math.exp(1.5), 5)
    expect(reg.rSquared).toBeCloseTo(1, 6)
    expect(reg.equation).toContain('e^(')
  })

  it('computes exact Logarithmic regression y = a * ln(x) + b and R^2 = 1', () => {
    const points = [1, 2, 3, 4, 5].map((x) => ({ x, y: 4 * Math.log(x) + 1.5 }))
    const reg = computeTrendlineRegression('log', points)!
    expect(reg.coefficients[1]).toBeCloseTo(4, 5)
    expect(reg.coefficients[0]).toBeCloseTo(1.5, 5)
    expect(reg.rSquared).toBeCloseTo(1, 6)
    expect(reg.equation).toContain('ln(x)')
  })

  it('computes exact Polynomial regression (degree 2 and degree 3) and R^2 = 1', () => {
    const quadPoints = [1, 2, 3, 4, 5].map((x) => ({ x, y: 2 * x * x - 3 * x + 1 }))
    const quad = computeTrendlineRegression('poly', quadPoints, { order: 2 })!
    expect(quad.coefficients[0]).toBeCloseTo(1, 4)
    expect(quad.coefficients[1]).toBeCloseTo(-3, 4)
    expect(quad.coefficients[2]).toBeCloseTo(2, 4)
    expect(quad.rSquared).toBeCloseTo(1, 6)
    expect(quad.equation).toContain('x^2')

    const cubicPoints = [1, 2, 3, 4, 5, 6].map((x) => ({ x, y: x ** 3 - 2 * x ** 2 + x + 4 }))
    const cubic = computeTrendlineRegression('poly', cubicPoints, { order: 3 })!
    expect(cubic.evaluate(4)).toBeCloseTo(40, 3)
    expect(cubic.rSquared).toBeCloseTo(1, 6)
    expect(cubic.equation).toContain('x^3')
  })

  it('computes exact Power regression y = a * x^b and R^2 = 1', () => {
    const points = [1, 2, 3, 4, 5].map((x) => ({ x, y: 3 * x ** 1.5 }))
    const reg = computeTrendlineRegression('power', points)!
    expect(reg.coefficients[0]).toBeCloseTo(3, 5)
    expect(reg.coefficients[1]).toBeCloseTo(1.5, 5)
    expect(reg.rSquared).toBeCloseTo(1, 6)
    expect(reg.equation).toContain('x^1.5')
  })

  it('computes Moving Average with configurable period', () => {
    const points = [
      { x: 1, y: 10 },
      { x: 2, y: 20 },
      { x: 3, y: 30 },
      { x: 4, y: 40 },
    ]
    const reg = computeTrendlineRegression('movingAvg', points, { period: 3 })!
    expect(reg.samples).toEqual([
      { x: 3, y: 20 },
      { x: 4, y: 30 },
    ])
    expect(reg.rSquared).toBeNull()
    expect(reg.equation).toContain('3-per.')
  })
})

describe('P2-05: Error bar deltas & series analytics codec', () => {
  it('computes error bar deltas for fixedVal, percentage, stdDev, stdErr, and cust', () => {
    const values = [10, 20, 30, 40]
    expect(
      computeErrorBarDeltas(values, { dir: 'y', barType: 'both', valType: 'fixedVal', val: 2 }),
    ).toEqual([
      { plus: 2, minus: 2 },
      { plus: 2, minus: 2 },
      { plus: 2, minus: 2 },
      { plus: 2, minus: 2 },
    ])

    expect(
      computeErrorBarDeltas(values, { dir: 'y', barType: 'plus', valType: 'percentage', val: 10 }),
    ).toEqual([
      { plus: 1, minus: 0 },
      { plus: 2, minus: 0 },
      { plus: 3, minus: 0 },
      { plus: 4, minus: 0 },
    ])

    const stdDev = computeErrorBarDeltas(values, {
      dir: 'y',
      barType: 'both',
      valType: 'stdDev',
      val: 1,
    })
    // Sample std dev of [10, 20, 30, 40] = sqrt(500 / 3) ~= 12.909944
    expect(stdDev[0]!.plus).toBeCloseTo(Math.sqrt(500 / 3), 5)

    const stdErr = computeErrorBarDeltas(values, {
      dir: 'y',
      barType: 'both',
      valType: 'stdErr',
    })
    expect(stdErr[0]!.plus).toBeCloseTo(Math.sqrt(500 / 3) / 2, 5)

    expect(
      computeErrorBarDeltas(values, {
        dir: 'y',
        barType: 'minus',
        valType: 'cust',
        plusValues: [1, 2, 3, 4],
        minusValues: [5, 6, 7, 8],
      }),
    ).toEqual([
      { plus: 0, minus: 5 },
      { plus: 0, minus: 6 },
      { plus: 0, minus: 7 },
      { plus: 0, minus: 8 },
    ])
  })

  it('round-trips plain and structured series analytics envelopes', () => {
    expect(parseSeriesAnalytics('linear')).toEqual({ trendline: { type: 'linear' } })
    expect(serializeSeriesAnalytics({ trendline: { type: 'linear' } })).toBe('linear')

    const rich = {
      trendline: { type: 'poly' as const, order: 3, dispEq: true, dispRSqr: true },
      errBars: [
        { dir: 'y' as const, barType: 'both' as const, valType: 'percentage' as const, val: 5 },
      ],
      subtotals: [2, 5],
    }
    const serialized = serializeSeriesAnalytics(rich)
    expect(parseSeriesAnalytics(serialized)).toEqual(rich)
  })
})
