import { describe, expect, it } from 'vitest'

import {
  buildValuesFilterColumn,
  collectColumnColors,
  computeSortByColorOrder,
  evaluateAverageFilter,
  evaluateDynamicDateFilter,
  evaluateTop10Filter,
  excelSerialToUtcDate,
  matchesDynamicDate,
} from '../src/renderer/filter-enhancements'

describe('AutoFilter enhancements', () => {
  const numericRows = [
    { row: 1, value: 10 },
    { row: 2, value: 50 },
    { row: 3, value: 30 },
    { row: 4, value: 50 },
    { row: 5, value: 20 },
    { row: 6, value: 40 },
    { row: 7, value: 'N/A' },
  ]

  it('evaluates Top N / Bottom N items and percents with Excel tie inclusion', () => {
    // Top 2 items: 50 (row 2) and 50 (row 4)
    expect(evaluateTop10Filter(numericRows, { direction: 'top', count: 2, unit: 'items' })).toEqual(
      new Set([2, 4]),
    )

    // Top 1 item: both rows tied at 50 are included
    expect(evaluateTop10Filter(numericRows, { direction: 'top', count: 1, unit: 'items' })).toEqual(
      new Set([2, 4]),
    )

    // Bottom 2 items: 10 (row 1) and 20 (row 5)
    expect(
      evaluateTop10Filter(numericRows, { direction: 'bottom', count: 2, unit: 'items' }),
    ).toEqual(new Set([1, 5]))

    // Top 50% of 6 numeric rows = top 3 -> 50, 50, 40 (rows 2, 4, 6)
    expect(
      evaluateTop10Filter(numericRows, { direction: 'top', count: 50, unit: 'percent' }),
    ).toEqual(new Set([2, 4, 6]))
  })

  it('evaluates Above Average and Below Average filters', () => {
    // Mean of [10, 50, 30, 50, 20, 40] = 200 / 6 = 33.333...
    const above = evaluateAverageFilter(numericRows, 'above')
    expect(above.average).toBeCloseTo(33.3333, 3)
    expect(above.matchedRows).toEqual(new Set([2, 4, 6]))

    const below = evaluateAverageFilter(numericRows, 'below')
    expect(below.matchedRows).toEqual(new Set([1, 3, 5]))
  })

  it('evaluates all Dynamic Date Filters accurately (including year/month boundaries and Excel serials)', () => {
    // Reference date: Wednesday, 2026-01-14 (Q1, week Sun Jan 11 .. Sat Jan 17, last month = Dec 2025)
    const ref = new Date(Date.UTC(2026, 0, 14))
    const serialJan14 = (Date.UTC(2026, 0, 14) - Date.UTC(1899, 11, 30)) / 86_400_000
    expect(excelSerialToUtcDate(serialJan14).toISOString().slice(0, 10)).toBe('2026-01-14')

    const dateRows = [
      { row: 1, value: serialJan14, isDate: true }, // Today (2026-01-14)
      { row: 2, value: '2026-01-13' }, // Yesterday
      { row: 3, value: '2026-01-15' }, // Tomorrow
      { row: 4, value: '2026-01-11' }, // This Week (Sunday)
      { row: 5, value: '2026-01-25' }, // This Month (not YTD since > Jan 14)
      { row: 6, value: '2025-12-20' }, // Last Month (Dec 2025)
      { row: 7, value: '2026-03-01' }, // This Quarter (Q1)
      { row: 8, value: '2026-10-10' }, // This Year (Q4)
      { row: 9, value: '2025-06-01' }, // Prior Year
    ]

    expect(evaluateDynamicDateFilter(dateRows, 'today', { now: ref })).toEqual(new Set([1]))
    expect(evaluateDynamicDateFilter(dateRows, 'yesterday', { now: ref })).toEqual(new Set([2]))
    expect(evaluateDynamicDateFilter(dateRows, 'tomorrow', { now: ref })).toEqual(new Set([3]))
    expect(evaluateDynamicDateFilter(dateRows, 'thisWeek', { now: ref })).toEqual(
      new Set([1, 2, 3, 4]),
    )
    expect(evaluateDynamicDateFilter(dateRows, 'thisMonth', { now: ref })).toEqual(
      new Set([1, 2, 3, 4, 5]),
    )
    expect(evaluateDynamicDateFilter(dateRows, 'lastMonth', { now: ref })).toEqual(new Set([6]))
    expect(evaluateDynamicDateFilter(dateRows, 'thisQuarter', { now: ref })).toEqual(
      new Set([1, 2, 3, 4, 5, 7]),
    )
    expect(evaluateDynamicDateFilter(dateRows, 'thisYear', { now: ref })).toEqual(
      new Set([1, 2, 3, 4, 5, 7, 8]),
    )
    expect(evaluateDynamicDateFilter(dateRows, 'yearToDate', { now: ref })).toEqual(
      new Set([1, 2, 4]),
    )

    expect(matchesDynamicDate(new Date(Date.UTC(2026, 0, 14)), 'today', ref)).toBe(true)
  })

  it('collects column colors and computes stable Sort by Color order', () => {
    const cells = [
      { row: 1, fillColor: '#ffffff', fontColor: '#000000' },
      { row: 2, fillColor: '#ffeb9c', fontColor: '#c00000' },
      { row: 3, fillColor: '#c6efce', fontColor: '#000000' },
      { row: 4, fillColor: '#FFEB9C', fontColor: '#c00000' },
    ]

    expect(collectColumnColors(cells)).toEqual({
      cellColors: ['#FFFFFF', '#FFEB9C', '#C6EFCE'],
      fontColors: ['#000000', '#C00000'],
    })

    expect(
      computeSortByColorOrder(cells, { kind: 'cellColor', color: '#ffeb9c', position: 'top' }),
    ).toEqual([2, 4, 1, 3])
    expect(
      computeSortByColorOrder(cells, { kind: 'fontColor', color: '#c00000', position: 'bottom' }),
    ).toEqual([1, 3, 2, 4])

    expect(buildValuesFilterColumn(3, new Set(['50', '40', '']))).toEqual({
      colId: 3,
      filters: { filters: ['50', '40'], blank: true },
    })
  })
})
