import { describe, expect, it } from 'vitest'

import {
  classifyClipboardSourceShape,
  planAxisClipboardInsert,
  planPartialRangeClipboardInsert,
} from '../src/renderer/insert-clipboard-cells'

describe('classifyClipboardSourceShape', () => {
  it('identifies whole rows, whole columns, and partial cell ranges', () => {
    expect(classifyClipboardSourceShape(2, 3, 0, 25, 100, 26)).toBe('rows')
    expect(classifyClipboardSourceShape(0, 99, 1, 2, 100, 26)).toBe('columns')
    expect(classifyClipboardSourceShape(1, 3, 1, 2, 100, 26)).toBe('range')
  })
})

describe('planAxisClipboardInsert (whole rows / columns)', () => {
  it('plans a Copy insert without removing source lines', () => {
    const plan = planAxisClipboardInsert(2, 3, 5, true, false)
    expect(plan).toEqual({
      noop: false,
      count: 2,
      insertStart: 5,
      insertEnd: 6,
      removeStart: null,
      removeEnd: null,
      finalStart: 5,
      finalEnd: 6,
    })
  })

  it('plans a Cut move upward on the same sheet, shifting the removal index down', () => {
    const plan = planAxisClipboardInsert(4, 5, 1, true, true)
    expect(plan).toEqual({
      noop: false,
      count: 2,
      insertStart: 1,
      insertEnd: 2,
      removeStart: 6,
      removeEnd: 7,
      finalStart: 1,
      finalEnd: 2,
    })
  })

  it('plans a Cut move downward on the same sheet, adjusting final landing position', () => {
    const plan = planAxisClipboardInsert(1, 2, 6, true, true)
    expect(plan).toEqual({
      noop: false,
      count: 2,
      insertStart: 6,
      insertEnd: 7,
      removeStart: 1,
      removeEnd: 2,
      finalStart: 4,
      finalEnd: 5,
    })
  })

  it('treats Cut onto itself or directly after itself as a no-op', () => {
    expect(planAxisClipboardInsert(2, 3, 2, true, true).noop).toBe(true)
    expect(planAxisClipboardInsert(2, 3, 4, true, true).noop).toBe(true)
  })

  it('plans cross-sheet Cut without shifting source indices', () => {
    const plan = planAxisClipboardInsert(2, 3, 0, false, true)
    expect(plan).toEqual({
      noop: false,
      count: 2,
      insertStart: 0,
      insertEnd: 1,
      removeStart: 2,
      removeEnd: 3,
      finalStart: 0,
      finalEnd: 1,
    })
  })
})

describe('planPartialRangeClipboardInsert (partial ranges)', () => {
  it('shifts target by source dimensions for Copy without cleanup', () => {
    const plan = planPartialRangeClipboardInsert(
      { startRow: 0, endRow: 1, startColumn: 0, endColumn: 2 },
      4,
      1,
      'shift-vertical',
      true,
      false,
    )
    expect(plan.noop).toBe(false)
    expect(plan.targetRange).toEqual({ startRow: 4, endRow: 5, startColumn: 1, endColumn: 3 })
    expect(plan.cleanup).toEqual({ kind: 'none' })
  })

  it('deletes shifted source up when Cut moves upward in the exact same columns', () => {
    const plan = planPartialRangeClipboardInsert(
      { startRow: 4, endRow: 5, startColumn: 1, endColumn: 2 },
      1,
      1,
      'shift-vertical',
      true,
      true,
    )
    expect(plan.noop).toBe(false)
    expect(plan.cleanup).toEqual({
      kind: 'delete-up',
      range: { startRow: 6, endRow: 7, startColumn: 1, endColumn: 2 },
    })
    expect(plan.finalRange).toEqual({ startRow: 1, endRow: 2, startColumn: 1, endColumn: 2 })
  })

  it('deletes original source up and adjusts final range when Cut moves downward in same columns', () => {
    const plan = planPartialRangeClipboardInsert(
      { startRow: 1, endRow: 2, startColumn: 1, endColumn: 2 },
      5,
      1,
      'shift-vertical',
      true,
      true,
    )
    expect(plan.noop).toBe(false)
    expect(plan.cleanup).toEqual({
      kind: 'delete-up',
      range: { startRow: 1, endRow: 2, startColumn: 1, endColumn: 2 },
    })
    expect(plan.finalRange).toEqual({ startRow: 3, endRow: 4, startColumn: 1, endColumn: 2 })
  })

  it('clears source cells when Cut shifts into disjoint columns', () => {
    const plan = planPartialRangeClipboardInsert(
      { startRow: 0, endRow: 1, startColumn: 0, endColumn: 0 },
      0,
      3,
      'shift-vertical',
      true,
      true,
    )
    expect(plan.noop).toBe(false)
    expect(plan.cleanup).toEqual({
      kind: 'clear-cells',
      coords: [
        { row: 0, col: 0 },
        { row: 1, col: 0 },
      ],
    })
  })

  it('deletes shifted source left when Cut moves left in the exact same rows', () => {
    const plan = planPartialRangeClipboardInsert(
      { startRow: 2, endRow: 2, startColumn: 4, endColumn: 5 },
      2,
      1,
      'shift-horizontal',
      true,
      true,
    )
    expect(plan.noop).toBe(false)
    expect(plan.cleanup).toEqual({
      kind: 'delete-left',
      range: { startRow: 2, endRow: 2, startColumn: 6, endColumn: 7 },
    })
  })

  it('treats Cut onto its own position as a no-op', () => {
    const plan = planPartialRangeClipboardInsert(
      { startRow: 2, endRow: 3, startColumn: 1, endColumn: 2 },
      2,
      1,
      'shift-vertical',
      true,
      true,
    )
    expect(plan.noop).toBe(true)
  })
})
