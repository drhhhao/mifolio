import { describe, expect, it } from 'vitest'

import {
  applyShiftInsertOnMatrix,
  computeEdgeJumpTarget,
  computeShiftInsertPlan,
  detectSelectionBorderEdge,
  formatHeaderResizeTooltip,
  planCtrlDragCopy,
} from '../src/renderer/border-drag-ops'
import {
  applyAutoFillDateOption,
  fillMonths,
  fillWeekdays,
  fillYears,
} from '../src/renderer/ctrl-drag-fill'

describe('border-drag-ops helpers', () => {
  it('detects top, bottom, left, right edges while excluding the bottom-right fill handle', () => {
    const rect = { left: 100, top: 200, right: 300, bottom: 260 }
    expect(detectSelectionBorderEdge(rect, { x: 200, y: 201 })).toBe('top')
    expect(detectSelectionBorderEdge(rect, { x: 200, y: 259 })).toBe('bottom')
    expect(detectSelectionBorderEdge(rect, { x: 102, y: 230 })).toBe('left')
    expect(detectSelectionBorderEdge(rect, { x: 298, y: 230 })).toBe('right')
    // Interior point returns null
    expect(detectSelectionBorderEdge(rect, { x: 200, y: 230 })).toBeNull()
    // Bottom-right fill handle corner is excluded
    expect(detectSelectionBorderEdge(rect, { x: 300, y: 260 })).toBeNull()
  })

  it('jumps to contiguous data edges on double-click border (matching Ctrl+Arrow)', () => {
    // Filled block at rows 2..5 in column 1, and another cell at row 9
    const filled = new Set(['2:1', '3:1', '4:1', '5:1', '9:1'])
    const hasValue = (r: number, c: number) => filled.has(`${r}:${c}`)

    // From top of filled block going down -> stops at last contiguous filled cell (row 5)
    expect(computeEdgeJumpTarget(2, 1, 'bottom', 20, 10, hasValue)).toEqual({ row: 5, col: 1 })
    // From bottom of filled block going down -> jumps across blanks to next filled cell (row 9)
    expect(computeEdgeJumpTarget(5, 1, 'bottom', 20, 10, hasValue)).toEqual({ row: 9, col: 1 })
    // From last filled cell going down -> hits sheet boundary (row 20)
    expect(computeEdgeJumpTarget(9, 1, 'bottom', 20, 10, hasValue)).toEqual({ row: 20, col: 1 })
    // Going up from row 5 -> hits row 2
    expect(computeEdgeJumpTarget(5, 1, 'top', 20, 10, hasValue)).toEqual({ row: 2, col: 1 })
    // Going right into empty space -> hits maxCol
    expect(computeEdgeJumpTarget(2, 1, 'right', 20, 10, hasValue)).toEqual({ row: 2, col: 10 })
  })

  it('plans Ctrl+drag range copy preserving dimensions', () => {
    const target = planCtrlDragCopy({ startRow: 1, endRow: 3, startColumn: 2, endColumn: 4 }, 10, 6)
    expect(target).toMatchObject({
      startRow: 10,
      endRow: 12,
      startColumn: 6,
      endColumn: 8,
    })
  })

  it('computes and applies Shift+drag insert-and-shift vertically and horizontally without overwriting', () => {
    const grid = [
      ['A0', 'B0', 'C0', 'D0'],
      ['A1', 'B1', 'C1', 'D1'],
      ['A2', 'B2', 'C2', 'D2'],
      ['A3', 'B3', 'C3', 'D3'],
      ['A4', 'B4', 'C4', 'D4'],
    ]

    // Shift+drag row 1 down to row 3 in col 0..1 -> rows 2..3 shift UP into 1..2, row 1 lands at 3
    const down = applyShiftInsertOnMatrix(
      grid,
      { startRow: 1, endRow: 1, startColumn: 0, endColumn: 1 },
      3,
      0,
      'vertical',
    )
    expect(down.plan.axis).toBe('vertical')
    expect(down.grid.map((r) => r.slice(0, 2))).toEqual([
      ['A0', 'B0'],
      ['A2', 'B2'],
      ['A3', 'B3'],
      ['A1', 'B1'],
      ['A4', 'B4'],
    ])
    // Columns outside the selection stay untouched
    expect(down.grid.map((r) => r[2])).toEqual(['C0', 'C1', 'C2', 'C3', 'C4'])

    // Shift+drag col 3 left to col 1 in row 0 -> cols 1..2 shift RIGHT
    const left = applyShiftInsertOnMatrix(
      grid,
      { startRow: 0, endRow: 0, startColumn: 3, endColumn: 3 },
      0,
      1,
      'horizontal',
    )
    expect(left.plan.axis).toBe('horizontal')
    expect(left.grid[0]).toEqual(['A0', 'D0', 'B0', 'C0'])

    const plan = computeShiftInsertPlan(
      { startRow: 0, endRow: 1, startColumn: 0, endColumn: 0 },
      4,
      0,
    )
    expect(plan.axis).toBe('vertical')
    expect(plan.targetRange).toMatchObject({ startRow: 3, endRow: 4, startColumn: 0, endColumn: 0 })
  })

  it('formats live column width and row height HUD tooltips', () => {
    expect(formatHeaderResizeTooltip('col', 64)).toBe('Width: 8.43 (64 px)')
    expect(formatHeaderResizeTooltip('col', 12)).toBe('Width: 1.00 (12 px)')
    expect(formatHeaderResizeTooltip('row', 20)).toBe('Height: 15.00 (20 px)')
  })
})

describe('AutoFill date-series helpers', () => {
  // 2026-05-01 is Friday -> Excel 1900 serial = 46143
  const FRI_2026_05_01 = (Date.UTC(2026, 4, 1) - Date.UTC(1899, 11, 30)) / 86_400_000
  // 2024-01-31 (leap year) -> tests month-end clamping Jan 31 -> Feb 29 -> Mar 31 -> Apr 30
  const JAN_31_2024 = (Date.UTC(2024, 0, 31) - Date.UTC(1899, 11, 30)) / 86_400_000

  it('fillWeekdays skips Saturdays and Sundays', () => {
    const serials = fillWeekdays(FRI_2026_05_01, 4)
    // Fri (+0), Mon (+3), Tue (+4), Wed (+5)
    expect(serials).toEqual([
      FRI_2026_05_01,
      FRI_2026_05_01 + 3,
      FRI_2026_05_01 + 4,
      FRI_2026_05_01 + 5,
    ])
  })

  it('fillMonths preserves month-end anchor without permanent drift', () => {
    const serials = fillMonths(JAN_31_2024, 4)
    const dates = serials.map((s) =>
      new Date(Date.UTC(1899, 11, 30) + s * 86_400_000).toISOString().slice(0, 10),
    )
    expect(dates).toEqual(['2024-01-31', '2024-02-29', '2024-03-31', '2024-04-30'])
  })

  it('fillYears steps calendar years and clamps leap day properly', () => {
    const feb29 = (Date.UTC(2024, 1, 29) - Date.UTC(1899, 11, 30)) / 86_400_000
    const serials = fillYears(feb29, 5)
    const dates = serials.map((s) =>
      new Date(Date.UTC(1899, 11, 30) + s * 86_400_000).toISOString().slice(0, 10),
    )
    expect(dates).toEqual(['2024-02-29', '2025-02-28', '2026-02-28', '2027-02-28', '2028-02-29'])
  })

  it('applyAutoFillDateOption dispatches days/weekdays/months/years', () => {
    expect(applyAutoFillDateOption(FRI_2026_05_01, 3, 'days')).toEqual([
      FRI_2026_05_01,
      FRI_2026_05_01 + 1,
      FRI_2026_05_01 + 2,
    ])
    expect(applyAutoFillDateOption(FRI_2026_05_01, 2, 'weekdays')).toEqual([
      FRI_2026_05_01,
      FRI_2026_05_01 + 3,
    ])
  })
})
