import { describe, expect, it } from 'vitest'

import {
  applyCustomSort,
  BUILTIN_CUSTOM_LISTS,
  computeCustomSortOrder,
  createSortLevel,
  duplicateSortLevel,
  reorderSortLevel,
  type CustomSortSpec,
  type SortableCell,
} from '../src/renderer/CustomSortDialog'

const c = (
  value: SortableCell['value'],
  opts?: { fillColor?: string; fontColor?: string },
): SortableCell => ({ value, ...opts })

describe('CustomSortDialog multi-level sort engine', () => {
  it('supports unlimited tie-breaking levels and preserves header row', () => {
    const matrix: SortableCell[][] = [
      [c('Dept'), c('Score'), c('Name')],
      [c('Sales'), c(80), c('Bob')],
      [c('Eng'), c(95), c('Cara')],
      [c('Sales'), c(95), c('Alice')],
      [c('Eng'), c(95), c('Dan')],
    ]

    const spec: CustomSortSpec = {
      hasHeader: true,
      levels: [
        createSortLevel(0, { sortOn: 'value', order: 'asc' }),
        createSortLevel(1, { sortOn: 'value', order: 'desc' }),
        createSortLevel(2, { sortOn: 'value', order: 'asc' }),
      ],
      options: { caseSensitive: false, orientation: 'topToBottom' },
    }

    const sorted = applyCustomSort(matrix, spec)
    expect(sorted.map((r) => r.map((cell) => cell.value))).toEqual([
      ['Dept', 'Score', 'Name'],
      ['Eng', 95, 'Cara'],
      ['Eng', 95, 'Dan'],
      ['Sales', 95, 'Alice'],
      ['Sales', 80, 'Bob'],
    ])
  })

  it('sorts by Cell Color and Font Color (On Top and On Bottom)', () => {
    const matrix: SortableCell[][] = [
      [c('Item', {}), c('Status', {})],
      [c('A', { fillColor: '#ffffff' }), c('ok', { fontColor: '#000000' })],
      [c('B', { fillColor: '#ffeb9c' }), c('warn', { fontColor: '#c00000' })],
      [c('C', { fillColor: '#c6efce' }), c('good', { fontColor: '#006100' })],
      [c('D', { fillColor: '#FFEB9C' }), c('warn2', { fontColor: '#c00000' })],
    ]

    const topFill = applyCustomSort(matrix, {
      hasHeader: true,
      levels: [createSortLevel(0, { sortOn: 'cellColor', order: 'onTop', color: '#ffeb9c' })],
      options: { caseSensitive: false, orientation: 'topToBottom' },
    })
    expect(topFill.map((r) => r[0]!.value)).toEqual(['Item', 'B', 'D', 'A', 'C'])

    const bottomFont = applyCustomSort(matrix, {
      hasHeader: true,
      levels: [createSortLevel(1, { sortOn: 'fontColor', order: 'onBottom', color: '#c00000' })],
      options: { caseSensitive: false, orientation: 'topToBottom' },
    })
    expect(bottomFont.map((r) => r[0]!.value)).toEqual(['Item', 'A', 'C', 'B', 'D'])
  })

  it('sorts by Custom List (built-in days/priority lists)', () => {
    const priorityList = BUILTIN_CUSTOM_LISTS.find((l) => l.id === 'priority-high-low')!
    const matrix: SortableCell[][] = [
      [c('Low')],
      [c('High')],
      [c('Other')],
      [c('Medium')],
      [c('high')],
    ]

    const sorted = applyCustomSort(matrix, {
      hasHeader: false,
      levels: [
        createSortLevel(0, {
          sortOn: 'value',
          order: 'customList',
          customList: priorityList.entries,
        }),
      ],
      options: { caseSensitive: false, orientation: 'topToBottom' },
    })
    expect(sorted.map((r) => r[0]!.value)).toEqual(['High', 'high', 'Medium', 'Low', 'Other'])
  })

  it('honors Case Sensitive option and Left-to-Right orientation', () => {
    const caseMatrix: SortableCell[][] = [[c('A')], [c('a')], [c('B')], [c('b')]]
    const insensitive = computeCustomSortOrder(caseMatrix, {
      hasHeader: false,
      levels: [createSortLevel(0, { sortOn: 'value', order: 'asc' })],
      options: { caseSensitive: false, orientation: 'topToBottom' },
    })
    // Case-insensitive keeps stable order for equal ties: 'A' (0) before 'a' (1)
    expect(insensitive).toEqual([0, 1, 2, 3])

    const sensitive = computeCustomSortOrder(caseMatrix, {
      hasHeader: false,
      levels: [createSortLevel(0, { sortOn: 'value', order: 'asc' })],
      options: { caseSensitive: true, orientation: 'topToBottom' },
    })
    // Excel ascending case-sensitive sort places lowercase before uppercase: a, A, b, B
    expect(sensitive).toEqual([1, 0, 3, 2])

    // Left-to-right column sort preserving column 0 header
    const horizontal: SortableCell[][] = [
      [c('Month'), c('Mar'), c('Jan'), c('Feb')],
      [c('Revenue'), c(300), c(100), c(200)],
    ]
    const months = BUILTIN_CUSTOM_LISTS.find((l) => l.id === 'months-short')!
    const sortedCols = applyCustomSort(horizontal, {
      hasHeader: true,
      levels: [
        createSortLevel(0, { sortOn: 'value', order: 'customList', customList: months.entries }),
      ],
      options: { caseSensitive: false, orientation: 'leftToRight' },
    })
    expect(sortedCols.map((r) => r.map((cell) => cell.value))).toEqual([
      ['Month', 'Jan', 'Feb', 'Mar'],
      ['Revenue', 100, 200, 300],
    ])
  })

  it('duplicates and reorders sort levels cleanly', () => {
    const l1 = createSortLevel(0, { order: 'asc' })
    const l2 = createSortLevel(1, { order: 'desc' })
    const duped = duplicateSortLevel([l1, l2], 0)
    expect(duped).toHaveLength(3)
    expect(duped[1]!.keyIndex).toBe(0)
    expect(duped[1]!.id).not.toBe(l1.id)

    const movedUp = reorderSortLevel(duped, 2, -1)
    expect(movedUp[1]!.id).toBe(l2.id)
  })
})
