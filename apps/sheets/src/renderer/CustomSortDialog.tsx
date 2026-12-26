import { useState } from 'react'

import { excelTextCompare } from './excel-parity/collation'
import { useI18n } from './i18n/locale'
import { useModalDialog } from './modal-dialog'
import { SheetsChevron, SheetsCollapse } from './SheetsMotion'
import './CustomSortDialog.css'

/// Excel-parity Custom Sort dialog and multi-level sort engine.
/// Supports unlimited sort levels (Add / Delete / Copy / Move Up / Move Down),
/// Sort On (Cell Values, Cell Color, Font Color), Order (A-Z, Z-A, On Top,
/// On Bottom, Custom List), Case Sensitive matching, and Top-to-Bottom vs
/// Left-to-Right orientation.

export type CustomSortOn = 'value' | 'cellColor' | 'fontColor'
export type CustomSortOrder = 'asc' | 'desc' | 'onTop' | 'onBottom' | 'customList'
export type CustomSortOrientation = 'topToBottom' | 'leftToRight'

export interface BuiltinCustomList {
  readonly id: string
  readonly label: string
  readonly entries: readonly string[]
}

export const BUILTIN_CUSTOM_LISTS: readonly BuiltinCustomList[] = [
  {
    id: 'days-short',
    label: 'Sun, Mon, Tue, Wed, Thu, Fri, Sat',
    entries: ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'],
  },
  {
    id: 'days-long',
    label: 'Sunday, Monday, Tuesday, Wednesday, Thursday, Friday, Saturday',
    entries: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
  },
  {
    id: 'months-short',
    label: 'Jan, Feb, Mar, Apr, May, Jun, Jul, Aug, Sep, Oct, Nov, Dec',
    entries: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  },
  {
    id: 'months-long',
    label: 'January, February, March, ..., December',
    entries: [
      'January',
      'February',
      'March',
      'April',
      'May',
      'June',
      'July',
      'August',
      'September',
      'October',
      'November',
      'December',
    ],
  },
  {
    id: 'priority-high-low',
    label: 'High, Medium, Low',
    entries: ['High', 'Medium', 'Low'],
  },
  {
    id: 'priority-low-high',
    label: 'Low, Medium, High',
    entries: ['Low', 'Medium', 'High'],
  },
]

export interface CustomSortLevel {
  readonly id: string
  /// Zero-based column offset (for topToBottom) or row offset (for leftToRight).
  readonly keyIndex: number
  readonly sortOn: CustomSortOn
  readonly order: CustomSortOrder
  /// Hex color when sortOn is 'cellColor' or 'fontColor'.
  readonly color?: string | undefined
  /// Custom ordered entries when order is 'customList'.
  readonly customList?: readonly string[] | undefined
}

export interface CustomSortOptions {
  readonly caseSensitive: boolean
  readonly orientation: CustomSortOrientation
}

export interface CustomSortSpec {
  readonly hasHeader: boolean
  readonly levels: readonly CustomSortLevel[]
  readonly options: CustomSortOptions
}

export interface SortableCell {
  readonly value: string | number | boolean | null | undefined
  readonly fillColor?: string | null
  readonly fontColor?: string | null
}

export interface CustomSortAxisOption {
  readonly index: number
  readonly label: string
  readonly cellColors?: readonly string[]
  readonly fontColors?: readonly string[]
}

export interface CustomSortDialogProps {
  readonly columns: readonly CustomSortAxisOption[]
  readonly rows?: readonly CustomSortAxisOption[]
  readonly initialHasHeader?: boolean
  readonly initialSpec?: Partial<CustomSortSpec>
  readonly onApply: (spec: CustomSortSpec) => void
  readonly onClose: () => void
}

let levelCounter = 1
export function createSortLevel(
  keyIndex: number,
  overrides: Partial<CustomSortLevel> = {},
): CustomSortLevel {
  levelCounter += 1
  return {
    id: `sort-level-${levelCounter}`,
    keyIndex,
    sortOn: 'value',
    order: 'asc',
    ...overrides,
  }
}

export function reorderSortLevel(
  levels: readonly CustomSortLevel[],
  index: number,
  direction: -1 | 1,
): CustomSortLevel[] {
  const target = index + direction
  if (index < 0 || index >= levels.length || target < 0 || target >= levels.length) {
    return [...levels]
  }
  const next = [...levels]
  const [moved] = next.splice(index, 1)
  next.splice(target, 0, moved!)
  return next
}

export function duplicateSortLevel(
  levels: readonly CustomSortLevel[],
  index: number,
): CustomSortLevel[] {
  const source = levels[index]
  if (!source) return [...levels]
  const copy = createSortLevel(source.keyIndex, {
    sortOn: source.sortOn,
    order: source.order,
    color: source.color,
    customList: source.customList ? [...source.customList] : undefined,
  })
  const next = [...levels]
  next.splice(index + 1, 0, copy)
  return next
}

function normalizeColor(color: string | null | undefined): string {
  return (color ?? '').trim().toLowerCase()
}

function isBlank(value: SortableCell['value']): boolean {
  return value === null || value === undefined || value === ''
}

function compareByValue(
  aVal: SortableCell['value'],
  bVal: SortableCell['value'],
  ascending: boolean,
  caseSensitive: boolean,
): number {
  const aBlank = isBlank(aVal)
  const bBlank = isBlank(bVal)
  if (aBlank && bBlank) return 0
  // Blanks always sort last in both ascending and descending directions (Excel behavior).
  if (aBlank) return 1
  if (bBlank) return -1

  const rank = (value: Exclude<SortableCell['value'], null | undefined>): number =>
    typeof value === 'number' ? 0 : typeof value === 'string' ? 1 : 2
  const rankA = rank(aVal!)
  const rankB = rank(bVal!)
  let cmp: number
  if (rankA !== rankB) {
    cmp = rankA - rankB
  } else if (typeof aVal === 'number' && typeof bVal === 'number') {
    cmp = aVal < bVal ? -1 : aVal > bVal ? 1 : 0
  } else if (typeof aVal === 'boolean' && typeof bVal === 'boolean') {
    cmp = Number(aVal) - Number(bVal)
  } else {
    const aStr = String(aVal)
    const bStr = String(bVal)
    cmp = excelTextCompare(aStr, bStr)
    // Excel ascending case-sensitive sort places lowercase before uppercase (a < A).
    if (caseSensitive && cmp === 0 && aStr !== bStr) {
      cmp = aStr.localeCompare(bStr, 'en-US', { caseFirst: 'lower' })
    }
  }
  return ascending ? cmp : -cmp
}

function compareByCustomList(
  aVal: SortableCell['value'],
  bVal: SortableCell['value'],
  list: readonly string[],
  caseSensitive: boolean,
): number {
  const aBlank = isBlank(aVal)
  const bBlank = isBlank(bVal)
  if (aBlank && bBlank) return 0
  if (aBlank) return 1
  if (bBlank) return -1

  const normalize = (text: string): string =>
    caseSensitive ? text.trim() : text.trim().toLowerCase()
  const normalizedList = list.map(normalize)
  const idxA = normalizedList.indexOf(normalize(String(aVal)))
  const idxB = normalizedList.indexOf(normalize(String(bVal)))
  if (idxA !== -1 && idxB !== -1) return idxA - idxB
  if (idxA !== -1) return -1
  if (idxB !== -1) return 1
  return compareByValue(aVal, bVal, true, caseSensitive)
}

function compareByColor(
  aCell: SortableCell | undefined,
  bCell: SortableCell | undefined,
  sortOn: 'cellColor' | 'fontColor',
  targetColor: string | undefined,
  position: 'onTop' | 'onBottom',
): number {
  const want = normalizeColor(targetColor)
  if (!want) return 0
  const aMatch =
    normalizeColor(sortOn === 'cellColor' ? aCell?.fillColor : aCell?.fontColor) === want
  const bMatch =
    normalizeColor(sortOn === 'cellColor' ? bCell?.fillColor : bCell?.fontColor) === want
  if (aMatch === bMatch) return 0
  if (position === 'onTop') return aMatch ? -1 : 1
  return aMatch ? 1 : -1
}

function compareCellsForLevel(
  aCell: SortableCell | undefined,
  bCell: SortableCell | undefined,
  level: CustomSortLevel,
  caseSensitive: boolean,
): number {
  if (level.sortOn === 'cellColor' || level.sortOn === 'fontColor') {
    const pos = level.order === 'onBottom' ? 'onBottom' : 'onTop'
    return compareByColor(aCell, bCell, level.sortOn, level.color, pos)
  }
  if (level.order === 'customList' && level.customList && level.customList.length > 0) {
    return compareByCustomList(aCell?.value, bCell?.value, level.customList, caseSensitive)
  }
  return compareByValue(aCell?.value, bCell?.value, level.order !== 'desc', caseSensitive)
}

/// Computes the stable sorted permutation of data rows (for `topToBottom`) or
/// data columns (for `leftToRight`). Indexes returned are relative to the entire
/// matrix, keeping the header index fixed at 0 when `spec.hasHeader` is true.
export function computeCustomSortOrder(
  matrix: readonly (readonly SortableCell[])[],
  spec: CustomSortSpec,
): number[] {
  const rowCount = matrix.length
  const colCount = matrix[0]?.length ?? 0
  const isLeftToRight = spec.options.orientation === 'leftToRight'
  const total = isLeftToRight ? colCount : rowCount
  if (total === 0) return []

  const start = spec.hasHeader && total > 1 ? 1 : 0
  const headerPrefix = start === 1 ? [0] : []
  const movable = Array.from({ length: total - start }, (_, i) => i + start)

  movable.sort((aIdx, bIdx) => {
    for (const level of spec.levels) {
      const aCell = isLeftToRight ? matrix[level.keyIndex]?.[aIdx] : matrix[aIdx]?.[level.keyIndex]
      const bCell = isLeftToRight ? matrix[level.keyIndex]?.[bIdx] : matrix[bIdx]?.[level.keyIndex]
      const cmp = compareCellsForLevel(aCell, bCell, level, spec.options.caseSensitive)
      if (cmp !== 0) return cmp
    }
    return aIdx - bIdx
  })

  return [...headerPrefix, ...movable]
}

/// Applies `spec` to a 2D cell matrix, returning a new sorted matrix without
/// mutating the input.
export function applyCustomSort<T extends SortableCell>(
  matrix: readonly (readonly T[])[],
  spec: CustomSortSpec,
): T[][] {
  const order = computeCustomSortOrder(matrix, spec)
  if (spec.options.orientation === 'leftToRight') {
    return matrix.map((row) => order.map((colIdx) => row[colIdx]!))
  }
  return order.map((rowIdx) => [...matrix[rowIdx]!])
}

export function CustomSortDialog({
  columns,
  rows = [],
  initialHasHeader = true,
  initialSpec,
  onApply,
  onClose,
}: CustomSortDialogProps): React.JSX.Element {
  const { t } = useI18n()
  const [orientation, setOrientation] = useState<CustomSortOrientation>(
    initialSpec?.options?.orientation ?? 'topToBottom',
  )
  const [hasHeader, setHasHeader] = useState<boolean>(initialSpec?.hasHeader ?? initialHasHeader)
  const [caseSensitive, setCaseSensitive] = useState<boolean>(
    initialSpec?.options?.caseSensitive ?? false,
  )
  const [showOptions, setShowOptions] = useState(false)

  const axisOptions = orientation === 'leftToRight' && rows.length > 0 ? rows : columns

  const [levels, setLevels] = useState<CustomSortLevel[]>(() => {
    if (initialSpec?.levels && initialSpec.levels.length > 0) {
      return [...initialSpec.levels]
    }
    return [createSortLevel(axisOptions[0]?.index ?? 0)]
  })
  const [selectedIndex, setSelectedIndex] = useState<number>(0)
  const [customListDrafts, setCustomListDrafts] = useState<Record<string, string>>({})

  const updateLevel = (index: number, patch: Partial<CustomSortLevel>): void => {
    setLevels((prev) => prev.map((item, idx) => (idx === index ? { ...item, ...patch } : item)))
  }

  const handleAddLevel = (): void => {
    const used = new Set(levels.map((l) => l.keyIndex))
    const nextAxis = axisOptions.find((opt) => !used.has(opt.index)) ?? axisOptions[0]
    const added = createSortLevel(nextAxis?.index ?? 0)
    setLevels((prev) => [...prev, added])
    setSelectedIndex(levels.length)
  }

  const handleDeleteLevel = (): void => {
    if (levels.length <= 1) return
    setLevels((prev) => prev.filter((_, idx) => idx !== selectedIndex))
    setSelectedIndex((prev) => Math.max(0, Math.min(prev, levels.length - 2)))
  }

  const handleCopyLevel = (): void => {
    setLevels((prev) => duplicateSortLevel(prev, selectedIndex))
    setSelectedIndex((prev) => prev + 1)
  }

  const handleMove = (direction: -1 | 1): void => {
    const nextIndex = selectedIndex + direction
    if (nextIndex < 0 || nextIndex >= levels.length) return
    setLevels((prev) => reorderSortLevel(prev, selectedIndex, direction))
    setSelectedIndex(nextIndex)
  }

  const handleOrientationChange = (nextOrientation: CustomSortOrientation): void => {
    setOrientation(nextOrientation)
    const nextAxes = nextOrientation === 'leftToRight' && rows.length > 0 ? rows : columns
    const fallbackIndex = nextAxes[0]?.index ?? 0
    setLevels((prev) =>
      prev.map((level) => ({
        ...level,
        keyIndex: nextAxes.some((opt) => opt.index === level.keyIndex)
          ? level.keyIndex
          : fallbackIndex,
      })),
    )
  }

  const handleSubmit = (): void => {
    onApply({
      hasHeader,
      levels,
      options: {
        caseSensitive,
        orientation,
      },
    })
    onClose()
  }

  const modal = useModalDialog(onClose)

  return (
    <div className="dialog-backdrop" onClick={onClose}>
      <div
        className="format-cells-dialog custom-sort-dialog"
        role="dialog"
        {...modal}
        aria-label="Sort"
        onClick={(event) => event.stopPropagation()}
      >
        <header>Sort</header>
        <section className="dialog-body">
          <div className="cs-toolbar">
            <div className="cs-toolbar-actions">
              <button type="button" className="cs-btn" onClick={handleAddLevel}>
                + Add Level
              </button>
              <button
                type="button"
                className="cs-btn"
                disabled={levels.length <= 1}
                onClick={handleDeleteLevel}
              >
                Delete Level
              </button>
              <button type="button" className="cs-btn" onClick={handleCopyLevel}>
                Copy Level
              </button>
              <button
                type="button"
                className="cs-btn"
                disabled={selectedIndex <= 0}
                aria-label="Move Up"
                onClick={() => handleMove(-1)}
              >
                ▲
              </button>
              <button
                type="button"
                className="cs-btn"
                disabled={selectedIndex >= levels.length - 1}
                aria-label="Move Down"
                onClick={() => handleMove(1)}
              >
                ▼
              </button>
              <button
                type="button"
                className={`cs-btn ${showOptions ? 'active' : ''}`}
                aria-expanded={showOptions}
                onClick={() => setShowOptions((prev) => !prev)}
              >
                <SheetsChevron open={showOptions} />
                Options…
              </button>
            </div>
            <label className="dialog-check">
              <input
                type="checkbox"
                checked={hasHeader}
                onChange={(e) => setHasHeader(e.target.checked)}
              />
              My data has headers
            </label>
          </div>

          <SheetsCollapse open={showOptions}>
            <div className="cs-options-bar" aria-label="Sort Options">
              <label className="dialog-check">
                <input
                  type="checkbox"
                  checked={caseSensitive}
                  onChange={(e) => setCaseSensitive(e.target.checked)}
                />
                Case sensitive
              </label>
              <div className="cs-orientation-group" role="radiogroup" aria-label="Orientation">
                <label className="dialog-check">
                  <input
                    type="radio"
                    name="cs-orientation"
                    checked={orientation === 'topToBottom'}
                    onChange={() => handleOrientationChange('topToBottom')}
                  />
                  Sort top to bottom
                </label>
                <label className="dialog-check">
                  <input
                    type="radio"
                    name="cs-orientation"
                    checked={orientation === 'leftToRight'}
                    onChange={() => handleOrientationChange('leftToRight')}
                  />
                  Sort left to right
                </label>
              </div>
            </div>
          </SheetsCollapse>

          <div className="cs-levels-scroll">
            <table className="cs-levels-table">
              <thead>
                <tr>
                  <th style={{ width: 82 }}>{orientation === 'leftToRight' ? 'Row' : 'Column'}</th>
                  <th>{orientation === 'leftToRight' ? 'Sort by Row' : 'Sort by'}</th>
                  <th style={{ width: 132 }}>Sort On</th>
                  <th style={{ width: 220 }}>Order</th>
                </tr>
              </thead>
              <tbody>
                {levels.map((level, index) => {
                  const axisOption = axisOptions.find((opt) => opt.index === level.keyIndex)
                  const availableColors =
                    level.sortOn === 'cellColor'
                      ? (axisOption?.cellColors ?? [])
                      : level.sortOn === 'fontColor'
                        ? (axisOption?.fontColors ?? [])
                        : []

                  return (
                    <tr
                      key={level.id}
                      className={`cs-level-row ${index === selectedIndex ? 'selected' : ''}`}
                      onClick={() => setSelectedIndex(index)}
                    >
                      <td>{index === 0 ? 'Sort by' : 'Then by'}</td>
                      <td>
                        <select
                          aria-label={`Level ${index + 1} key`}
                          value={level.keyIndex}
                          onChange={(e) => updateLevel(index, { keyIndex: Number(e.target.value) })}
                        >
                          {axisOptions.map((opt) => (
                            <option key={opt.index} value={opt.index}>
                              {opt.label}
                            </option>
                          ))}
                        </select>
                      </td>
                      <td>
                        <select
                          aria-label={`Level ${index + 1} sort on`}
                          value={level.sortOn}
                          onChange={(e) => {
                            const nextSortOn = e.target.value as CustomSortOn
                            if (nextSortOn === 'value') {
                              updateLevel(index, {
                                sortOn: 'value',
                                order: 'asc',
                                color: undefined,
                              })
                            } else {
                              const colors =
                                nextSortOn === 'cellColor'
                                  ? (axisOption?.cellColors ?? [])
                                  : (axisOption?.fontColors ?? [])
                              updateLevel(index, {
                                sortOn: nextSortOn,
                                order: 'onTop',
                                color: colors[0] ?? '#ffff00',
                              })
                            }
                          }}
                        >
                          <option value="value">Cell Values</option>
                          <option value="cellColor">Cell Color</option>
                          <option value="fontColor">Font Color</option>
                        </select>
                      </td>
                      <td>
                        <div className="cs-order-stack">
                          {level.sortOn === 'value' ? (
                            <>
                              <select
                                aria-label={`Level ${index + 1} order`}
                                value={level.order}
                                onChange={(e) => {
                                  const nextOrder = e.target.value as CustomSortOrder
                                  updateLevel(index, {
                                    order: nextOrder,
                                    customList:
                                      nextOrder === 'customList'
                                        ? (level.customList ?? BUILTIN_CUSTOM_LISTS[0]!.entries)
                                        : undefined,
                                  })
                                }}
                              >
                                <option value="asc">A to Z (Smallest to Largest)</option>
                                <option value="desc">Z to A (Largest to Smallest)</option>
                                <option value="customList">Custom List…</option>
                              </select>
                              {level.order === 'customList' && (
                                <>
                                  <select
                                    aria-label={`Level ${index + 1} preset custom list`}
                                    value={
                                      BUILTIN_CUSTOM_LISTS.find(
                                        (preset) =>
                                          preset.entries.join(',') ===
                                          (level.customList ?? []).join(','),
                                      )?.id ?? 'custom'
                                    }
                                    onChange={(e) => {
                                      const picked = BUILTIN_CUSTOM_LISTS.find(
                                        (preset) => preset.id === e.target.value,
                                      )
                                      if (picked) {
                                        updateLevel(index, { customList: [...picked.entries] })
                                        setCustomListDrafts((prev) => ({
                                          ...prev,
                                          [level.id]: picked.entries.join(', '),
                                        }))
                                      }
                                    }}
                                  >
                                    {BUILTIN_CUSTOM_LISTS.map((preset) => (
                                      <option key={preset.id} value={preset.id}>
                                        {preset.label}
                                      </option>
                                    ))}
                                    <option value="custom">Custom entries…</option>
                                  </select>
                                  <input
                                    type="text"
                                    aria-label={`Level ${index + 1} custom list entries`}
                                    placeholder="High, Medium, Low"
                                    value={
                                      customListDrafts[level.id] ??
                                      (level.customList ?? []).join(', ')
                                    }
                                    onChange={(e) => {
                                      const raw = e.target.value
                                      setCustomListDrafts((prev) => ({ ...prev, [level.id]: raw }))
                                      const parsed = raw
                                        .split(',')
                                        .map((item) => item.trim())
                                        .filter((item) => item.length > 0)
                                      updateLevel(index, { customList: parsed })
                                    }}
                                  />
                                </>
                              )}
                            </>
                          ) : (
                            <div className="cs-color-row">
                              <span
                                className="cs-color-swatch"
                                style={{ backgroundColor: level.color || 'transparent' }}
                              />
                              {availableColors.length > 0 ? (
                                <select
                                  aria-label={`Level ${index + 1} color`}
                                  value={level.color ?? availableColors[0] ?? ''}
                                  onChange={(e) => updateLevel(index, { color: e.target.value })}
                                >
                                  {availableColors.map((hex) => (
                                    <option key={hex} value={hex}>
                                      {hex}
                                    </option>
                                  ))}
                                </select>
                              ) : (
                                <input
                                  type="color"
                                  aria-label={`Level ${index + 1} color`}
                                  value={level.color || '#ffff00'}
                                  onChange={(e) => updateLevel(index, { color: e.target.value })}
                                />
                              )}
                              <select
                                aria-label={`Level ${index + 1} color position`}
                                value={level.order === 'onBottom' ? 'onBottom' : 'onTop'}
                                onChange={(e) =>
                                  updateLevel(index, { order: e.target.value as CustomSortOrder })
                                }
                              >
                                <option value="onTop">On Top</option>
                                <option value="onBottom">On Bottom</option>
                              </select>
                            </div>
                          )}
                        </div>
                      </td>
                    </tr>
                  )
                })}
              </tbody>
            </table>
          </div>
        </section>
        <footer className="dialog-actions">
          <button type="button" className="secondary" onClick={onClose}>
            {t('dlgCancel')}
          </button>
          <button type="button" className="primary-action" onClick={handleSubmit}>
            {t('dlgOk')}
          </button>
        </footer>
      </div>
    </div>
  )
}
