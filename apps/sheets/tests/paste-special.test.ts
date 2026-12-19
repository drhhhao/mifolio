/** @vitest-environment jsdom */
import { CellValueType, type IStyleData } from '@univerjs/core'
import { ISheetClipboardService } from '@univerjs/sheets-ui'
import { describe, expect, it, vi } from 'vitest'
import {
  applyOperation,
  buildPasteGrid,
  installPastePopupShortcuts,
  isBlankSourceCell,
  linkFormula,
  needsOwnLayer,
  parseClipboardText,
  pasteSpecialAvailability,
  relocateFormulaA1,
  textCell,
  transformCell,
  transposeGrid,
  type PasteSpecialOptions,
  type SourceCell,
  type SourceGridCell,
} from '../src/renderer/paste-special'
import type { UniverRuntime } from '../src/renderer/univer-state'

const num = (v: number) => ({ v, t: CellValueType.NUMBER })
const str = (v: string) => ({ v, t: CellValueType.STRING })
const base: PasteSpecialOptions = {
  type: 'all',
  operation: 'none',
  skipBlanks: false,
  transpose: false,
  link: false,
}
const noRelocate = (f: string) => f

describe('transposeGrid', () => {
  it('swaps rows and columns, padding ragged rows', () => {
    expect(
      transposeGrid([
        [1, 2, 3],
        [4, 5],
      ]),
    ).toEqual([
      [1, 4],
      [2, 5],
      [3, undefined],
    ])
    expect(transposeGrid([])).toEqual([])
  })
})

describe('applyOperation', () => {
  it('combines numbers and treats a blank target as 0', () => {
    expect(applyOperation(num(10), num(4), 'add')?.v).toBe(14)
    expect(applyOperation(num(10), num(4), 'subtract')?.v).toBe(6)
    expect(applyOperation(num(10), num(4), 'multiply')?.v).toBe(40)
    expect(applyOperation(num(10), num(4), 'divide')?.v).toBe(2.5)
    expect(applyOperation(null, num(4), 'add')?.v).toBe(4)
    expect(applyOperation(null, num(4), 'subtract')?.v).toBe(-4)
  })
  it('leaves text or boolean operands and blank sources alone', () => {
    expect(applyOperation(str('x'), num(4), 'add')).toBeNull()
    expect(applyOperation(num(1), str('4'), 'add')).toBeNull()
    expect(applyOperation(num(1), { v: 1, t: CellValueType.BOOLEAN }, 'add')).toBeNull()
    expect(applyOperation(num(1), null, 'multiply')).toBeNull()
    expect(applyOperation(num(1), num(2), 'none')).toBeNull()
  })
  it('divides static numbers by zero into #DIV/0!', () => {
    const r = applyOperation(num(8), num(0), 'divide')
    expect(r).toEqual({ v: '#DIV/0!', t: CellValueType.STRING, f: null, si: null })
  })
  it('wraps target and/or source formulas into live formulas instead of stripping them', () => {
    expect(applyOperation({ v: 8, f: '=A1', t: CellValueType.NUMBER }, num(2), 'add')).toEqual({
      f: '=(A1)+2',
      si: null,
      v: null,
      p: null,
    })
    expect(
      applyOperation(
        { v: 8, f: '=A1+B1', t: CellValueType.NUMBER },
        { v: 3, f: '=C1*2' },
        'multiply',
      ),
    ).toEqual({
      f: '=(A1+B1)*(C1*2)',
      si: null,
      v: null,
      p: null,
    })
    expect(applyOperation(num(10), { v: 4, f: '=B2' }, 'subtract')).toEqual({
      f: '=10-(B2)',
      si: null,
      v: null,
      p: null,
    })
    expect(applyOperation(null, { v: 4, f: '=B2' }, 'subtract')).toEqual({
      f: '=0-(B2)',
      si: null,
      v: null,
      p: null,
    })
    expect(
      applyOperation({ v: 8, f: '=A1', t: CellValueType.NUMBER }, num(-5), 'subtract'),
    ).toEqual({
      f: '=(A1)-(-5)',
      si: null,
      v: null,
      p: null,
    })
    expect(applyOperation({ v: 8, f: '=A1', t: CellValueType.NUMBER }, num(0), 'divide')).toEqual({
      f: '=(A1)/0',
      si: null,
      v: null,
      p: null,
    })
  })
  it('relocates source formula before wrapping during Paste Special operation', () => {
    const cell = transformCell(
      {
        source: { v: 5, f: '=A1+1', t: CellValueType.NUMBER },
        target: { v: 10, f: '=SUM(C1:C5)', t: CellValueType.NUMBER },
        rowDelta: 2,
        columnDelta: 1,
      },
      { ...base, type: 'all', operation: 'add' },
      relocateFormulaA1,
    )
    expect(cell).toEqual({ f: '=(SUM(C1:C5))+(B3+1)', si: null, v: null, p: null })

    // Paste Values + Operation uses source's numeric value while preserving target's formula.
    const valuesAdd = transformCell(
      {
        source: { v: 5, f: '=A1+1', t: CellValueType.NUMBER },
        target: { v: 10, f: '=SUM(C1:C5)', t: CellValueType.NUMBER },
        rowDelta: 2,
        columnDelta: 1,
      },
      { ...base, type: 'values', operation: 'add' },
      relocateFormulaA1,
    )
    expect(valuesAdd).toEqual({ f: '=(SUM(C1:C5))+5', si: null, v: null, p: null })
  })
})

describe('relocateFormulaA1', () => {
  it('shifts relative refs, respects $ locks, skips strings and collapses out-of-bounds to #REF!', () => {
    expect(relocateFormulaA1('=A1+B1', 2, 1)).toBe('=B3+C3')
    expect(relocateFormulaA1('=SUM($A$1:B2)', 3, 2)).toBe('=SUM($A$1:D5)')
    expect(relocateFormulaA1("='Q1 Data'!$A1+B$1", 2, 3)).toBe("='Q1 Data'!$A3+E$1")
    expect(relocateFormulaA1('="A1"&A1', 1, 1)).toBe('="A1"&B2')
    expect(relocateFormulaA1('=LOG10(A1)', 1, 0)).toBe('=LOG10(A2)')
    expect(relocateFormulaA1('=A1+B2', -1, 0)).toBe('=#REF!+B1')
  })
})

describe('linkFormula', () => {
  it('omits the sheet on the same sheet and quotes names that need it', () => {
    expect(linkFormula(null, 0, 0)).toBe('=A1')
    expect(linkFormula('Data', 4, 27)).toBe('=Data!AB5')
    expect(linkFormula('Q1 data', 0, 1)).toBe("='Q1 data'!B1")
    expect(linkFormula("Bob's", 0, 0)).toBe("='Bob''s'!A1")
    expect(linkFormula('2024', 0, 0)).toBe("='2024'!A1")
  })
})

describe('transformCell', () => {
  const styledStyle: IStyleData = {
    bl: 1,
    n: { pattern: '0.00' },
    bd: { t: { s: 1, cl: { rgb: '#000000' } } },
  }
  const styled: NonNullable<SourceCell> = { v: 3, t: CellValueType.NUMBER, s: styledStyle }
  const input = (source: SourceGridCell['cell'], target?: ReturnType<typeof num>) => ({
    source,
    target,
    rowDelta: 1,
    columnDelta: 0,
  })
  it('splits the Excel paste types', () => {
    expect(transformCell(input(styled), { ...base, type: 'values' }, noRelocate)).toEqual({
      v: 3,
      t: CellValueType.NUMBER,
      f: null,
      si: null,
      p: null,
    })
    expect(transformCell(input(styled), { ...base, type: 'formats' }, noRelocate)).toEqual({
      s: styled.s,
    })
    expect(transformCell(input(styled), { ...base, type: 'values-numfmt' }, noRelocate)).toEqual({
      v: 3,
      t: CellValueType.NUMBER,
      f: null,
      si: null,
      p: null,
      s: { n: { pattern: '0.00' } },
    })
    const noBorders = transformCell(
      input(styled),
      { ...base, type: 'all-except-borders' },
      noRelocate,
    )
    expect(noBorders?.s).toEqual({ bl: 1, n: { pattern: '0.00' } })
    expect(transformCell(input(styled), { ...base, type: 'col-widths' }, noRelocate)).toBeNull()
  })
  it('relocates formulas by the paste offset for both plain and transposed pastes', () => {
    const relocate = (f: string, dr: number, dc: number) => `${f}@${dr},${dc}`
    expect(
      transformCell(input({ v: 5, f: '=A1' }), { ...base, type: 'formulas' }, relocate),
    ).toEqual({ f: '=A1@1,0', si: null, v: null, p: null })
    expect(transformCell(input(num(5)), { ...base, type: 'formulas' }, relocate)).toMatchObject({
      v: 5,
      f: null,
    })
    expect(
      transformCell(
        input({ v: 5, f: '=A1' }),
        { ...base, type: 'formulas', transpose: true },
        relocate,
      ),
    ).toEqual({ f: '=A1@1,0', si: null, v: null, p: null })
    expect(
      transformCell(
        input({ v: 5, f: '=A1' }),
        { ...base, type: 'values', transpose: true },
        relocate,
      ),
    ).toMatchObject({ v: 5, f: null })
  })
  it('skips blanks and applies the operation on value pastes only', () => {
    expect(transformCell(input(null), { ...base, skipBlanks: true }, noRelocate)).toBeNull()
    expect(transformCell(input(null), base, noRelocate)).toMatchObject({ v: null })
    expect(
      transformCell(
        input(num(2), num(5)),
        { ...base, type: 'values', operation: 'multiply' },
        noRelocate,
      ),
    ).toMatchObject({ v: 10 })
    expect(
      transformCell(input(styled, num(5)), { ...base, type: 'all', operation: 'add' }, noRelocate),
    ).toEqual({ v: 8, t: CellValueType.NUMBER, f: null, si: null, s: styled.s })
    expect(
      transformCell(
        input(num(2), num(5)),
        { ...base, type: 'formats', operation: 'add' },
        noRelocate,
      ),
    ).toBeNull()
  })
})

describe('buildPasteGrid', () => {
  const cell = (v: number | null, row: number, column: number): SourceGridCell => ({
    cell: v === null ? null : num(v),
    row,
    column,
  })
  const source = [
    [cell(1, 0, 0), cell(2, 0, 1), cell(3, 0, 2)],
    [cell(4, 1, 0), cell(null, 1, 1), cell(6, 1, 2)],
  ]
  const target = (rows: number, columns: number) => ({
    startRow: 10,
    startColumn: 5,
    rows,
    columns,
    cellAt: () => num(100),
  })
  const values = (grid: ReturnType<typeof buildPasteGrid>) =>
    grid.cells.map((line) => line.map((c) => (c ? (c.f ?? c.v) : null)))

  it('transposes before writing', () => {
    const grid = buildPasteGrid(
      source,
      { ...base, transpose: true },
      target(1, 1),
      noRelocate,
      null,
    )
    expect([grid.rows, grid.columns]).toEqual([3, 2])
    expect(values(grid)).toEqual([
      [1, 4],
      [2, null],
      [3, 6],
    ])
  })
  it('tiles when the selection is an exact multiple and honours skip blanks', () => {
    const grid = buildPasteGrid(
      source,
      { ...base, skipBlanks: true, operation: 'add' },
      target(4, 3),
      noRelocate,
      null,
    )
    expect([grid.rows, grid.columns]).toEqual([4, 3])
    expect(values(grid)).toEqual([
      [101, 102, 103],
      [104, null, 106],
      [101, 102, 103],
      [104, null, 106],
    ])
  })
  it('ignores a selection that is not a multiple', () => {
    const grid = buildPasteGrid(source, base, target(3, 2), noRelocate, null)
    expect([grid.rows, grid.columns]).toEqual([2, 3])
  })
  it('writes link formulas to the source cells, never transposed', () => {
    const grid = buildPasteGrid(
      source,
      { ...base, link: true, transpose: true },
      target(1, 1),
      noRelocate,
      'Data',
    )
    expect(values(grid)).toEqual([
      ['=Data!A1', '=Data!B1', '=Data!C1'],
      ['=Data!A2', '=Data!B2', '=Data!C2'],
    ])
    const same = buildPasteGrid(source, { ...base, link: true }, target(1, 1), noRelocate, null)
    expect(values(same)[0]![0]).toBe('=A1')
  })
  it('hands the formula relocator the offset from source to target', () => {
    const seen: [number, number][] = []
    const relocate = (f: string, dr: number, dc: number) => {
      seen.push([dr, dc])
      return f
    }
    buildPasteGrid(
      [[{ cell: { v: 1, f: '=B2' }, row: 2, column: 3 }]],
      { ...base, type: 'formulas' },
      target(1, 1),
      relocate,
      null,
    )
    expect(seen).toEqual([[8, 2]])
  })
  it('relocates relative A1 references accurately when transposing formulas', () => {
    // 1x2 source row at (0,0) and (0,1) transposed to (3,2) -> (3,2) and (4,2).
    const formulaSource: SourceGridCell[][] = [
      [
        { cell: { v: 3, f: '=A1+B1' }, row: 0, column: 0 },
        { cell: { v: 5, f: '=B1+$C$1' }, row: 0, column: 1 },
      ],
    ]
    const grid = buildPasteGrid(
      formulaSource,
      { ...base, type: 'all', transpose: true },
      { startRow: 3, startColumn: 2, rows: 1, columns: 1, cellAt: () => null },
      relocateFormulaA1,
      null,
    )
    expect([grid.rows, grid.columns]).toEqual([2, 1])
    // (0,0) -> (3,2): dr=+3, dc=+2 => A1->C4, B1->D4
    expect(grid.cells[0]![0]?.f).toBe('=C4+D4')
    // (0,1) -> (4,2): dr=+4, dc=+1 => B1->C5, $C$1 unchanged
    expect(grid.cells[1]![0]?.f).toBe('=C5+$C$1')
  })
})

describe('installPastePopupShortcuts', () => {
  function makeRuntime(menuVisible: () => boolean) {
    const executed: Array<{ id: string; params?: unknown }> = []
    const setShowMenu = vi.fn()
    const clipboardService = {
      getPasteMenuVisible: menuVisible,
      setShowMenu,
      showMenu$: { subscribe: () => ({ unsubscribe: () => {} }) },
    }
    const runtime = {
      univer: {
        __getInjector: () => ({
          get: (token: unknown) => (token === ISheetClipboardService ? clipboardService : null),
        }),
      },
      univerAPI: {
        executeCommand: vi.fn(async (id: string, params?: unknown) => {
          executed.push({ id, params })
          return true
        }),
      },
    } as unknown as UniverRuntime
    return { runtime, executed, setShowMenu }
  }

  it('focuses/opens the floating popup on Ctrl tap and runs V/F/R/W/T immediately', async () => {
    let visible = true
    const { runtime, executed } = makeRuntime(() => visible)
    const onTranspose = vi.fn(async () => {})
    const root = document.createElement('div')
    const trigger = document.createElement('button')
    const icon = document.createElement('span')
    icon.className = 'univerjs-icon-paste-special-double-icon'
    trigger.append(icon)
    const clicked = vi.fn()
    trigger.addEventListener('click', clicked)
    root.append(trigger)
    document.body.append(root)

    const dispose = installPastePopupShortcuts(runtime, {
      eventTarget: window,
      root,
      onTranspose,
    })

    const tapCtrl = () => {
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Control', bubbles: true }))
      window.dispatchEvent(new KeyboardEvent('keyup', { key: 'Control', bubbles: true }))
    }

    // Pressing V without tapping Ctrl does not intercept.
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'v', bubbles: true }))
    expect(executed).toHaveLength(0)

    // Ctrl+C combo does not arm the popup.
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Control', bubbles: true }))
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'c', ctrlKey: true, bubbles: true }))
    window.dispatchEvent(new KeyboardEvent('keyup', { key: 'Control', bubbles: true }))
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'v', bubbles: true }))
    expect(executed).toHaveLength(0)

    // Tapping Ctrl alone focuses/clicks the popup trigger and arms V/F/R/W/T.
    for (const [key, expectedType] of [
      ['v', 'SPECIAL_PASTE_VALUE'],
      ['f', 'SPECIAL_PASTE_FORMULA'],
      ['r', 'SPECIAL_PASTE_FORMAT'],
      ['w', 'SPECIAL_PASTE_COL_WIDTH'],
    ] as const) {
      tapCtrl()
      window.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true }))
      expect(executed.at(-1)).toEqual({
        id: 'sheet.command.optional-paste',
        params: { type: expectedType },
      })
    }
    expect(clicked).toHaveBeenCalled()

    // T runs Transpose.
    tapCtrl()
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 't', bubbles: true }))
    await Promise.resolve()
    expect(onTranspose).toHaveBeenCalledTimes(1)

    // Hidden popup does not trigger shortcuts.
    visible = false
    root.remove()
    tapCtrl()
    window.dispatchEvent(new KeyboardEvent('keydown', { key: 'v', bubbles: true }))
    expect(executed).toHaveLength(4)

    dispose()
  })
})

describe('clipboard text source', () => {
  it('parses TSV with quoted fields and types the cells', () => {
    expect(parseClipboardText('a\tb\r\n"x\ty"\t"say ""hi"""\n')).toEqual([
      ['a', 'b'],
      ['x\ty', 'say "hi"'],
    ])
    expect(textCell('12.5')).toEqual({ v: 12.5, t: CellValueType.NUMBER })
    expect(textCell('TRUE')).toEqual({ v: 1, t: CellValueType.BOOLEAN })
    expect(textCell('abc')).toEqual({ v: 'abc', t: CellValueType.STRING })
    expect(textCell('')).toBeNull()
    expect(isBlankSourceCell(textCell(''))).toBe(true)
  })
})

describe('availability and routing', () => {
  it('delegates plain variants to Univer and keeps the switches for our layer', () => {
    expect(needsOwnLayer(base)).toBe(false)
    expect(needsOwnLayer({ ...base, type: 'values' })).toBe(false)
    expect(needsOwnLayer({ ...base, type: 'values-numfmt' })).toBe(true)
    expect(needsOwnLayer({ ...base, transpose: true })).toBe(true)
    expect(needsOwnLayer({ ...base, operation: 'add' })).toBe(true)
    expect(needsOwnLayer({ ...base, link: true })).toBe(true)
    expect(needsOwnLayer({ ...base, type: 'col-widths', transpose: true, operation: 'add' })).toBe(
      false,
    )
  })
  it('narrows the dialog for cut, outside text and empty clipboards', () => {
    const internal = {
      kind: 'internal' as const,
      unitId: 'u',
      subUnitId: 's',
      rows: [0],
      cols: [0],
    }
    const copy = pasteSpecialAvailability({ ...internal, cut: false })
    expect(copy.types.has('formulas-numfmt')).toBe(true)
    expect(copy.types.has('comments')).toBe(false)
    expect(copy.link).toBe(true)
    const cut = pasteSpecialAvailability({ ...internal, cut: true })
    expect([...cut.types]).toEqual(['all'])
    expect(cut.transpose).toBe(false)
    const text = pasteSpecialAvailability({ kind: 'text', rows: [['1']] })
    expect([...text.types].sort()).toEqual(['all', 'values'])
    expect(text.transpose).toBe(true)
    expect(text.operation).toBe(false)
    expect(pasteSpecialAvailability({ kind: 'none' }).types.size).toBe(0)
  })
})
