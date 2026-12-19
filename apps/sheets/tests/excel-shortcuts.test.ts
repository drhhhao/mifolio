/**
 * Excel-standard shortcuts Univer doesn't ship: worksheet-tab switching,
 * Ctrl+Home/End, Home, whole row/column selection.
 */
import { describe, expect, it, vi } from 'vitest'
import { Direction, ICommandService, Styles, Worksheet } from '@univerjs/core'
import type { IAccessor, IWorksheetData } from '@univerjs/core'
import { IShortcutService, KeyCode, MetaKeys, PasteCommand } from '@univerjs/ui'
import {
  EditingRenderController,
  IEditorBridgeService,
  IMarkSelectionService,
  ISheetClipboardService,
  MoveSelectionCommand,
  MoveSelectionEnterAndTabCommand,
  SetCellEditVisibleOperation,
} from '@univerjs/sheets-ui'
import { IRenderManagerService } from '@univerjs/engine-render'
import {
  SHIFT_ENTER_KEYCODE,
  SHIFT_TAB_KEYCODE,
  _shortcutInternals,
  clearClipboardMarchingAnts,
  currentRegion,
  extendedRange,
  farCorner,
  hasActiveClipboardMarchingAnts,
  registerExcelShortcuts,
  reverseMoveForEditCommitKeycode,
} from '../src/renderer/excel-shortcuts'

const { unfrozenOrigin, KEY_PAGE_UP, KEY_PAGE_DOWN, KEY_END, KEY_HOME } = _shortcutInternals

function makeSheet(freeze?: IWorksheetData['freeze']): Worksheet {
  const snapshot: Partial<IWorksheetData> = {
    id: 's1',
    name: 'Test',
    rowCount: 100,
    columnCount: 26,
    cellData: {},
    mergeData: [],
    ...(freeze ? { freeze } : {}),
  }
  return new Worksheet('unit', snapshot as IWorksheetData, new Styles())
}

describe('browser keycodes missing from Univer KeyCode enum', () => {
  it('uses the standard values the shortcut dispatcher matches on', () => {
    expect([KEY_PAGE_UP, KEY_PAGE_DOWN, KEY_END, KEY_HOME]).toEqual([33, 34, 35, 36])
  })
})

describe('unfrozenOrigin (Ctrl+Home target)', () => {
  it('is A1 without frozen panes', () => {
    expect(unfrozenOrigin(makeSheet())).toEqual({ row: 0, column: 0 })
  })

  it('is the first cell below/right of the freeze', () => {
    expect(
      unfrozenOrigin(makeSheet({ xSplit: 1, ySplit: 2, startRow: 2, startColumn: 1 })),
    ).toEqual({ row: 2, column: 1 })
  })

  it('ignores a freeze on one axis only for the other axis', () => {
    expect(
      unfrozenOrigin(makeSheet({ xSplit: 0, ySplit: 3, startRow: 3, startColumn: -1 })),
    ).toEqual({ row: 3, column: 0 })
  })
})

describe('unfrozenOrigin skips hidden lines', () => {
  it('lands on the first visible column when column A is hidden', () => {
    const snapshot: Partial<IWorksheetData> = {
      id: 's1',
      name: 'Test',
      rowCount: 100,
      columnCount: 26,
      cellData: {},
      mergeData: [],
      columnData: { 0: { hd: 1 } },
    }
    const sheet = new Worksheet('unit', snapshot as IWorksheetData, new Styles())
    expect(unfrozenOrigin(sheet)).toEqual({ row: 0, column: 1 })
  })

  it('lands below hidden top rows', () => {
    const snapshot: Partial<IWorksheetData> = {
      id: 's1',
      name: 'Test',
      rowCount: 100,
      columnCount: 26,
      cellData: {},
      mergeData: [],
      rowData: { 0: { hd: 1 }, 1: { hd: 1 } },
    }
    const sheet = new Worksheet('unit', snapshot as IWorksheetData, new Styles())
    expect(unfrozenOrigin(sheet)).toEqual({ row: 2, column: 0 })
  })
})

describe('extendedRange (Shift+Home / Ctrl+Shift+Home / Ctrl+Shift+End)', () => {
  const range = { startRow: 2, endRow: 4, startColumn: 3, endColumn: 5 }

  it('moves the corner opposite the anchor and keeps the other axis', () => {
    expect(extendedRange(range, { row: 2, column: 3 }, { row: null, column: 0 })).toEqual({
      startRow: 2,
      endRow: 4,
      startColumn: 0,
      endColumn: 3,
    })
  })

  it('keeps the whole span of an untouched axis when the anchor sits inside it', () => {
    // Ctrl+Shift+* leaves the active cell mid-block; Shift+Home must not drop rows
    expect(extendedRange(range, { row: 3, column: 4 }, { row: null, column: 0 })).toEqual({
      startRow: 2,
      endRow: 4,
      startColumn: 0,
      endColumn: 4,
    })
  })

  it('collapses past the anchor when the target lies on its far side', () => {
    expect(extendedRange(range, { row: 4, column: 5 }, { row: 0, column: 0 })).toEqual({
      startRow: 0,
      endRow: 4,
      startColumn: 0,
      endColumn: 5,
    })
    expect(extendedRange(range, { row: 2, column: 3 }, { row: 9, column: 9 })).toEqual({
      startRow: 2,
      endRow: 9,
      startColumn: 3,
      endColumn: 9,
    })
  })
})

describe('farCorner (cell revealed after extending)', () => {
  const range = { startRow: 0, endRow: 9, startColumn: 0, endColumn: 4 }
  const both = { row: 0, column: 0 }
  it('is the corner diagonally away from the anchor', () => {
    expect(farCorner(range, { row: 0, column: 0 }, both)).toEqual({ row: 9, column: 4 })
    expect(farCorner(range, { row: 9, column: 4 }, both)).toEqual({ row: 0, column: 0 })
    expect(farCorner(range, { row: 9, column: 0 }, both)).toEqual({ row: 0, column: 4 })
  })
  it('stays on the anchor row when only the column moved (Shift+Home)', () => {
    expect(farCorner(range, { row: 5, column: 4 }, { row: null, column: 0 })).toEqual({
      row: 5,
      column: 0,
    })
  })
})

describe('currentRegion (Ctrl+Shift+*)', () => {
  const filled = new Set(['1,1', '1,2', '2,1', '2,2', '3,2', '6,6'])
  const hasValue = (row: number, column: number): boolean => filled.has(`${row},${column}`)

  it('grows to the block bordered by empty rows and columns', () => {
    expect(
      currentRegion({ startRow: 2, endRow: 2, startColumn: 2, endColumn: 2 }, hasValue, 100, 26),
    ).toEqual({ startRow: 1, endRow: 3, startColumn: 1, endColumn: 2 })
  })

  it('stays on an isolated empty cell', () => {
    expect(
      currentRegion(
        { startRow: 10, endRow: 10, startColumn: 10, endColumn: 10 },
        hasValue,
        100,
        26,
      ),
    ).toEqual({ startRow: 10, endRow: 10, startColumn: 10, endColumn: 10 })
  })

  it('stops at the sheet edges', () => {
    const corner = (row: number, column: number): boolean => row <= 1 && column <= 1
    expect(
      currentRegion({ startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 }, corner, 2, 2),
    ).toEqual({ startRow: 0, endRow: 1, startColumn: 0, endColumn: 1 })
  })
})

describe('Enter single-paste with marching ants & reverse edit commit (P0-11)', () => {
  it('detects active Copy/Cut marching ants and ignores unrelated marks (e.g. Format Painter)', () => {
    const shapes = new Map<string, unknown>([['fp-1', {}]])
    const clipboard: { _copyMarkId: string | null; removeMarkSelection: () => void } = {
      _copyMarkId: null,
      removeMarkSelection: vi.fn(() => {
        if (clipboard._copyMarkId) shapes.delete(clipboard._copyMarkId)
        clipboard._copyMarkId = null
      }),
    }
    const marks = {
      getShapeMap: () => shapes,
      removeShape: vi.fn((id: string) => shapes.delete(id)),
    }
    const accessor = {
      get: (token: unknown) => {
        if (token === ISheetClipboardService) return clipboard
        if (token === IMarkSelectionService) return marks
        return undefined
      },
      has: () => true,
    } as unknown as IAccessor

    expect(hasActiveClipboardMarchingAnts(accessor)).toBe(false)

    clipboard._copyMarkId = 'copy-1'
    shapes.set('copy-1', {})
    expect(hasActiveClipboardMarchingAnts(accessor)).toBe(true)

    clearClipboardMarchingAnts(accessor)
    expect(hasActiveClipboardMarchingAnts(accessor)).toBe(false)
    expect(shapes.has('fp-1')).toBe(true)
  })

  it('maps Shift+Enter to UP and Shift+Tab to LEFT on edit commit', () => {
    expect(reverseMoveForEditCommitKeycode(SHIFT_ENTER_KEYCODE)).toEqual({
      direction: Direction.UP,
      keycode: KeyCode.ENTER,
    })
    expect(reverseMoveForEditCommitKeycode(SHIFT_TAB_KEYCODE)).toEqual({
      direction: Direction.LEFT,
      keycode: KeyCode.TAB,
    })
    expect(reverseMoveForEditCommitKeycode(KeyCode.ENTER)).toBeNull()
    expect(reverseMoveForEditCommitKeycode(KeyCode.ESC)).toBeNull()
  })

  it('executes Paste & clears ants on Enter when ants are active, and moves down otherwise', async () => {
    const commands = new Map<string, (accessor: IAccessor, params?: unknown) => unknown>()
    const shortcuts: Array<{ id: string; binding: number; priority?: number }> = []
    const executed: Array<{ id: string; params: unknown }> = []
    const shapes = new Map<string, unknown>()
    const clipboard: { _copyMarkId: string | null; removeMarkSelection: () => void } = {
      _copyMarkId: null,
      removeMarkSelection: vi.fn(() => {
        if (clipboard._copyMarkId) shapes.delete(clipboard._copyMarkId)
        clipboard._copyMarkId = null
      }),
    }
    const marks = {
      getShapeMap: () => shapes,
      removeShape: vi.fn((id: string) => shapes.delete(id)),
    }
    const origMoveSelection = vi.fn()
    const editingController = {
      _moveSelection: origMoveSelection,
      _univerInstanceService: { getCurrentUnitOfType: () => ({ getUnitId: () => 'u1' }) },
      _commandService: {
        executeCommand: vi.fn((id: string, params?: unknown) => {
          executed.push({ id, params })
          return true
        }),
      },
    }
    const bridge = {
      isVisible: () => ({ visible: true }),
      isForceKeepVisible: () => true,
      disableForceKeepVisible: vi.fn(),
      getEditLocation: () => ({ unitId: 'u1' }),
    }
    const commandService = {
      registerCommand: (cmd: { id: string; handler: (a: IAccessor, p?: unknown) => unknown }) => {
        commands.set(cmd.id, cmd.handler)
      },
      executeCommand: vi.fn(async (id: string, params?: unknown) => {
        executed.push({ id, params })
        return true
      }),
      syncExecuteCommand: vi.fn((id: string, params?: unknown) => {
        executed.push({ id, params })
        return true
      }),
    }
    const shortcutService = {
      registerShortcut: (item: { id: string; binding: number; priority?: number }) => {
        shortcuts.push(item)
      },
    }
    const injector = {
      get: (token: unknown) => {
        if (token === ICommandService) return commandService
        if (token === IShortcutService) return shortcutService
        if (token === ISheetClipboardService) return clipboard
        if (token === IMarkSelectionService) return marks
        if (token === EditingRenderController) return editingController
        if (token === IEditorBridgeService) return bridge
        return undefined
      },
      has: () => true,
    } as unknown as IAccessor

    const runtime = {
      univer: { __getInjector: () => injector },
    } as unknown as Parameters<typeof registerExcelShortcuts>[0]

    registerExcelShortcuts(runtime)

    // Enter without marching ants -> normal MoveSelectionEnterAndTabCommand DOWN
    const enterHandler = commands.get(_shortcutInternals.ENTER_PASTE_OR_MOVE_ID)!
    await enterHandler(injector)
    expect(executed.at(-1)).toEqual({
      id: MoveSelectionEnterAndTabCommand.id,
      params: { direction: Direction.DOWN, keycode: KeyCode.ENTER },
    })

    // Enter with marching ants -> PasteCommand with {} (required by Univer's
    // permission interceptor) + clear marching ants
    clipboard._copyMarkId = 'copy-42'
    shapes.set('copy-42', {})
    await enterHandler(injector)
    expect(commandService.executeCommand).toHaveBeenLastCalledWith(PasteCommand.id, {})
    expect(executed.at(-1)).toEqual({ id: PasteCommand.id, params: {} })
    expect(hasActiveClipboardMarchingAnts(injector)).toBe(false)

    // Shift+Enter while editing -> disables forceKeepVisible & emits SetCellEditVisibleOperation
    const reverseHandler = commands.get(_shortcutInternals.COMMIT_EDIT_REVERSE_ID)!
    reverseHandler(injector, { keycode: SHIFT_ENTER_KEYCODE })
    expect(bridge.disableForceKeepVisible).toHaveBeenCalled()
    expect(executed.at(-1)?.id).toBe(SetCellEditVisibleOperation.id)
    expect((executed.at(-1)?.params as { keycode: number }).keycode).toBe(SHIFT_ENTER_KEYCODE)

    // Patched _moveSelection handles SHIFT_ENTER_KEYCODE and SHIFT_TAB_KEYCODE
    editingController._moveSelection(SHIFT_ENTER_KEYCODE, 'u1', 's1')
    expect(executed.at(-1)).toEqual({
      id: MoveSelectionCommand.id,
      params: { direction: Direction.UP },
    })
    editingController._moveSelection(SHIFT_TAB_KEYCODE, 'u1', 's1')
    expect(executed.at(-1)).toEqual({
      id: MoveSelectionCommand.id,
      params: { direction: Direction.LEFT },
    })
    editingController._moveSelection(KeyCode.ENTER, 'u1', 's1')
    expect(origMoveSelection).toHaveBeenCalledWith(KeyCode.ENTER, 'u1', 's1')

    // Alt+= AutoSum shortcut registered at priority 100
    const autoSumBinding = shortcuts.find((s) => s.id === _shortcutInternals.AUTOSUM_SHORTCUT_ID)
    expect(autoSumBinding?.binding).toBe(KeyCode.EQUAL | MetaKeys.ALT)
    expect(autoSumBinding?.priority).toBe(100)
  })

  it('lazily patches EditingRenderController._moveSelection when unavailable at install time', () => {
    const commands = new Map<string, (accessor: IAccessor, params?: unknown) => unknown>()
    const executed: Array<{ id: string; params: unknown }> = []
    let editingControllerReady = false
    const origMoveSelection = vi.fn()
    const editingController = {
      _moveSelection: origMoveSelection,
      _univerInstanceService: { getCurrentUnitOfType: () => ({ getUnitId: () => 'u1' }) },
      _commandService: {
        executeCommand: vi.fn((id: string, params?: unknown) => {
          executed.push({ id, params })
          return true
        }),
      },
    }
    const bridge = {
      isVisible: () => ({ visible: true }),
      isForceKeepVisible: () => false,
      disableForceKeepVisible: vi.fn(),
      getEditLocation: () => ({ unitId: 'u1' }),
    }
    const commandService = {
      registerCommand: (cmd: { id: string; handler: (a: IAccessor, p?: unknown) => unknown }) => {
        commands.set(cmd.id, cmd.handler)
      },
      executeCommand: vi.fn(async (id: string, params?: unknown) => {
        executed.push({ id, params })
        return true
      }),
      syncExecuteCommand: vi.fn((id: string, params?: unknown) => {
        executed.push({ id, params })
        // Simulate Univer's EditingRenderController._handleEditorInvisible calling
        // _moveSelection on the live controller when SetCellEditVisibleOperation runs.
        if (id === SetCellEditVisibleOperation.id && editingControllerReady) {
          editingController._moveSelection((params as { keycode?: number })?.keycode, 'u1', 's1')
        }
        return true
      }),
    }
    const renderManagerService = {
      getRenderById: (id: string) =>
        editingControllerReady && id === 'u1'
          ? {
              with: (token: unknown) =>
                token === EditingRenderController ? editingController : undefined,
            }
          : null,
    }
    const shortcutService = { registerShortcut: vi.fn() }
    const injector = {
      get: (token: unknown) => {
        if (token === ICommandService) return commandService
        if (token === IShortcutService) return shortcutService
        if (token === IEditorBridgeService) return bridge
        if (token === IRenderManagerService) return renderManagerService
        if (token === EditingRenderController) {
          throw new Error('EditingRenderController lives on the render unit, not root injector')
        }
        return undefined
      },
      has: () => true,
    } as unknown as IAccessor

    const runtime = {
      univer: { __getInjector: () => injector },
    } as unknown as Parameters<typeof registerExcelShortcuts>[0]

    // Install while EditingRenderController is still unavailable (LifecycleStages.Ready)
    expect(() => registerExcelShortcuts(runtime)).not.toThrow()
    expect(editingController._moveSelection).toBe(origMoveSelection)

    // After LifecycleStages.Rendered, EditingRenderController becomes available on the render unit
    editingControllerReady = true
    const reverseHandler = commands.get(_shortcutInternals.COMMIT_EDIT_REVERSE_ID)!

    // First Shift+Enter lazily patches _moveSelection before SetCellEditVisibleOperation runs
    // and moves UP via MoveSelectionCommand on a single cell (avoiding Univer's selections[-1] bug)
    reverseHandler(injector, { keycode: SHIFT_ENTER_KEYCODE })
    expect(editingController._moveSelection).not.toBe(origMoveSelection)
    expect(executed.at(-1)).toEqual({
      id: MoveSelectionCommand.id,
      params: { direction: Direction.UP },
    })

    // Second call (Shift+Tab) reuses the same single wrapper idempotently
    const patchedFn = editingController._moveSelection
    reverseHandler(injector, { keycode: SHIFT_TAB_KEYCODE })
    expect(editingController._moveSelection).toBe(patchedFn)
    expect(executed.at(-1)).toEqual({
      id: MoveSelectionCommand.id,
      params: { direction: Direction.LEFT },
    })

    // Inside a multi-cell range (not top-left), delegates to MoveSelectionEnterAndTabCommand
    ;(
      editingController as unknown as {
        _workbookSelections?: {
          getCurrentSelections: () => Array<{ range: unknown; primary: unknown }>
        }
      }
    )._workbookSelections = {
      getCurrentSelections: () => [
        {
          range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 2 },
          primary: { startRow: 1, endRow: 1, startColumn: 1, endColumn: 1 },
        },
      ],
    }
    reverseHandler(injector, { keycode: SHIFT_ENTER_KEYCODE })
    expect(executed.at(-1)).toEqual({
      id: MoveSelectionEnterAndTabCommand.id,
      params: { keycode: KeyCode.ENTER, direction: Direction.UP },
    })

    // Regular Enter still delegates once to the original _moveSelection
    editingController._moveSelection(KeyCode.ENTER, 'u1', 's1')
    expect(origMoveSelection).toHaveBeenCalledTimes(1)
    expect(origMoveSelection).toHaveBeenCalledWith(KeyCode.ENTER, 'u1', 's1')
  })
})
