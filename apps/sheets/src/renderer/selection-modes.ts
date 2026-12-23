/**
 * Excel F8 (Extend Selection) and Shift+F8 (Add or Remove Selection) modes
 * (I-M12, I-M13):
 *
 * - F8 toggles Extend Selection mode: arrow keys / Home / End / Ctrl+Arrow
 *   extend the selection from the active anchor without holding Shift, and
 *   clicking a cell extends from the anchor to the clicked cell.
 * - Shift+F8 toggles Add to Selection mode: clicking/selecting cells adds
 *   disjoint ranges instead of replacing the existing selection list, and
 *   arrow keys move the latest selection while keeping prior ranges intact.
 * - Escape (or entering cell edit mode) exits either mode cleanly.
 */
import {
  CommandType,
  Direction,
  ICommandService,
  IUniverInstanceService,
  RANGE_TYPE,
  Rectangle,
  type ICommand,
  type IRange,
} from '@univerjs/core'
import { IShortcutService, KeyCode, MetaKeys, type IShortcutItem } from '@univerjs/ui'
import {
  ScrollToCellOperation,
  SelectionMoveType,
  SetSelectionsOperation,
  SheetsSelectionsService,
  alignToMergedCellsBorders,
  getSheetCommandTarget,
  type ISelectionWithStyle,
} from '@univerjs/sheets'
import {
  ExpandSelectionCommand,
  IEditorBridgeService,
  whenSheetEditorFocused,
} from '@univerjs/sheets-ui'

import { isGridKeyTarget } from './clear-selection-keyboard'
import { isModalOpen } from './global-shortcuts'
import { EXPAND_JUMP_COMMAND_ID } from './excel-jump-nav'
import type { UniverRuntime } from './univer-state'

export type SelectionExtensionMode = 'none' | 'extend' | 'add'

export interface SelectionModeKeyEvent {
  readonly code: string
  readonly key: string
  readonly ctrlKey: boolean
  readonly metaKey: boolean
  readonly altKey: boolean
  readonly shiftKey: boolean
  readonly isComposing?: boolean
  readonly defaultPrevented?: boolean
}

/** Pure state transition for F8, Shift+F8, and Escape. */
export function nextSelectionExtensionMode(
  current: SelectionExtensionMode,
  event: SelectionModeKeyEvent,
): { readonly next: SelectionExtensionMode; readonly consumed: boolean } {
  if (event.isComposing || event.defaultPrevented) {
    return { next: current, consumed: false }
  }
  if (event.code === 'F8' && !event.ctrlKey && !event.metaKey && !event.altKey) {
    if (event.shiftKey) {
      return { next: current === 'add' ? 'none' : 'add', consumed: true }
    }
    return { next: current === 'extend' ? 'none' : 'extend', consumed: true }
  }
  if (
    event.key === 'Escape' &&
    current !== 'none' &&
    !event.ctrlKey &&
    !event.metaKey &&
    !event.altKey &&
    !event.shiftKey
  ) {
    return { next: 'none', consumed: true }
  }
  return { next: current, consumed: false }
}

/**
 * Computes the union range when extending from `anchor` to `target` (F8 click).
 */
export function extendRangeFromAnchor(
  anchor: { readonly startRow: number; readonly endRow: number; readonly startColumn: number; readonly endColumn: number },
  target: IRange,
): IRange {
  return {
    startRow: Math.min(anchor.startRow, target.startRow),
    endRow: Math.max(anchor.endRow, target.endRow),
    startColumn: Math.min(anchor.startColumn, target.startColumn),
    endColumn: Math.max(anchor.endColumn, target.endColumn),
    rangeType: RANGE_TYPE.NORMAL,
  }
}

const F8_EXPAND_ARROW_COMMAND_ID = 'mifolio.command.f8-expand-arrow'
const F8_EXPAND_JUMP_COMMAND_ID = 'mifolio.command.f8-expand-jump'
const F8_EXPAND_HOME_COMMAND_ID = 'mifolio.command.f8-expand-home'
const F8_SHORTCUT_PRIORITY = 1000

/**
 * Installs Excel F8 / Shift+F8 selection extension modes on the active grid.
 */
export function installSelectionModes(
  runtime: UniverRuntime,
  onModeChange: (mode: SelectionExtensionMode) => void,
): { dispose(): void; getMode(): SelectionExtensionMode; reset(): void } {
  const injector = runtime.univer.__getInjector()
  const commandService = injector.get(ICommandService)
  const shortcutService = injector.get(IShortcutService)
  const instanceService = injector.get(IUniverInstanceService)
  const selectionsService = injector.get(SheetsSelectionsService)
  const bridge = injector.get(IEditorBridgeService)

  let mode: SelectionExtensionMode = 'none'
  let preservedSelections: ISelectionWithStyle[] = []
  let replayingSelection = false

  const runWithReplayGuard = async (work: () => Promise<unknown> | unknown): Promise<boolean> => {
    replayingSelection = true
    try {
      await work()
      return true
    } finally {
      replayingSelection = false
    }
  }

  const setMode = (next: SelectionExtensionMode): void => {
    if (next === mode) return
    mode = next
    if (mode === 'add') {
      preservedSelections = selectionsService.getCurrentSelections().map((sel) => ({
        ...sel,
        range: Rectangle.clone(sel.range),
        primary: sel.primary ? { ...sel.primary } : null,
      }))
    } else {
      preservedSelections = []
    }
    onModeChange(mode)
  }

  const visibleSub = bridge?.visible$.subscribe((param) => {
    if (param.visible && mode !== 'none') {
      setMode('none')
    }
  })

  // Keep Extend (click extends from anchor) and Add (click appends disjoint range)
  // consistent whenever SetSelectionsOperation runs from pointer clicks.
  const cmdSub = commandService.onCommandExecuted((command) => {
    if (replayingSelection || mode === 'none') return
    if (command?.id !== SetSelectionsOperation.id) return
    const params = command.params as
      | {
          unitId?: string
          subUnitId?: string
          selections?: ISelectionWithStyle[]
          type?: SelectionMoveType
        }
      | undefined
    if (!params?.selections?.length || !params.unitId || !params.subUnitId) return
    // Only augment single-range replacement moves (e.g., plain pointer clicks
    // or arrow moves in Add mode); skip internal drags while still moving.
    if (params.type !== SelectionMoveType.MOVE_END) return

    const target = getSheetCommandTarget(instanceService)
    if (!target) return
    const { worksheet } = target

    if (mode === 'add') {
      if (params.selections.length === 1 && preservedSelections.length > 0) {
        const newest = params.selections[0]!
        const alreadyPresent = preservedSelections.some((prev) =>
          Rectangle.equals(prev.range, newest.range),
        )
        if (!alreadyPresent) {
          const combined: ISelectionWithStyle[] = [
            ...preservedSelections.map((s) => ({ ...s, primary: null })),
            newest,
          ]
          preservedSelections = combined.map((s) => ({
            ...s,
            range: Rectangle.clone(s.range),
            primary: s.primary ? { ...s.primary } : null,
          }))
          replayingSelection = true
          try {
            commandService.syncExecuteCommand(SetSelectionsOperation.id, {
              unitId: params.unitId,
              subUnitId: params.subUnitId,
              selections: combined,
              type: SelectionMoveType.MOVE_END,
            })
          } finally {
            replayingSelection = false
          }
        }
      } else {
        preservedSelections = params.selections.map((s) => ({
          ...s,
          range: Rectangle.clone(s.range),
          primary: s.primary ? { ...s.primary } : null,
        }))
      }
    } else if (mode === 'extend') {
      // In Extend mode, track anchor so pointer clicks extend from it.
      if (preservedSelections.length === 0) {
        preservedSelections = params.selections.map((s) => ({
          ...s,
          range: Rectangle.clone(s.range),
          primary: s.primary ? { ...s.primary } : null,
        }))
      } else if (params.selections.length === 1) {
        const anchorSel = preservedSelections[preservedSelections.length - 1]
        const clicked = params.selections[0]!
        if (
          anchorSel?.primary &&
          clicked.primary &&
          (clicked.primary.actualRow !== anchorSel.primary.actualRow ||
            clicked.primary.actualColumn !== anchorSel.primary.actualColumn)
        ) {
          const union = alignToMergedCellsBorders(
            extendRangeFromAnchor(anchorSel.primary, clicked.range),
            worksheet,
            true,
          )
          replayingSelection = true
          try {
            commandService.syncExecuteCommand(SetSelectionsOperation.id, {
              unitId: params.unitId,
              subUnitId: params.subUnitId,
              selections: [{ range: union, primary: anchorSel.primary }],
              type: SelectionMoveType.MOVE_END,
            })
          } finally {
            replayingSelection = false
          }
        }
      }
    }
  })

  // Register high-priority Univer shortcuts for F8 Extend mode so arrow/Home
  // keys are intercepted BEFORE Univer's MoveSelectionCommand and
  // arrow-collapse-fix ever fire (avoiding double-firing and collapse).
  const registeredDisposables: Array<{ dispose(): void }> = []
  const f8ArrowCmd: ICommand<{ direction: Direction }> = {
    id: F8_EXPAND_ARROW_COMMAND_ID,
    type: CommandType.COMMAND,
    handler: async (_accessor, params) => {
      if (!params) return false
      return runWithReplayGuard(() =>
        commandService.executeCommand(ExpandSelectionCommand.id, { direction: params.direction }),
      )
    },
  }
  const f8JumpCmd: ICommand<{ direction: Direction }> = {
    id: F8_EXPAND_JUMP_COMMAND_ID,
    type: CommandType.COMMAND,
    handler: async (_accessor, params) => {
      if (!params) return false
      return runWithReplayGuard(() =>
        commandService.executeCommand(EXPAND_JUMP_COMMAND_ID, { direction: params.direction }),
      )
    },
  }
  const f8HomeCmd: ICommand<{ toOrigin: boolean }> = {
    id: F8_EXPAND_HOME_COMMAND_ID,
    type: CommandType.COMMAND,
    handler: async (_accessor, params) => {
      const target = getSheetCommandTarget(instanceService)
      const sel = selectionsService.getCurrentLastSelection()
      if (!target || !sel) return false
      const anchorRow = sel.primary?.actualRow ?? sel.range.startRow
      const anchorCol = sel.primary?.actualColumn ?? sel.range.startColumn
      const nextRange: IRange = params?.toOrigin
        ? {
            startRow: 0,
            endRow: Math.max(anchorRow, sel.range.endRow),
            startColumn: 0,
            endColumn: Math.max(anchorCol, sel.range.endColumn),
            rangeType: RANGE_TYPE.NORMAL,
          }
        : {
            startRow: sel.range.startRow,
            endRow: sel.range.endRow,
            startColumn: 0,
            endColumn: Math.max(anchorCol, sel.range.endColumn),
            rangeType: RANGE_TYPE.NORMAL,
          }
      return runWithReplayGuard(async () => {
        await commandService.executeCommand(SetSelectionsOperation.id, {
          unitId: target.unitId,
          subUnitId: target.subUnitId,
          selections: [{ range: nextRange, primary: sel.primary }],
          type: SelectionMoveType.MOVE_END,
        })
        await commandService.executeCommand(ScrollToCellOperation.id, {
          unitId: target.unitId,
          subUnitId: target.subUnitId,
          range: {
            startRow: nextRange.startRow,
            endRow: nextRange.startRow,
            startColumn: 0,
            endColumn: 0,
            rangeType: RANGE_TYPE.NORMAL,
          },
        })
      })
    },
  }
  registeredDisposables.push(
    commandService.registerCommand(f8ArrowCmd),
    commandService.registerCommand(f8JumpCmd),
    commandService.registerCommand(f8HomeCmd),
  )

  const whenExtendMode = (ctx: Parameters<typeof whenSheetEditorFocused>[0]) =>
    mode === 'extend' && !isModalOpen() && !bridge?.isVisible().visible && whenSheetEditorFocused(ctx)

  const f8Shortcuts: IShortcutItem[] = [
    {
      id: F8_EXPAND_ARROW_COMMAND_ID,
      binding: KeyCode.ARROW_UP,
      priority: F8_SHORTCUT_PRIORITY,
      preconditions: whenExtendMode,
      staticParameters: { direction: Direction.UP },
    },
    {
      id: F8_EXPAND_ARROW_COMMAND_ID,
      binding: KeyCode.ARROW_DOWN,
      priority: F8_SHORTCUT_PRIORITY,
      preconditions: whenExtendMode,
      staticParameters: { direction: Direction.DOWN },
    },
    {
      id: F8_EXPAND_ARROW_COMMAND_ID,
      binding: KeyCode.ARROW_LEFT,
      priority: F8_SHORTCUT_PRIORITY,
      preconditions: whenExtendMode,
      staticParameters: { direction: Direction.LEFT },
    },
    {
      id: F8_EXPAND_ARROW_COMMAND_ID,
      binding: KeyCode.ARROW_RIGHT,
      priority: F8_SHORTCUT_PRIORITY,
      preconditions: whenExtendMode,
      staticParameters: { direction: Direction.RIGHT },
    },
    {
      id: F8_EXPAND_JUMP_COMMAND_ID,
      binding: KeyCode.ARROW_UP | MetaKeys.CTRL_COMMAND,
      priority: F8_SHORTCUT_PRIORITY,
      preconditions: whenExtendMode,
      staticParameters: { direction: Direction.UP },
    },
    {
      id: F8_EXPAND_JUMP_COMMAND_ID,
      binding: KeyCode.ARROW_DOWN | MetaKeys.CTRL_COMMAND,
      priority: F8_SHORTCUT_PRIORITY,
      preconditions: whenExtendMode,
      staticParameters: { direction: Direction.DOWN },
    },
    {
      id: F8_EXPAND_JUMP_COMMAND_ID,
      binding: KeyCode.ARROW_LEFT | MetaKeys.CTRL_COMMAND,
      priority: F8_SHORTCUT_PRIORITY,
      preconditions: whenExtendMode,
      staticParameters: { direction: Direction.LEFT },
    },
    {
      id: F8_EXPAND_JUMP_COMMAND_ID,
      binding: KeyCode.ARROW_RIGHT | MetaKeys.CTRL_COMMAND,
      priority: F8_SHORTCUT_PRIORITY,
      preconditions: whenExtendMode,
      staticParameters: { direction: Direction.RIGHT },
    },
    {
      id: F8_EXPAND_HOME_COMMAND_ID,
      binding: 36,
      priority: F8_SHORTCUT_PRIORITY,
      preconditions: whenExtendMode,
      staticParameters: { toOrigin: false },
    },
    {
      id: F8_EXPAND_HOME_COMMAND_ID,
      binding: 36 | MetaKeys.CTRL_COMMAND,
      priority: F8_SHORTCUT_PRIORITY,
      preconditions: whenExtendMode,
      staticParameters: { toOrigin: true },
    },
  ]
  for (const sc of f8Shortcuts) {
    registeredDisposables.push(shortcutService.registerShortcut(sc))
  }

  const onKeyDownCapture = (event: KeyboardEvent): void => {
    if (isModalOpen() || bridge?.isVisible().visible) return
    if (!isGridKeyTarget(event.target)) return

    const transition = nextSelectionExtensionMode(mode, event)
    if (transition.consumed) {
      event.preventDefault()
      event.stopImmediatePropagation()
      const currentSelections = selectionsService.getCurrentSelections()
      setMode(transition.next)
      if (transition.next === 'extend') {
        preservedSelections = currentSelections.map((sel) => ({
          ...sel,
          range: Rectangle.clone(sel.range),
          primary: sel.primary ? { ...sel.primary } : null,
        }))
      }
      return
    }
  }

  window.addEventListener('keydown', onKeyDownCapture, true)

  return {
    getMode: () => mode,
    reset: () => setMode('none'),
    dispose() {
      window.removeEventListener('keydown', onKeyDownCapture, true)
      for (const d of registeredDisposables) d.dispose()
      visibleSub?.unsubscribe()
      cmdSub.dispose()
    },
  }
}
