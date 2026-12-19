import {
  CommandType,
  DOCS_NORMAL_EDITOR_UNIT_ID_KEY,
  Direction,
  ICommandService,
  UniverInstanceType,
  type ICommand,
  type IDisposable,
} from '@univerjs/core'
import { MoveCursorOperation, MoveSelectionOperation } from '@univerjs/docs-ui'
import { DeviceInputEventType, IRenderManagerService } from '@univerjs/engine-render'
import {
  EditingRenderController,
  IEditorBridgeService,
  whenSheetEditorActivated,
} from '@univerjs/sheets-ui'
import { IShortcutService, KeyCode, MetaKeys } from '@univerjs/ui'
import type { UniverRuntime } from './univer-state'

/// Excel's status-bar mode indicator:
/// - Ready: no cell editor is open
/// - Enter: typing opened the editor (arrows commit and move cell)
/// - Edit: F2, double-click, formula-bar click, or mid-edit F2 toggle (arrows move caret)
/// - Point: selecting cell references while editing a formula
export type CellMode = 'ready' | 'enter' | 'edit' | 'point'

const F2_KEYCODE = 113

export const TOGGLE_EDIT_MODE_F2_ID = 'genoffice.command.toggle-edit-mode-f2'
export const FORMULA_EDIT_ARROW_ID = 'genoffice.command.formula-edit-arrow'

export interface CellModeState {
  readonly visible: boolean
  readonly baseMode: 'enter' | 'edit'
  readonly formulaPointing: boolean
  readonly forcedEdit: boolean
}

export const INITIAL_CELL_MODE_STATE: CellModeState = {
  visible: false,
  baseMode: 'enter',
  formulaPointing: false,
  forcedEdit: false,
}

export function cellModeOf(param: {
  readonly visible: boolean
  readonly eventType?: DeviceInputEventType
  readonly keycode?: number
}): CellMode {
  if (!param.visible) return 'ready'
  if (param.eventType === DeviceInputEventType.Keyboard && param.keycode !== F2_KEYCODE) {
    return 'enter'
  }
  return 'edit'
}

export function effectiveCellMode(state: CellModeState): CellMode {
  if (!state.visible) return 'ready'
  if (state.formulaPointing && !state.forcedEdit) return 'point'
  return state.baseMode
}

export function toggleMidEditMode(state: CellModeState): CellModeState {
  if (!state.visible) return state
  if (state.formulaPointing && !state.forcedEdit) {
    return { ...state, baseMode: 'edit', forcedEdit: true }
  }
  if (state.formulaPointing && state.forcedEdit) {
    return { ...state, forcedEdit: false }
  }
  if (state.baseMode === 'edit') {
    return { ...state, baseMode: 'enter', forcedEdit: false }
  }
  return { ...state, baseMode: 'edit', forcedEdit: false }
}

interface EditingCursorHolder {
  _cursorChange?: number
}

const ARROW_DIRECTIONS: ReadonlyArray<{ readonly key: KeyCode; readonly direction: Direction }> = [
  { key: KeyCode.ARROW_LEFT, direction: Direction.LEFT },
  { key: KeyCode.ARROW_RIGHT, direction: Direction.RIGHT },
  { key: KeyCode.ARROW_UP, direction: Direction.UP },
  { key: KeyCode.ARROW_DOWN, direction: Direction.DOWN },
]

/// Follow the cell editor's open state, formula point mode, and mid-edit F2
/// toggling between Enter/Point and Edit; calls `onMode` on every change.
export function installCellModeWatch(
  runtime: UniverRuntime,
  onMode: (mode: CellMode) => void,
): () => void {
  const injector = runtime.univer.__getInjector()
  const bridge = injector.get(IEditorBridgeService)
  if (!bridge) return () => {}

  const commandService = injector.get(ICommandService)
  const shortcutService = injector.get(IShortcutService)
  const renderManagerService = injector.get(IRenderManagerService)
  let fallbackEditingController: EditingCursorHolder | null = null
  const resolveEditingController = (): EditingCursorHolder | null => {
    try {
      // EditingRenderController is a per-workbook render module registered on
      // the UNIVER_SHEET render unit, so look it up via IRenderManagerService.
      const unitId = bridge.getEditLocation?.()?.unitId
      const targetRender = unitId
        ? renderManagerService?.getRenderById(unitId)
        : Array.from(renderManagerService?.getRenderAll?.().values() ?? []).find(
            (r) => r.type === UniverInstanceType.UNIVER_SHEET,
          )
      const renderCtrl =
        (targetRender?.with?.(EditingRenderController) as unknown as EditingCursorHolder) ?? null
      if (renderCtrl) return renderCtrl
    } catch {
      // Fall through to root-injector lookup for minimal test harnesses
    }
    if (fallbackEditingController) return fallbackEditingController
    try {
      fallbackEditingController =
        (injector.get(EditingRenderController) as unknown as EditingCursorHolder) ?? null
      return fallbackEditingController
    } catch {
      return null
    }
  }

  let state: CellModeState = INITIAL_CELL_MODE_STATE
  let last: CellMode = 'ready'
  const disposables: IDisposable[] = []

  const emitIfChanged = (): void => {
    const mode = effectiveCellMode(state)
    if (mode === last) return
    last = mode
    onMode(mode)
  }

  const syncCursorChange = (next: CellModeState): void => {
    if (!next.visible) return
    const controller = resolveEditingController()
    if (!controller) return
    const mode = effectiveCellMode(next)
    if (mode === 'edit') controller._cursorChange = 2
    else if (mode === 'enter') controller._cursorChange = 1
  }

  const visibleSub = bridge.visible$.subscribe((param) => {
    if (!param.visible) {
      state = INITIAL_CELL_MODE_STATE
    } else {
      const opened = cellModeOf(param)
      state = {
        visible: true,
        baseMode: opened === 'enter' ? 'enter' : 'edit',
        formulaPointing: bridge.isForceKeepVisible(),
        forcedEdit: false,
      }
    }
    emitIfChanged()
  })

  const pointSub = bridge.forceKeepVisible$.subscribe((pointing) => {
    if (!state.visible) return
    state = { ...state, formulaPointing: pointing }
    emitIfChanged()
  })

  let pointerDownSub: { unsubscribe: () => void } | undefined
  const attachEditorPointerDown = (
    renderer: ReturnType<IRenderManagerService['getRenderById']> | null | undefined,
  ): void => {
    if (pointerDownSub || !renderer?.mainComponent) return
    pointerDownSub = renderer.mainComponent.onPointerDown$.subscribeEvent(() => {
      if (!state.visible) return
      state = { ...state, baseMode: 'edit', forcedEdit: false }
      emitIfChanged()
    })
  }
  attachEditorPointerDown(renderManagerService?.getRenderById(DOCS_NORMAL_EDITOR_UNIT_ID_KEY))
  const renderCreatedSub = renderManagerService?.created$?.subscribe((renderer) => {
    if (renderer.unitId === DOCS_NORMAL_EDITOR_UNIT_ID_KEY) {
      attachEditorPointerDown(renderer)
    }
  })

  const toggleCommand: ICommand = {
    id: TOGGLE_EDIT_MODE_F2_ID,
    type: CommandType.OPERATION,
    handler: () => {
      if (!state.visible) return false
      state = toggleMidEditMode(state)
      syncCursorChange(state)
      emitIfChanged()
      return true
    },
  }

  const arrowCommand: ICommand<{ direction: Direction; shift: boolean }> = {
    id: FORMULA_EDIT_ARROW_ID,
    type: CommandType.OPERATION,
    handler: (accessor, params) => {
      if (!params) return false
      const op = params.shift ? MoveSelectionOperation.id : MoveCursorOperation.id
      return accessor.get(ICommandService).executeCommand(op, { direction: params.direction })
    },
  }

  disposables.push(
    commandService.registerCommand(toggleCommand),
    commandService.registerCommand(arrowCommand),
    shortcutService.registerShortcut({
      id: TOGGLE_EDIT_MODE_F2_ID,
      binding: KeyCode.F2,
      priority: 1000,
      preconditions: whenSheetEditorActivated,
    }),
  )

  for (const { key, direction } of ARROW_DIRECTIONS) {
    for (const shift of [false, true]) {
      disposables.push(
        shortcutService.registerShortcut({
          id: FORMULA_EDIT_ARROW_ID,
          binding: shift ? key | MetaKeys.SHIFT : key,
          // Outrank FormulaEditor's ref-selection arrow shortcuts (priority 900)
          // only when F2 explicitly toggled the active formula into Edit mode.
          priority: 950,
          preconditions: (ctx) =>
            whenSheetEditorActivated(ctx) &&
            state.visible &&
            state.formulaPointing &&
            state.forcedEdit,
          staticParameters: { direction, shift },
        }),
      )
    }
  }

  return () => {
    visibleSub.unsubscribe()
    pointSub.unsubscribe()
    renderCreatedSub?.unsubscribe()
    pointerDownSub?.unsubscribe()
    for (const d of disposables) d.dispose()
  }
}
