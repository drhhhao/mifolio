import { describe, expect, it, vi } from 'vitest'
import { Direction, ICommandService } from '@univerjs/core'
import { DeviceInputEventType, IRenderManagerService } from '@univerjs/engine-render'
import { EditingRenderController, IEditorBridgeService } from '@univerjs/sheets-ui'
import { IShortcutService } from '@univerjs/ui'
import { BehaviorSubject } from 'rxjs'
import {
  FORMULA_EDIT_ARROW_ID,
  INITIAL_CELL_MODE_STATE,
  TOGGLE_EDIT_MODE_F2_ID,
  cellModeOf,
  effectiveCellMode,
  installCellModeWatch,
  toggleMidEditMode,
  type CellMode,
} from '../src/renderer/cell-mode'

describe('status-bar cell mode (Excel Ready / Enter / Edit / Point)', () => {
  it('is Ready while no cell editor is open', () => {
    expect(cellModeOf({ visible: false, eventType: DeviceInputEventType.Keyboard })).toBe('ready')
  })

  it('is Enter when typing opened the editor', () => {
    expect(
      cellModeOf({ visible: true, eventType: DeviceInputEventType.Keyboard, keycode: 65 }),
    ).toBe('enter')
  })

  it('is Edit when F2, a double-click or a pointer opened it', () => {
    expect(
      cellModeOf({ visible: true, eventType: DeviceInputEventType.Keyboard, keycode: 113 }),
    ).toBe('edit')
    expect(cellModeOf({ visible: true, eventType: DeviceInputEventType.Dblclick })).toBe('edit')
    expect(cellModeOf({ visible: true, eventType: DeviceInputEventType.PointerDown })).toBe('edit')
  })

  it('shows Point while selecting formula references unless forced into Edit by F2', () => {
    const pointing = {
      visible: true,
      baseMode: 'enter' as const,
      formulaPointing: true,
      forcedEdit: false,
    }
    expect(effectiveCellMode(pointing)).toBe('point')
    const toggledEdit = toggleMidEditMode(pointing)
    expect(effectiveCellMode(toggledEdit)).toBe('edit')
    expect(toggledEdit.forcedEdit).toBe(true)
    const toggledBack = toggleMidEditMode(toggledEdit)
    expect(effectiveCellMode(toggledBack)).toBe('point')
    expect(toggledBack.forcedEdit).toBe(false)
  })

  it('toggles between Enter and Edit on mid-edit F2 for non-formula editing', () => {
    const enterState = {
      visible: true,
      baseMode: 'enter' as const,
      formulaPointing: false,
      forcedEdit: false,
    }
    const editState = toggleMidEditMode(enterState)
    expect(effectiveCellMode(editState)).toBe('edit')
    const backToEnter = toggleMidEditMode(editState)
    expect(effectiveCellMode(backToEnter)).toBe('enter')
    expect(toggleMidEditMode(INITIAL_CELL_MODE_STATE)).toEqual(INITIAL_CELL_MODE_STATE)
  })

  it('wires visible$, forceKeepVisible$, F2 toggle, and arrow interception at runtime', () => {
    const visible$ = new BehaviorSubject<{
      visible: boolean
      eventType?: DeviceInputEventType
      keycode?: number
    }>({ visible: false })
    const forceKeepVisible$ = new BehaviorSubject<boolean>(false)
    const editingController = { _cursorChange: 0 }
    const registeredCommands = new Map<string, (accessor: unknown, params?: unknown) => unknown>()
    const registeredShortcuts: Array<{
      id: string
      binding: number
      priority?: number
      preconditions?: (ctx: unknown) => boolean
      staticParameters?: unknown
    }> = []
    const executed: Array<{ id: string; params: unknown }> = []

    const bridge = {
      visible$,
      forceKeepVisible$,
      isForceKeepVisible: () => forceKeepVisible$.getValue(),
    }
    const commandService = {
      registerCommand: (cmd: { id: string; handler: (a: unknown, p?: unknown) => unknown }) => {
        registeredCommands.set(cmd.id, cmd.handler)
        return { dispose: vi.fn() }
      },
      executeCommand: vi.fn((id: string, params?: unknown) => {
        executed.push({ id, params })
        return true
      }),
    }
    const shortcutService = {
      registerShortcut: (item: (typeof registeredShortcuts)[number]) => {
        registeredShortcuts.push(item)
        return { dispose: vi.fn() }
      },
    }
    const renderManagerService = { getRenderById: () => null }
    const injector = {
      get: (token: unknown) => {
        if (String(token).includes('editor-bridge') || token === bridge) return bridge
        // Match by order of lookup via helper below
        return services.get(token)
      },
    }
    const services = new Map<unknown, unknown>()
    // Populate dynamically by intercepting get calls in the order installCellModeWatch calls them:
    let getIdx = 0
    const orderedServices = [
      bridge,
      commandService,
      shortcutService,
      renderManagerService,
      editingController,
    ]
    injector.get = () => orderedServices[getIdx++]

    const runtime = {
      univer: { __getInjector: () => injector },
    } as unknown as Parameters<typeof installCellModeWatch>[0]

    const modes: CellMode[] = []
    const dispose = installCellModeWatch(runtime, (mode) => modes.push(mode))

    // Typing opens in Enter mode
    visible$.next({ visible: true, eventType: DeviceInputEventType.Keyboard, keycode: 65 })
    expect(modes.at(-1)).toBe('enter')

    // Formula reference selection enters Point mode
    forceKeepVisible$.next(true)
    expect(modes.at(-1)).toBe('point')

    // Mid-edit F2 switches Point -> Edit and sets _cursorChange = 2
    const f2Handler = registeredCommands.get(TOGGLE_EDIT_MODE_F2_ID)!
    expect(f2Handler(null)).toBe(true)
    expect(modes.at(-1)).toBe('edit')
    expect(editingController._cursorChange).toBe(2)

    // Priority-950 arrow shortcut precondition is active while forced into Edit during formula
    const activeCtx = { getContextValue: () => true }
    const arrowShortcut = registeredShortcuts.find(
      (s) =>
        s.id === FORMULA_EDIT_ARROW_ID &&
        (s.staticParameters as { shift: boolean }).shift === false,
    )
    expect(arrowShortcut?.priority).toBe(950)
    expect(arrowShortcut?.preconditions?.(activeCtx)).toBe(true)

    // Arrow handler routes to doc cursor move
    const arrowHandler = registeredCommands.get(FORMULA_EDIT_ARROW_ID)!
    arrowHandler({ get: () => commandService }, { direction: Direction.LEFT, shift: false })
    expect(executed.at(-1)?.params).toEqual({ direction: Direction.LEFT })

    // Second F2 toggles Edit -> Point and disables priority-950 arrow override
    expect(f2Handler(null)).toBe(true)
    expect(modes.at(-1)).toBe('point')
    expect(arrowShortcut?.preconditions?.(activeCtx)).toBe(false)

    // Leaving formula pointing and pressing F2 toggles Enter <-> Edit
    forceKeepVisible$.next(false)
    expect(modes.at(-1)).toBe('edit')
    expect(f2Handler(null)).toBe(true)
    expect(modes.at(-1)).toBe('enter')
    expect(editingController._cursorChange).toBe(1)

    // Closing editor returns to Ready
    visible$.next({ visible: false })
    expect(modes.at(-1)).toBe('ready')

    dispose()
  })

  it('lazily resolves EditingRenderController for mid-edit F2 when unavailable at install time', () => {
    const visible$ = new BehaviorSubject<{
      visible: boolean
      eventType?: DeviceInputEventType
      keycode?: number
    }>({ visible: false })
    const forceKeepVisible$ = new BehaviorSubject<boolean>(false)
    let editingControllerReady = false
    const editingController = { _cursorChange: 0 }
    const registeredCommands = new Map<string, (accessor: unknown, params?: unknown) => unknown>()

    const bridge = {
      visible$,
      forceKeepVisible$,
      isForceKeepVisible: () => forceKeepVisible$.getValue(),
    }
    const commandService = {
      registerCommand: (cmd: { id: string; handler: (a: unknown, p?: unknown) => unknown }) => {
        registeredCommands.set(cmd.id, cmd.handler)
        return { dispose: vi.fn() }
      },
      executeCommand: vi.fn(() => true),
    }
    const shortcutService = {
      registerShortcut: vi.fn(() => ({ dispose: vi.fn() })),
    }
    const renderManagerService = { getRenderById: () => null }
    const injector = {
      get: (token: unknown) => {
        if (token === IEditorBridgeService) return bridge
        if (token === ICommandService) return commandService
        if (token === IShortcutService) return shortcutService
        if (token === IRenderManagerService) return renderManagerService
        if (token === EditingRenderController) {
          if (!editingControllerReady) {
            throw new Error('EditingRenderController is not ready before Rendered')
          }
          return editingController
        }
        return undefined
      },
    }

    const runtime = {
      univer: { __getInjector: () => injector },
    } as unknown as Parameters<typeof installCellModeWatch>[0]

    const modes: CellMode[] = []
    // Install while EditingRenderController is unavailable (LifecycleStages.Ready)
    const dispose = installCellModeWatch(runtime, (mode) => modes.push(mode))

    // After Rendered, user begins typing (Enter mode) and presses F2
    editingControllerReady = true
    visible$.next({ visible: true, eventType: DeviceInputEventType.Keyboard, keycode: 65 })
    expect(modes.at(-1)).toBe('enter')

    const f2Handler = registeredCommands.get(TOGGLE_EDIT_MODE_F2_ID)!
    expect(f2Handler(null)).toBe(true)
    expect(modes.at(-1)).toBe('edit')
    expect(editingController._cursorChange).toBe(2)

    expect(f2Handler(null)).toBe(true)
    expect(modes.at(-1)).toBe('enter')
    expect(editingController._cursorChange).toBe(1)

    dispose()
  })
})
