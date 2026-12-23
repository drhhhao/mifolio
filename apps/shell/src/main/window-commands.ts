import type { MenuItemConstructorOptions } from 'electron'
import type { TabKind } from '../shared/tabs-api'

export const SHELL_WINDOW_ARRANGE_ID = 'shell-win-arrange-all'

export interface WindowMenuEntry {
  readonly id: string
  readonly title: string
  readonly focused: boolean
}

export interface WindowMenuLabels {
  readonly openInNewWindow: string
  readonly splitBeside: string
  readonly arrangeAll: string
  readonly mergeAllWindows: string
  readonly switchWindows: string
}

export interface WindowMenuActions {
  openInNewWindow(): void
  splitBeside(): void
  arrangeAll(): void
  mergeAllWindows(): void
  focusWindow(id: string): void
}

export interface WindowMenuBuildInput {
  readonly activeKind: TabKind
  readonly canDetachActive: boolean
  readonly sameKindCount: number
  readonly detachedOfKindCount: number
  readonly entries: readonly WindowMenuEntry[]
  readonly labels: WindowMenuLabels
  readonly actions: WindowMenuActions
}

/**
 * Build the shell-level Window menu commands (Open in New Window, Split Side
 * by Side, Arrange All, Merge All Windows, Switch Windows) for non-Docs tabs
 * whose own menu builders only attach the minimal platform Window template.
 */
export function buildWindowMenuExtras(input: WindowMenuBuildInput): MenuItemConstructorOptions[] {
  const isDocTab = input.activeKind !== 'home' && input.activeKind !== 'help'
  const items: MenuItemConstructorOptions[] = [
    { type: 'separator' },
    {
      id: 'shell-win-open-new',
      label: input.labels.openInNewWindow,
      enabled: isDocTab && input.canDetachActive,
      click: () => input.actions.openInNewWindow(),
    },
    {
      id: 'shell-win-split-beside',
      label: input.labels.splitBeside,
      enabled: isDocTab && input.canDetachActive,
      click: () => input.actions.splitBeside(),
    },
    { type: 'separator' },
    {
      id: SHELL_WINDOW_ARRANGE_ID,
      label: input.labels.arrangeAll,
      enabled: isDocTab && input.sameKindCount >= 2,
      click: () => input.actions.arrangeAll(),
    },
    {
      id: 'shell-win-merge-all',
      label: input.labels.mergeAllWindows,
      enabled: isDocTab && input.detachedOfKindCount > 0,
      click: () => input.actions.mergeAllWindows(),
    },
  ]

  if (input.entries.length > 0) {
    items.push({ type: 'separator' })
    items.push({
      id: 'shell-win-switch',
      label: input.labels.switchWindows,
      submenu: input.entries.map((entry) => ({
        label: entry.title,
        type: 'checkbox' as const,
        checked: entry.focused,
        click: () => input.actions.focusWindow(entry.id),
      })),
    })
  }

  return items
}
