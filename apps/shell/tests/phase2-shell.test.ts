import { describe, expect, it, vi } from 'vitest'
import {
  createUntitledNameCounter,
  isUntitledDocumentKind,
  stripSheetExtension,
} from '../src/main/untitled-names'
import {
  isNewMenuAccelerator,
  isNewShortcutInput,
  menuHasNewAccelerator,
  newDocumentKindForTab,
} from '../src/main/new-shortcut'
import { buildWindowMenuExtras, SHELL_WINDOW_ARRANGE_ID } from '../src/main/window-commands'
import { formatTabTooltip } from '../src/renderer/src/TabBar'
import { strings } from '../src/renderer/src/strings'
import { mainMenuStrings } from './helpers/main-menu-strings'
import type { TabKeyInput } from '../src/main/tab-keys'

const keyInput = (
  code: string,
  key: string,
  mods: Partial<TabKeyInput> = {},
): TabKeyInput => ({
  type: 'keyDown',
  key,
  code,
  control: false,
  meta: false,
  shift: false,
  alt: false,
  ...mods,
})

describe('C-M10: Office-style incrementing untitled document names', () => {
  it('increments per kind starting at 1 in zh and en', () => {
    const counter = createUntitledNameCounter()
    expect(counter.next('docs', '文档')).toBe('文档1')
    expect(counter.next('docs', '文档')).toBe('文档2')
    expect(counter.next('sheets', '工作簿')).toBe('工作簿1')
    expect(counter.next('sheets', '工作簿')).toBe('工作簿2')
    expect(counter.next('slides', '演示文稿')).toBe('演示文稿1')

    const enCounter = createUntitledNameCounter()
    expect(enCounter.next('docs', 'Document')).toBe('Document1')
    expect(enCounter.next('docs', 'Document')).toBe('Document2')
    expect(enCounter.next('sheets', 'Book')).toBe('Book1')
    expect(enCounter.next('slides', 'Presentation')).toBe('Presentation1')
  })

  it('skips already taken names in nextAvailable and advances monotonically', () => {
    const counter = createUntitledNameCounter()
    const taken = new Set(['工作簿1', '工作簿3'])
    expect(counter.nextAvailable('sheets', '工作簿', (name) => taken.has(name))).toBe('工作簿2')
    expect(counter.nextAvailable('sheets', '工作簿', (name) => taken.has(name))).toBe('工作簿4')
  })

  it('marks document kinds as numbered while excluding home and help', () => {
    expect(isUntitledDocumentKind('docs')).toBe(true)
    expect(isUntitledDocumentKind('sheets')).toBe(true)
    expect(isUntitledDocumentKind('slides')).toBe(true)
    expect(isUntitledDocumentKind('home')).toBe(false)
    expect(isUntitledDocumentKind('help')).toBe(false)
  })

  it('strips spreadsheet extensions for clean unsaved Sheets tab titles', () => {
    expect(stripSheetExtension('工作簿1.xlsx')).toBe('工作簿1')
    expect(stripSheetExtension('Book2.XLSX')).toBe('Book2')
    expect(stripSheetExtension('MacroBook.xlsm')).toBe('MacroBook')
    expect(stripSheetExtension('Book3')).toBe('Book3')
  })

  it('keeps unsaved new Sheets tooltip free of .xlsx extension and temp paths', () => {
    const unsavedSheetTab = {
      id: 't1',
      kind: 'sheets' as const,
      title: '工作簿1',
      closable: true,
      active: true,
    }
    const tooltip = formatTabTooltip(unsavedSheetTab)
    expect(tooltip).toBe('工作簿1')
    expect(tooltip).not.toContain('.xlsx')
    expect(tooltip).not.toContain('mifolio-imports')
  })

  it('uses Office-style localized base names in main-process locale tables', () => {
    const zhTable = mainMenuStrings.zh as unknown as Record<string, string>
    const enTable = mainMenuStrings.en as unknown as Record<string, string>
    expect(zhTable.untitledDoc).toBe('文档')
    expect(zhTable.untitledSheet).toBe('工作簿')
    expect(zhTable.untitledDeck).toBe('演示文稿')
    expect(enTable.untitledDoc).toBe('Document')
    expect(enTable.untitledSheet).toBe('Book')
    expect(enTable.untitledDeck).toBe('Presentation')
  })
})

describe('C-M3: Ctrl+N active-editor routing and menu accelerator checks', () => {
  it('routes Ctrl+N to the currently active editor type and defaults Home/Help to docs', () => {
    expect(newDocumentKindForTab('sheets')).toBe('sheets')
    expect(newDocumentKindForTab('slides')).toBe('slides')
    expect(newDocumentKindForTab('docs')).toBe('docs')
    expect(newDocumentKindForTab('markdown')).toBe('markdown')
    expect(newDocumentKindForTab('html')).toBe('html')
    expect(newDocumentKindForTab('pdf')).toBe('pdf')
    expect(newDocumentKindForTab('whiteboard')).toBe('whiteboard')
    expect(newDocumentKindForTab('home')).toBe('docs')
    expect(newDocumentKindForTab('help')).toBe('docs')
    expect(newDocumentKindForTab(undefined)).toBe('docs')
  })

  it('matches plain Ctrl+N on Windows/Linux and Cmd+N on macOS only', () => {
    expect(isNewShortcutInput(keyInput('KeyN', 'n', { control: true }), false)).toBe(true)
    expect(isNewShortcutInput(keyInput('KeyN', 'n', { control: true, shift: true }), false)).toBe(
      false,
    )
    expect(isNewShortcutInput(keyInput('KeyN', 'n', { control: true, alt: true }), false)).toBe(
      false,
    )
    expect(isNewShortcutInput(keyInput('KeyN', 'n', { meta: true }), false)).toBe(false)
    expect(isNewShortcutInput(keyInput('KeyN', 'n', { meta: true }), true)).toBe(true)
    expect(isNewShortcutInput(keyInput('KeyN', 'n', { control: true }), true)).toBe(false)
  })

  it('detects existing CmdOrCtrl+N accelerators on application menus', () => {
    expect(isNewMenuAccelerator('CmdOrCtrl+N')).toBe(true)
    expect(isNewMenuAccelerator('Ctrl+N')).toBe(true)
    expect(isNewMenuAccelerator('Cmd+N')).toBe(true)
    expect(isNewMenuAccelerator('CmdOrCtrl+Shift+N')).toBe(false)
    expect(isNewMenuAccelerator(undefined)).toBe(false)

    expect(
      menuHasNewAccelerator([
        { submenu: { items: [{ accelerator: 'CmdOrCtrl+O' }, { accelerator: 'CmdOrCtrl+S' }] } },
      ]),
    ).toBe(false)
    expect(
      menuHasNewAccelerator([
        { submenu: { items: [{ accelerator: 'CmdOrCtrl+N' }, { accelerator: 'CmdOrCtrl+O' }] } },
      ]),
    ).toBe(true)
  })
})

describe('C-M15: shell Window menu extras for non-Docs tabs', () => {
  it('builds Open in New Window, Split Side by Side, Arrange All, Merge All Windows, and Switch Windows', () => {
    const actions = {
      openInNewWindow: vi.fn(),
      splitBeside: vi.fn(),
      arrangeAll: vi.fn(),
      mergeAllWindows: vi.fn(),
      focusWindow: vi.fn(),
    }
    const items = buildWindowMenuExtras({
      activeKind: 'sheets',
      canDetachActive: true,
      sameKindCount: 2,
      detachedOfKindCount: 1,
      entries: [
        { id: 't1', title: '工作簿1', focused: true },
        { id: 'detached:10', title: '工作簿2', focused: false },
      ],
      labels: {
        openInNewWindow: '在新窗口中打开',
        splitBeside: '左右分屏',
        arrangeAll: '全部重排',
        mergeAllWindows: '合并所有窗口',
        switchWindows: '切换窗口',
      },
      actions,
    })

    const byId = new Map(items.filter((i) => i.id).map((i) => [i.id!, i]))
    expect(byId.get('shell-win-open-new')?.enabled).toBe(true)
    expect(byId.get('shell-win-split-beside')?.enabled).toBe(true)
    expect(byId.get(SHELL_WINDOW_ARRANGE_ID)?.enabled).toBe(true)
    expect(byId.get('shell-win-merge-all')?.enabled).toBe(true)

    const switchItem = byId.get('shell-win-switch')
    expect(Array.isArray(switchItem?.submenu)).toBe(true)
    const sub = switchItem!.submenu as Array<{ label?: string; checked?: boolean; click?: () => void }>
    expect(sub.map((s) => s.label)).toEqual(['工作簿1', '工作簿2'])
    expect(sub[0]?.checked).toBe(true)
    expect(sub[1]?.checked).toBe(false)

    ;(byId.get(SHELL_WINDOW_ARRANGE_ID)!.click as () => void)()
    ;(byId.get('shell-win-merge-all')!.click as () => void)()
    sub[1]!.click!()
    expect(actions.arrangeAll).toHaveBeenCalledTimes(1)
    expect(actions.mergeAllWindows).toHaveBeenCalledTimes(1)
    expect(actions.focusWindow).toHaveBeenCalledWith('detached:10')
  })

  it('disables document window actions on Home tab', () => {
    const items = buildWindowMenuExtras({
      activeKind: 'home',
      canDetachActive: false,
      sameKindCount: 0,
      detachedOfKindCount: 0,
      entries: [],
      labels: {
        openInNewWindow: 'Open in New Window',
        splitBeside: 'Split side by side',
        arrangeAll: 'Arrange All',
        mergeAllWindows: 'Merge All Windows',
        switchWindows: 'Switch Windows',
      },
      actions: {
        openInNewWindow: vi.fn(),
        splitBeside: vi.fn(),
        arrangeAll: vi.fn(),
        mergeAllWindows: vi.fn(),
        focusWindow: vi.fn(),
      },
    })
    const byId = new Map(items.filter((i) => i.id).map((i) => [i.id!, i]))
    expect(byId.get('shell-win-open-new')?.enabled).toBe(false)
    expect(byId.get(SHELL_WINDOW_ARRANGE_ID)?.enabled).toBe(false)
    expect(byId.get('shell-win-merge-all')?.enabled).toBe(false)
    expect(byId.has('shell-win-switch')).toBe(false)
  })
})

describe('C-M16: localized crash recovery and main window menu strings in zh', () => {
  it('provides localized Chinese strings for CrashRecoveryBanner without English leftovers', () => {
    expect(strings.zh.crashRecoveryRegion).toBe('文档恢复')
    expect(strings.zh.crashRecoveryHeading).toContain('{n}')
    expect(strings.zh.crashRecoveryHeading.replace('{n}', '')).not.toMatch(/[A-Za-z]/)
    expect(strings.zh.crashRecoveryDiscardAll).toBe('全部丢弃')
    expect(strings.zh.crashRecoveryRestore).toBe('恢复')
    expect(strings.zh.crashRecoveryRestoring).toBe('正在恢复…')
  })

  it('provides localized Chinese strings for new and window menu items', () => {
    const zhTable = mainMenuStrings.zh as unknown as Record<string, string>
    expect(zhTable.menuNewWorkbook).toBe('新建工作簿')
    expect(zhTable.menuNewPresentation).toBe('新建演示文稿')
    expect(zhTable.menuArrangeAll).toBe('全部重排')
    expect(zhTable.menuMergeAllWindows).toBe('合并所有窗口')
    expect(zhTable.menuSwitchWindows).toBe('切换窗口')
  })
})
