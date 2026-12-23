import { describe, expect, it, vi } from 'vitest'
import type { FolderRoot } from '../src/shared/home-api'
import {
  AUTOSTART_ARG,
  CLOSE_TO_TRAY_KEY,
  LAUNCH_AT_LOGIN_KEY,
  buildTrayMenuTemplate,
  buildTrayPopupState,
  closeToTrayEnabled,
  computeTrayPopupLayout,
  launchAtLoginEnabled,
  shouldStartHiddenInTray,
  supportsLaunchAtLogin,
  supportsSystemTray,
  type TrayMenuActions,
} from '../src/main/system-tray'

function stubActions(): TrayMenuActions {
  return {
    showWindow: vi.fn(),
    openHome: vi.fn(),
    newDocument: vi.fn(),
    openLocalFile: vi.fn(),
    openWorkspace: vi.fn(),
    addWorkspace: vi.fn(),
    revealWorkspaceInExplorer: vi.fn(),
    toggleLaunchAtLogin: vi.fn(),
    openSettings: vi.fn(),
    checkForUpdates: vi.fn(),
    quit: vi.fn(),
  }
}

const SAMPLE_ROOTS: FolderRoot[] = [
  { path: 'C:\\Users\\demo\\Documents\\Mifolio', name: 'Mifolio', usable: true, readable: true, removable: false },
  { path: 'D:\\Projects\\Specs', name: 'Specs & Notes', usable: true, readable: true, removable: true },
  { path: 'Z:\\Offline', name: 'Offline', usable: false, readable: false, removable: true },
]

describe('system tray settings & platform support', () => {
  it('supports system tray on Windows and Linux, keeping macOS native Dock behavior', () => {
    expect(supportsSystemTray('win32')).toBe(true)
    expect(supportsSystemTray('linux')).toBe(true)
    expect(supportsSystemTray('darwin')).toBe(false)
  })

  it('defaults close-to-tray to ON on Windows/Linux and OFF on macOS', () => {
    expect(closeToTrayEnabled({}, 'win32')).toBe(true)
    expect(closeToTrayEnabled({}, 'linux')).toBe(true)
    expect(closeToTrayEnabled({}, 'darwin')).toBe(false)
    expect(closeToTrayEnabled({ [CLOSE_TO_TRAY_KEY]: false }, 'win32')).toBe(false)
    expect(closeToTrayEnabled({ [CLOSE_TO_TRAY_KEY]: true }, 'win32')).toBe(true)
  })

  it('defaults launch-at-login to OFF and respects platform support', () => {
    expect(supportsLaunchAtLogin('win32')).toBe(true)
    expect(supportsLaunchAtLogin('darwin')).toBe(true)
    expect(supportsLaunchAtLogin('linux')).toBe(false)
    expect(launchAtLoginEnabled({}, 'win32')).toBe(false)
    expect(launchAtLoginEnabled({ [LAUNCH_AT_LOGIN_KEY]: true }, 'win32')).toBe(true)
    expect(launchAtLoginEnabled({ [LAUNCH_AT_LOGIN_KEY]: true }, 'linux')).toBe(false)
  })

  it('starts hidden in tray only on --autostart with no launch files and closeToTray enabled', () => {
    expect(shouldStartHiddenInTray(['Mifolio.exe', AUTOSTART_ARG], 0, {}, 'win32')).toBe(true)
    expect(shouldStartHiddenInTray(['Mifolio.exe'], 0, {}, 'win32')).toBe(false)
    expect(shouldStartHiddenInTray(['Mifolio.exe', AUTOSTART_ARG], 1, {}, 'win32')).toBe(false)
    expect(
      shouldStartHiddenInTray(['Mifolio.exe', AUTOSTART_ARG], 0, { [CLOSE_TO_TRAY_KEY]: false }, 'win32'),
    ).toBe(false)
  })
})

describe('computeTrayPopupLayout', () => {
  const workArea = { x: 0, y: 0, width: 1920, height: 1040 }

  it('expands submenus to the left and stays above the Windows taskbar when invoked at bottom-right', () => {
    const layout = computeTrayPopupLayout({
      anchor: { x: 1780, y: 1060 },
      workArea,
      mainHeight: 340,
      submenuHeight: 266,
    })
    expect(layout.expandSide).toBe('left')
    expect(layout.bounds.x + layout.bounds.width).toBeLessThanOrEqual(workArea.width + 16)
    expect(layout.bounds.y + layout.bounds.height).toBeLessThanOrEqual(workArea.height + 16)
    expect(layout.bounds.y).toBeGreaterThanOrEqual(-16)
  })

  it('flips submenu expansion to the right when invoked near the left screen edge', () => {
    const layout = computeTrayPopupLayout({
      anchor: { x: 40, y: 1020 },
      workArea,
      mainHeight: 340,
      submenuHeight: 266,
    })
    expect(layout.expandSide).toBe('right')
    expect(layout.bounds.x).toBeGreaterThanOrEqual(-16)
  })

  it('handles secondary monitors with negative coordinates', () => {
    const leftMonitor = { x: -1920, y: 0, width: 1920, height: 1040 }
    const layout = computeTrayPopupLayout({
      anchor: { x: -120, y: 1050 },
      workArea: leftMonitor,
      mainHeight: 340,
      submenuHeight: 266,
    })
    expect(layout.expandSide).toBe('left')
    expect(layout.bounds.x).toBeGreaterThanOrEqual(leftMonitor.x - 16)
    expect(layout.bounds.x + layout.bounds.width).toBeLessThanOrEqual(leftMonitor.x + leftMonitor.width + 16)
  })

  it('scales BrowserWindow bounds by active UI scale so 125%+ zoom never clips the menu', () => {
    const base = computeTrayPopupLayout({
      anchor: { x: 1780, y: 1060 },
      workArea,
      mainHeight: 278,
      submenuHeight: 210,
      scale: 1,
    })
    const zoomed = computeTrayPopupLayout({
      anchor: { x: 1780, y: 1060 },
      workArea,
      mainHeight: 278,
      submenuHeight: 210,
      scale: 1.25,
    })
    expect(zoomed.bounds.width).toBeGreaterThan(base.bounds.width)
    expect(zoomed.bounds.height).toBeGreaterThan(base.bounds.height)
    expect(zoomed.bounds.x + zoomed.bounds.width).toBeLessThanOrEqual(workArea.width + 16)
    expect(zoomed.bounds.y + zoomed.bounds.height).toBeLessThanOrEqual(workArea.height + 16)
  })
})

describe('tray popup state & native fallback menu', () => {
  it('includes all 7 supported formats, workspaces, and omits Recent Files', () => {
    const state = buildTrayPopupState({
      nonce: 1,
      lang: 'zh',
      theme: 'dark',
      platform: 'win32',
      roots: SAMPLE_ROOTS,
      activeRootPath: SAMPLE_ROOTS[1].path,
      launchAtLoginSupported: true,
      launchAtLogin: true,
      appIconDataUrl: 'data:image/png;base64,abc',
      expandSide: 'left',
      mainTopOffset: 0,
    })

    expect(state.newItems.map((i) => i.kind)).toEqual([
      'docx',
      'xlsx',
      'pptx',
      'md',
      'html',
      'whiteboard',
      'pdf',
    ])
    expect(state.showAllWorkspaces).toBe(true)
    expect(state.allWorkspacesChecked).toBe(false)
    expect(state.workspaces[0].isDefault).toBe(true)
    expect(state.workspaces[1].checked).toBe(true)
    expect(state.workspaces[2].readable).toBe(false)
    expect(state.revealWorkspacePath).toBe(SAMPLE_ROOTS[1].path)
    expect(state.launchAtLogin).toBe(true)
  })

  it('wires all native fallback menu actions cleanly and escapes ampersands', () => {
    const actions = stubActions()
    const template = buildTrayMenuTemplate({
      lang: 'zh',
      platform: 'win32',
      roots: SAMPLE_ROOTS,
      activeRootPath: null,
      launchAtLoginSupported: true,
      launchAtLogin: false,
      actions,
    })

    const labels = template.map((item) => item.label).filter(Boolean)
    expect(labels).toContain('显示 Mifolio')
    expect(labels).toContain('新建文档')
    expect(labels).toContain('打开工作区')
    expect(labels).toContain('设置…')
    expect(labels).toContain('退出 Mifolio')
    expect(labels.some((l) => l?.includes('最近'))).toBe(false)

    const newItem = template.find((item) => item.label === '新建文档')
    const newSub = (newItem?.submenu ?? []) as Array<{ label?: string; click?: () => void }>
    expect(newSub).toHaveLength(7)
    newSub[0].click?.()
    newSub[3].click?.()
    expect(actions.newDocument).toHaveBeenNthCalledWith(1, 'docx')
    expect(actions.newDocument).toHaveBeenNthCalledWith(2, 'md')

    const wsItem = template.find((item) => item.label === '打开工作区')
    const wsSub = (wsItem?.submenu ?? []) as Array<{
      label?: string
      enabled?: boolean
      checked?: boolean
      click?: () => void
    }>
    expect(wsSub.some((item) => item.label === 'Specs && Notes')).toBe(true)
    const offline = wsSub.find((item) => item.label === 'Offline')
    expect(offline?.enabled).toBe(false)

    const quitItem = template.find((item) => item.label === '退出 Mifolio')
    ;(quitItem?.click as (() => void) | undefined)?.()
    expect(actions.quit).toHaveBeenCalledTimes(1)
  })
})
