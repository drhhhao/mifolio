import { join } from 'node:path'
import { BrowserWindow, ipcMain } from 'electron'
import type { Rectangle } from 'electron'
import type { TrayMenuAction, TrayMenuState } from '../shared/tray-menu-api'
import { TRAY_MENU_CHANNELS } from '../shared/tray-menu-api'

/**
 * Frameless transparent BrowserWindow for the Windows system tray right-click
 * menu (Scheme A: Mifolio Warm Alabaster / Obsidian Micro-Glow frosted popup).
 *
 * A single transparent window houses both the main menu card and its active
 * left-expanding submenu ("New Document" / "Open Workspace"), so hovering
 * across cards never triggers a focus-blur flicker on Windows.
 */

const BLUR_GRACE_MS = 140

export interface TrayMenuPopupRequest {
  bounds: Rectangle
  state: TrayMenuState
  onAction: (action: TrayMenuAction) => void
}

let popupWin: BrowserWindow | null = null
let popupReady = false
let currentState: TrayMenuState | null = null
let currentOnAction: ((action: TrayMenuAction) => void) | null = null
let lastShownAt = 0
let ipcRegistered = false

function isPopupFrame(wcId: number): boolean {
  return popupWin !== null && !popupWin.isDestroyed() && popupWin.webContents.id === wcId
}

export function hideTrayMenuPopup(): void {
  if (!popupWin || popupWin.isDestroyed()) return
  if (popupWin.isVisible()) {
    popupWin.hide()
  }
}

function registerIpc(): void {
  if (ipcRegistered) return
  ipcRegistered = true

  ipcMain.handle(TRAY_MENU_CHANNELS.getState, (event) =>
    isPopupFrame(event.sender.id) ? currentState : null,
  )

  ipcMain.handle(TRAY_MENU_CHANNELS.action, (event, raw: unknown) => {
    if (!isPopupFrame(event.sender.id) || !raw || typeof raw !== 'object') return
    const action = raw as TrayMenuAction
    const handler = currentOnAction
    // Toggling Launch at Startup updates the mini-switch in place without slamming the menu shut.
    if (action.type !== 'toggle-launch-at-login') {
      hideTrayMenuPopup()
    }
    handler?.(action)
  })

  ipcMain.handle(TRAY_MENU_CHANNELS.dismiss, (event) => {
    if (!isPopupFrame(event.sender.id)) return
    hideTrayMenuPopup()
  })
}

function ensurePopupWindow(bounds: Rectangle): BrowserWindow {
  if (popupWin && !popupWin.isDestroyed()) {
    return popupWin
  }

  popupReady = false
  const win = new BrowserWindow({
    x: bounds.x,
    y: bounds.y,
    width: bounds.width,
    height: bounds.height,
    minWidth: 1,
    minHeight: 1,
    frame: false,
    transparent: true,
    backgroundColor: '#00000000',
    resizable: false,
    movable: false,
    minimizable: false,
    maximizable: false,
    fullscreenable: false,
    skipTaskbar: true,
    alwaysOnTop: true,
    hasShadow: false,
    show: false,
    webPreferences: {
      preload: join(__dirname, '../preload/tray-menu.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })

  popupWin = win

  win.on('blur', () => {
    // Windows 11 taskbar/overflow handoff can emit a transient blur right as
    // the popup takes focus; ignore blurs inside the initial grace window.
    if (Date.now() - lastShownAt < BLUR_GRACE_MS) return
    hideTrayMenuPopup()
  })

  win.on('closed', () => {
    if (popupWin === win) {
      popupWin = null
      popupReady = false
      currentOnAction = null
    }
  })

  if (process.env.ELECTRON_RENDERER_URL) {
    void win.loadURL(`${process.env.ELECTRON_RENDERER_URL}/tray-menu.html`)
  } else {
    void win.loadFile(join(__dirname, '../renderer/tray-menu.html'))
  }

  return win
}

export function showTrayMenuPopup(request: TrayMenuPopupRequest): void {
  registerIpc()
  currentState = request.state
  currentOnAction = request.onAction

  const win = ensurePopupWindow(request.bounds)
  // On Windows, setBounds ignores size changes on non-resizable windows unless temporarily enabled.
  win.setResizable(true)
  win.setBounds(request.bounds)
  win.setResizable(false)
  // Keep above the Windows taskbar / system tray flyout
  win.setAlwaysOnTop(true, 'pop-up-menu')

  const reveal = () => {
    if (win.isDestroyed()) return
    if (currentState) {
      win.webContents.send(TRAY_MENU_CHANNELS.changed, currentState)
    }
    lastShownAt = Date.now()
    win.show()
    win.focus()
  }

  if (popupReady) {
    reveal()
  } else {
    win.once('ready-to-show', () => {
      popupReady = true
      reveal()
    })
  }
}

export function updateTrayMenuPopupState(state: TrayMenuState): void {
  currentState = state
  if (popupWin && !popupWin.isDestroyed() && popupReady) {
    popupWin.webContents.send(TRAY_MENU_CHANNELS.changed, state)
  }
}

export function closeTrayMenuPopup(): void {
  if (popupWin && !popupWin.isDestroyed()) {
    popupWin.destroy()
  }
  popupWin = null
  popupReady = false
  currentState = null
  currentOnAction = null
}
