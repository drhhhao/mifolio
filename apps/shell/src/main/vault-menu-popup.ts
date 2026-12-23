import { join } from 'node:path'
import { BrowserWindow, Menu, ipcMain, screen } from 'electron'
import type { MenuItemConstructorOptions } from 'electron'
import type {
  VaultMenuContextRequest,
  VaultMenuItem,
  VaultMenuState,
  VaultMenuTheme,
} from '../shared/vault-menu-api'
import { VAULT_MENU_CHANNELS } from '../shared/vault-menu-api'
import { activeUiScale } from './ui-scale'

/**
 * Frameless transparent popup for the sidebar workspace switcher.
 * Unlike a native Electron Menu, this HTML popup supports right-clicking
 * (and clicking the per-row "..." button) on any workspace item to open its
 * management context menu (reveal, refresh, new folder, remove, etc.), while
 * floating cleanly above sibling editor WebContentsViews.
 */

const CARD_WIDTH = 264
const SHADOW_PAD = 12
const CARD_PADDING_V = 12
const ROW_HEIGHT = 32
const ROW_GAP = 2
const SEP_HEIGHT = 9
const MAX_LIST_HEIGHT = 320
const ANCHOR_OFFSET_Y = 2
const TOGGLE_DEBOUNCE_MS = 220

export interface VaultMenuPopupRequest {
  parent: BrowserWindow
  /** Client coordinates relative to parent's content area. */
  x?: number
  y?: number
  lang: string
  dir: 'ltr' | 'rtl'
  theme: VaultMenuTheme
  allLabel: string
  allChecked: boolean
  addLabel: string
  moreTooltip: string
  items: VaultMenuItem[]
  onSelectRoot: (rootPath: string | null) => void
  onAddRoot: () => void
  buildContextMenu: (
    rootPath: string | null,
    onActionDispatched: () => void,
  ) => MenuItemConstructorOptions[]
}

let popupWin: BrowserWindow | null = null
let popupParentId: number | null = null
let popupReady = false
let contextMenuOpen = false
let currentState: VaultMenuState | null = null
let currentRequest: VaultMenuPopupRequest | null = null
let lastHiddenAt = 0
let nonceSeq = 0
let ipcRegistered = false

function isPopupFrame(wcId: number): boolean {
  return popupWin !== null && !popupWin.isDestroyed() && popupWin.webContents.id === wcId
}

function hidePopup(): void {
  if (!popupWin || popupWin.isDestroyed()) return
  if (popupWin.isVisible()) {
    lastHiddenAt = Date.now()
    popupWin.hide()
  }
  contextMenuOpen = false
  currentRequest = null
}

function registerIpc(): void {
  if (ipcRegistered) return
  ipcRegistered = true

  ipcMain.handle(VAULT_MENU_CHANNELS.getState, (event) =>
    isPopupFrame(event.sender.id) ? currentState : null,
  )

  ipcMain.handle(VAULT_MENU_CHANNELS.selectRoot, (event, rootPath: unknown) => {
    if (!isPopupFrame(event.sender.id)) return
    if (rootPath !== null && typeof rootPath !== 'string') return
    const req = currentRequest
    hidePopup()
    req?.onSelectRoot(rootPath)
  })

  ipcMain.handle(VAULT_MENU_CHANNELS.addRoot, (event) => {
    if (!isPopupFrame(event.sender.id)) return
    const req = currentRequest
    hidePopup()
    req?.onAddRoot()
  })

  ipcMain.handle(VAULT_MENU_CHANNELS.contextMenu, (event, raw: unknown) => {
    if (!isPopupFrame(event.sender.id) || !raw || typeof raw !== 'object') return
    const win = popupWin
    const req = currentRequest
    if (!win || win.isDestroyed() || !req) return

    const payload = raw as VaultMenuContextRequest
    const rootPath =
      typeof payload.rootPath === 'string' && payload.rootPath ? payload.rootPath : null
    const coords =
      typeof payload.x === 'number' &&
      typeof payload.y === 'number' &&
      Number.isFinite(payload.x) &&
      Number.isFinite(payload.y)
        ? { x: Math.round(payload.x), y: Math.round(payload.y) }
        : {}

    let actionDispatched = false
    const template = req.buildContextMenu(rootPath, () => {
      actionDispatched = true
      hidePopup()
    })

    contextMenuOpen = true
    Menu.buildFromTemplate(template).popup({
      window: win,
      ...coords,
      callback: () => {
        contextMenuOpen = false
        if (win.isDestroyed()) return
        win.webContents.send(VAULT_MENU_CHANNELS.contextClosed)
        if (actionDispatched) return
        // If dismissal came from clicking outside the vault popup, close it too;
        // if focus returned to the vault popup (e.g. Escape), keep it open.
        setTimeout(() => {
          if (!contextMenuOpen && !win.isDestroyed() && win.isVisible() && !win.isFocused()) {
            hidePopup()
          }
        }, 60)
      },
    })
  })

  ipcMain.handle(VAULT_MENU_CHANNELS.dismiss, (event) => {
    if (!isPopupFrame(event.sender.id)) return
    hidePopup()
  })
}

export function computeVaultPopupSize(itemCount: number): { width: number; height: number } {
  const listHeight =
    itemCount > 0 ? Math.min(MAX_LIST_HEIGHT, itemCount * ROW_HEIGHT + (itemCount - 1) * 1) : 0
  const separators = itemCount > 0 ? 2 : 1
  const cardHeight =
    CARD_PADDING_V +
    ROW_HEIGHT + // "All Workspaces"
    ROW_HEIGHT + // "Add Local Folder..."
    listHeight +
    separators * SEP_HEIGHT +
    (separators + 2) * ROW_GAP +
    4
  return {
    width: CARD_WIDTH + SHADOW_PAD * 2,
    height: cardHeight + SHADOW_PAD * 2,
  }
}

function computeWindowPosition(
  parent: BrowserWindow,
  x: number | undefined,
  y: number | undefined,
  width: number,
  height: number,
  dir: 'ltr' | 'rtl',
): { x: number; y: number } {
  const content = parent.getContentBounds()
  const display = screen.getDisplayMatching(content)
  const work = display.workArea

  const clientX = typeof x === 'number' && Number.isFinite(x) ? x : 24
  const clientY = typeof y === 'number' && Number.isFinite(y) ? y : 40
  const scale = activeUiScale()
  const pad = Math.round(SHADOW_PAD * scale)

  let winX =
    dir === 'rtl'
      ? Math.round(content.x + clientX - CARD_WIDTH * scale - pad)
      : Math.round(content.x + clientX - pad)
  let winY = Math.round(content.y + clientY + ANCHOR_OFFSET_Y * scale - pad)

  const minX = work.x - pad + 8
  const maxX = work.x + work.width - width + pad - 8
  if (winX > maxX) winX = maxX
  if (winX < minX) winX = minX

  const maxY = work.y + work.height - height + pad - 8
  if (winY > maxY) {
    winY = Math.round(content.y + clientY - height + pad - 4)
  }
  const minY = work.y - pad + 8
  if (winY < minY) winY = minY

  return { x: winX, y: winY }
}

function ensurePopupWindow(parent: BrowserWindow, width: number, height: number): BrowserWindow {
  if (popupWin && !popupWin.isDestroyed() && popupParentId === parent.id) {
    return popupWin
  }

  if (popupWin && !popupWin.isDestroyed()) {
    popupWin.destroy()
  }

  popupReady = false
  popupParentId = parent.id

  const win = new BrowserWindow({
    width,
    height,
    parent,
    frame: false,
    transparent: true,
    backgroundColor: '#00000000',
    resizable: false,
    movable: false,
    minimizable: false,
    maximizable: false,
    fullscreenable: false,
    skipTaskbar: true,
    hasShadow: false,
    show: false,
    webPreferences: {
      preload: join(__dirname, '../preload/vault-menu.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })

  popupWin = win

  win.on('blur', () => {
    if (!contextMenuOpen) {
      hidePopup()
    }
  })

  win.on('closed', () => {
    if (popupWin === win) {
      popupWin = null
      popupParentId = null
      popupReady = false
      contextMenuOpen = false
      currentRequest = null
    }
  })

  parent.once('closed', () => {
    if (popupWin === win && !win.isDestroyed()) {
      win.destroy()
    }
  })

  if (process.env.ELECTRON_RENDERER_URL) {
    void win.loadURL(`${process.env.ELECTRON_RENDERER_URL}/vault-menu.html`)
  } else {
    void win.loadFile(join(__dirname, '../renderer/vault-menu.html'))
  }

  return win
}

export function showVaultMenuPopup(request: VaultMenuPopupRequest): void {
  if (request.parent.isDestroyed()) return
  registerIpc()

  // Clicking the trigger while visible (or right after blur hid it) toggles closed.
  if (popupWin && !popupWin.isDestroyed() && popupWin.isVisible()) {
    hidePopup()
    return
  }
  if (Date.now() - lastHiddenAt < TOGGLE_DEBOUNCE_MS) {
    return
  }

  // the card is authored in CSS px and the popup carries the interface zoom
  const scale = activeUiScale()
  const card = computeVaultPopupSize(request.items.length)
  const size = { width: Math.ceil(card.width * scale), height: Math.ceil(card.height * scale) }
  const pos = computeWindowPosition(
    request.parent,
    request.x,
    request.y,
    size.width,
    size.height,
    request.dir,
  )

  currentRequest = request
  currentState = {
    nonce: ++nonceSeq,
    lang: request.lang,
    dir: request.dir,
    theme: request.theme,
    allLabel: request.allLabel,
    allChecked: request.allChecked,
    addLabel: request.addLabel,
    moreTooltip: request.moreTooltip,
    items: request.items,
  }

  const win = ensurePopupWindow(request.parent, size.width, size.height)
  win.setBounds({ x: pos.x, y: pos.y, width: size.width, height: size.height })

  const reveal = () => {
    if (win.isDestroyed()) return
    if (currentState) {
      win.webContents.send(VAULT_MENU_CHANNELS.changed, currentState)
    }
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

export function closeVaultMenuPopup(): void {
  if (popupWin && !popupWin.isDestroyed()) {
    popupWin.destroy()
  }
  popupWin = null
  popupParentId = null
  popupReady = false
  contextMenuOpen = false
  currentState = null
  currentRequest = null
}
