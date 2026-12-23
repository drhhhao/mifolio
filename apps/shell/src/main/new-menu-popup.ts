import { join } from 'node:path'
import { BrowserWindow, ipcMain, screen } from 'electron'
import type { NewMenuItem, NewMenuState, NewMenuTheme } from '../shared/new-menu-api'
import { NEW_MENU_CHANNELS } from '../shared/new-menu-api'
import { activeUiScale } from './ui-scale'

/**
 * Reusable frameless transparent popup for the "+" and sidebar "New File"
 * menus. Because editor tabs render in sibling WebContentsViews that sit above
 * the shell DOM, a child BrowserWindow is required so the animated Layout-A
 * folder grid floats cleanly over any active editor and dismisses on blur.
 */

const CARD_WIDTH = 320
const SHADOW_PAD = 14
const CARD_PADDING_V = 20
const HEADER_HEIGHT = 24
const ROW_HEIGHT = 54
const ROW_GAP = 4
const ANCHOR_OFFSET_Y = 4
const TOGGLE_DEBOUNCE_MS = 220

export interface NewMenuPopupRequest {
  parent: BrowserWindow
  /** Client coordinates relative to parent's content area. */
  x?: number
  y?: number
  /** Identifies the trigger button so clicking it again cleanly toggles closed. */
  sourceKey: string
  title: string
  lang: string
  dir: 'ltr' | 'rtl'
  theme: NewMenuTheme
  items: NewMenuItem[]
  onSelect: (id: string) => void
}

let popupWin: BrowserWindow | null = null
let popupParentId: number | null = null
let popupReady = false
let currentState: NewMenuState | null = null
let currentOnSelect: ((id: string) => void) | null = null
let currentSourceKey: string | null = null
let lastHiddenAt = 0
let lastHiddenSource: string | null = null
let nonceSeq = 0
let ipcRegistered = false

function isPopupFrame(wcId: number): boolean {
  return popupWin !== null && !popupWin.isDestroyed() && popupWin.webContents.id === wcId
}

function hidePopup(): void {
  if (!popupWin || popupWin.isDestroyed()) return
  if (popupWin.isVisible()) {
    lastHiddenAt = Date.now()
    lastHiddenSource = currentSourceKey
    popupWin.hide()
  }
  currentOnSelect = null
}

function registerIpc(): void {
  if (ipcRegistered) return
  ipcRegistered = true

  ipcMain.handle(NEW_MENU_CHANNELS.getState, (event) =>
    isPopupFrame(event.sender.id) ? currentState : null,
  )

  ipcMain.handle(NEW_MENU_CHANNELS.select, (event, id: unknown) => {
    if (!isPopupFrame(event.sender.id) || typeof id !== 'string') return
    const handler = currentOnSelect
    hidePopup()
    handler?.(id)
  })

  ipcMain.handle(NEW_MENU_CHANNELS.dismiss, (event) => {
    if (!isPopupFrame(event.sender.id)) return
    hidePopup()
  })
}

function computeWindowSize(itemCount: number): { width: number; height: number } {
  const rows = Math.max(1, Math.ceil(itemCount / 2))
  const cardHeight = CARD_PADDING_V + HEADER_HEIGHT + rows * ROW_HEIGHT + (rows - 1) * ROW_GAP + 2
  // the card is authored in CSS px and the popup carries the interface zoom
  const scale = activeUiScale()
  return {
    width: Math.ceil((CARD_WIDTH + SHADOW_PAD * 2) * scale),
    height: Math.ceil((cardHeight + SHADOW_PAD * 2) * scale),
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

  // Align the card's leading edge with the trigger button, compensated for shadow padding.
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
    // Flip above the anchor when there is not enough room below.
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
      preload: join(__dirname, '../preload/new-menu.js'),
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })

  popupWin = win

  win.on('blur', () => {
    hidePopup()
  })

  win.on('closed', () => {
    if (popupWin === win) {
      popupWin = null
      popupParentId = null
      popupReady = false
      currentOnSelect = null
    }
  })

  parent.once('closed', () => {
    if (popupWin === win && !win.isDestroyed()) {
      win.destroy()
    }
  })

  if (process.env.ELECTRON_RENDERER_URL) {
    void win.loadURL(`${process.env.ELECTRON_RENDERER_URL}/new-menu.html`)
  } else {
    void win.loadFile(join(__dirname, '../renderer/new-menu.html'))
  }

  return win
}

export function showNewMenuPopup(request: NewMenuPopupRequest): void {
  if (request.parent.isDestroyed()) return
  registerIpc()

  // Clicking the same trigger while visible (or right after blur hid it) acts as a toggle.
  if (popupWin && !popupWin.isDestroyed() && popupWin.isVisible()) {
    const sameTrigger = currentSourceKey === request.sourceKey
    hidePopup()
    if (sameTrigger) return
  } else if (
    lastHiddenSource === request.sourceKey &&
    Date.now() - lastHiddenAt < TOGGLE_DEBOUNCE_MS
  ) {
    lastHiddenSource = null
    return
  }

  const size = computeWindowSize(request.items.length)
  const pos = computeWindowPosition(
    request.parent,
    request.x,
    request.y,
    size.width,
    size.height,
    request.dir,
  )

  currentSourceKey = request.sourceKey
  currentOnSelect = request.onSelect
  currentState = {
    nonce: ++nonceSeq,
    title: request.title,
    lang: request.lang,
    dir: request.dir,
    theme: request.theme,
    items: request.items,
  }

  const win = ensurePopupWindow(request.parent, size.width, size.height)
  win.setBounds({ x: pos.x, y: pos.y, width: size.width, height: size.height })

  const reveal = () => {
    if (win.isDestroyed()) return
    if (currentState) {
      win.webContents.send(NEW_MENU_CHANNELS.changed, currentState)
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

export function closeNewMenuPopup(): void {
  if (popupWin && !popupWin.isDestroyed()) {
    popupWin.destroy()
  }
  popupWin = null
  popupParentId = null
  popupReady = false
  currentState = null
  currentOnSelect = null
}
