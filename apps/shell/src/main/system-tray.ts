import { resolve } from 'node:path'
import { Menu, Tray, screen } from 'electron'
import type { MenuItemConstructorOptions, NativeImage, Point, Rectangle } from 'electron'
import type { Lang } from '@mifolio/i18n'
import { isRtlLang } from '@mifolio/i18n'
import { WHITEBOARD_NAME } from '../../../whiteboard/src/shared/name'
import type { FolderRoot, UiTheme } from '../shared/home-api'
import type {
  TrayMenuAction,
  TrayMenuLabels,
  TrayMenuState,
  TrayNewDocumentItem,
  TrayNewDocumentKind,
  TrayWorkspaceItem,
} from '../shared/tray-menu-api'
import { closeTrayMenuPopup, hideTrayMenuPopup, showTrayMenuPopup, updateTrayMenuPopupState } from './tray-menu-popup'
import { activeUiScale } from './ui-scale'

/** app-settings.json key: hide main window to system tray instead of exiting on window close */
export const CLOSE_TO_TRAY_KEY = 'closeToTray'

/** app-settings.json key: launch Mifolio automatically when signing in to the OS */
export const LAUNCH_AT_LOGIN_KEY = 'launchAtLogin'

/** CLI flag appended to OS login-item command so boot-time launches settle quietly into the tray */
export const AUTOSTART_ARG = '--autostart'

export interface TrayMenuIcons {
  docx?: NativeImage
  xlsx?: NativeImage
  pptx?: NativeImage
  pdf?: NativeImage
  md?: NativeImage
  html?: NativeImage
  whiteboard?: NativeImage
  home?: NativeImage
}

export interface TrayMenuActions {
  showWindow: () => void
  openHome: () => void
  newDocument: (kind: TrayNewDocumentKind) => void
  openLocalFile: () => void
  openWorkspace: (rootPath: string | null) => void
  addWorkspace: () => void
  revealWorkspaceInExplorer: (dirPath: string) => void
  toggleLaunchAtLogin: (enabled: boolean) => void
  openSettings: () => void
  checkForUpdates: () => void
  quit: () => void
}

export interface BuildTrayMenuInput {
  lang: Lang
  platform: NodeJS.Platform
  roots: readonly FolderRoot[]
  activeRootPath: string | null
  launchAtLoginSupported: boolean
  launchAtLogin: boolean
  icons?: TrayMenuIcons
  actions: TrayMenuActions
}

export interface SystemTrayDeps {
  icon: NativeImage
  appIconDataUrl: string
  platform?: NodeJS.Platform
  getLang: () => Lang
  getTheme: () => UiTheme
  getFolderRoots: () => FolderRoot[]
  getActiveRootPath: () => string | null
  getLaunchAtLogin: () => boolean
  launchAtLoginSupported: () => boolean
  getIcons: () => TrayMenuIcons
  actions: TrayMenuActions
}

export interface SystemTrayController {
  refresh: () => void
  destroy: () => void
  isActive: () => boolean
}

/** Windows and Linux use a system tray icon for background residency; macOS keeps native Dock behavior. */
export function supportsSystemTray(platform: NodeJS.Platform = process.platform): boolean {
  return platform === 'win32' || platform === 'linux'
}

/** Electron's app.setLoginItemSettings natively supports Windows and macOS. */
export function supportsLaunchAtLogin(platform: NodeJS.Platform = process.platform): boolean {
  return platform === 'win32' || platform === 'darwin'
}

/**
 * Default ON on Windows/Linux so closing the main window keeps Mifolio accessible
 * from the system tray ("Show hidden icons" on Windows). Explicitly setting
 * `closeToTray: false` restores immediate exit on window close.
 */
export function closeToTrayEnabled(
  settings: Record<string, unknown>,
  platform: NodeJS.Platform = process.platform,
): boolean {
  if (!supportsSystemTray(platform)) return false
  return settings[CLOSE_TO_TRAY_KEY] !== false
}

export function launchAtLoginEnabled(
  settings: Record<string, unknown>,
  platform: NodeJS.Platform = process.platform,
): boolean {
  if (!supportsLaunchAtLogin(platform)) return false
  return settings[LAUNCH_AT_LOGIN_KEY] === true
}

/**
 * When started automatically at OS login with no files to open, stay quietly
 * hidden in the system tray if close-to-tray is active.
 */
export function shouldStartHiddenInTray(
  argv: readonly string[],
  launchPathsCount: number,
  settings: Record<string, unknown>,
  platform: NodeJS.Platform = process.platform,
): boolean {
  return (
    argv.includes(AUTOSTART_ARG) &&
    launchPathsCount === 0 &&
    closeToTrayEnabled(settings, platform)
  )
}

export interface TrayMenuStrings extends TrayMenuLabels {
  tooltip: string
  newDoc: string
  newSheet: string
  newSlide: string
  newMarkdown: string
  newHtml: string
  newWhiteboard: string
  newPdf: string
  revealInExplorerWin: string
  revealInExplorerLinux: string
}

const EN_TRAY: TrayMenuStrings = {
  tooltip: 'Mifolio',
  showWindow: 'Show Mifolio',
  newDocument: 'New Document',
  newDoc: 'Docs',
  newSheet: 'Sheets',
  newSlide: 'Slides',
  newMarkdown: 'Markdown',
  newHtml: 'HTML',
  newWhiteboard: WHITEBOARD_NAME,
  newPdf: 'PDF',
  openLocalFile: 'Open Local File…',
  openWorkspace: 'Open Workspace',
  allWorkspaces: 'All Workspaces',
  defaultTag: 'Default',
  addWorkspace: 'Add Workspace…',
  revealInExplorer: 'Open Folder in Explorer',
  revealInExplorerWin: 'Open Folder in Explorer',
  revealInExplorerLinux: 'Open Folder in File Manager',
  openHome: 'Home',
  launchAtLogin: 'Launch at Startup',
  settings: 'Settings…',
  checkForUpdates: 'Check for Updates…',
  quit: 'Quit Mifolio',
}

const ZH_TRAY: TrayMenuStrings = {
  tooltip: 'Mifolio',
  showWindow: '显示 Mifolio',
  newDocument: '新建文档',
  newDoc: 'Docs',
  newSheet: 'Sheets',
  newSlide: 'Slides',
  newMarkdown: 'Markdown',
  newHtml: 'HTML',
  newWhiteboard: WHITEBOARD_NAME,
  newPdf: 'PDF',
  openLocalFile: '打开本地文件…',
  openWorkspace: '打开工作区',
  allWorkspaces: '全部工作区',
  defaultTag: '默认',
  addWorkspace: '添加工作区…',
  revealInExplorer: '在资源管理器中打开',
  revealInExplorerWin: '在资源管理器中打开',
  revealInExplorerLinux: '在文件管理器中打开',
  openHome: '回到首页',
  launchAtLogin: '开机自启动',
  settings: '设置…',
  checkForUpdates: '检查更新…',
  quit: '退出 Mifolio',
}

const ZH_TW_TRAY: TrayMenuStrings = {
  tooltip: 'Mifolio',
  showWindow: '顯示 Mifolio',
  newDocument: '新增文件',
  newDoc: 'Docs',
  newSheet: 'Sheets',
  newSlide: 'Slides',
  newMarkdown: 'Markdown',
  newHtml: 'HTML',
  newWhiteboard: WHITEBOARD_NAME,
  newPdf: 'PDF',
  openLocalFile: '開啟本機檔案…',
  openWorkspace: '開啟工作區',
  allWorkspaces: '全部工作區',
  defaultTag: '預設',
  addWorkspace: '新增工作區…',
  revealInExplorer: '在檔案總管中開啟',
  revealInExplorerWin: '在檔案總管中開啟',
  revealInExplorerLinux: '在檔案管理員中開啟',
  openHome: '回到首頁',
  launchAtLogin: '開機自動啟動',
  settings: '設定…',
  checkForUpdates: '檢查更新…',
  quit: '結束 Mifolio',
}

const JA_TRAY: TrayMenuStrings = {
  tooltip: 'Mifolio',
  showWindow: 'Mifolio を表示',
  newDocument: '新規ドキュメント',
  newDoc: 'Docs',
  newSheet: 'Sheets',
  newSlide: 'Slides',
  newMarkdown: 'Markdown',
  newHtml: 'HTML',
  newWhiteboard: WHITEBOARD_NAME,
  newPdf: 'PDF',
  openLocalFile: 'ローカルファイルを開く…',
  openWorkspace: 'ワークスペースを開く',
  allWorkspaces: 'すべてのワークスペース',
  defaultTag: '既定',
  addWorkspace: 'ワークスペースを追加…',
  revealInExplorer: 'エクスプローラーで開く',
  revealInExplorerWin: 'エクスプローラーで開く',
  revealInExplorerLinux: 'ファイルマネージャーで開く',
  openHome: 'ホーム',
  launchAtLogin: '起動時に自動開始',
  settings: '設定…',
  checkForUpdates: 'アップデートを確認…',
  quit: 'Mifolio を終了',
}

const KO_TRAY: TrayMenuStrings = {
  tooltip: 'Mifolio',
  showWindow: 'Mifolio 표시',
  newDocument: '새 문서',
  newDoc: 'Docs',
  newSheet: 'Sheets',
  newSlide: 'Slides',
  newMarkdown: 'Markdown',
  newHtml: 'HTML',
  newWhiteboard: WHITEBOARD_NAME,
  newPdf: 'PDF',
  openLocalFile: '로컬 파일 열기…',
  openWorkspace: '워크스페이스 열기',
  allWorkspaces: '모든 워크스페이스',
  defaultTag: '기본',
  addWorkspace: '워크스페이스 추가…',
  revealInExplorer: '탐색기에서 폴더 열기',
  revealInExplorerWin: '탐색기에서 폴더 열기',
  revealInExplorerLinux: '파일 관리자에서 폴더 열기',
  openHome: '홈',
  launchAtLogin: '시스템 시작 시 자동 실행',
  settings: '설정…',
  checkForUpdates: '업데이트 확인…',
  quit: 'Mifolio 종료',
}

const TRAY_LOCALE_TABLE: Partial<Record<Lang, TrayMenuStrings>> = {
  en: EN_TRAY,
  zh: ZH_TRAY,
  'zh-TW': ZH_TW_TRAY,
  ja: JA_TRAY,
  ko: KO_TRAY,
}

export function trayStringsFor(lang: Lang): TrayMenuStrings {
  return TRAY_LOCALE_TABLE[lang] ?? EN_TRAY
}

function samePath(
  a: string | null | undefined,
  b: string | null | undefined,
  platform: NodeJS.Platform,
): boolean {
  if (!a || !b) return false
  const ra = resolve(a)
  const rb = resolve(b)
  return platform === 'win32' ? ra.toLowerCase() === rb.toLowerCase() : ra === rb
}

/** Escape '&' so Windows native menus do not swallow it as an accelerator underline. */
function escapeMenuLabel(text: string): string {
  return text.replace(/&/g, '&&')
}

export const TRAY_MAIN_WIDTH = 164
export const TRAY_SUBMENU_WIDTH = 188
export const TRAY_SUBMENU_GAP = 5
export const TRAY_SHADOW_PAD = 10
export const TRAY_EDGE_MARGIN = 8

export interface TrayPopupLayoutInput {
  anchor: Point
  workArea: Rectangle
  mainHeight: number
  submenuHeight: number
  scale?: number
}

export interface TrayPopupLayout {
  bounds: Rectangle
  expandSide: 'left' | 'right'
  /** Vertical offset in CSS pixels from top of inner container to top of the main card. */
  mainTopOffset: number
}

/**
 * Pure geometry calculator for the Scheme-A custom tray popup window.
 * Houses both the main card (232px) and its floating submenu (up to 252px) in
 * a single transparent BrowserWindow so hovering across them never triggers a
 * cross-window focus blur on Windows.
 */
export function computeTrayPopupLayout(input: TrayPopupLayoutInput): TrayPopupLayout {
  const scale = input.scale && input.scale > 0 ? input.scale : 1
  const pad = Math.round(TRAY_SHADOW_PAD * scale)
  const mainW = Math.ceil(TRAY_MAIN_WIDTH * scale)
  const subW = Math.ceil(TRAY_SUBMENU_WIDTH * scale)
  const gap = Math.ceil(TRAY_SUBMENU_GAP * scale)
  const margin = Math.ceil(TRAY_EDGE_MARGIN * scale)

  const innerCssHeight = Math.max(input.mainHeight, input.submenuHeight)
  const mainTopOffset = Math.max(0, innerCssHeight - input.mainHeight)
  // Add a small rounding cushion so fractional UI scales (125% / 150%) never clip shadows or borders.
  const totalWidth = subW + gap + mainW + pad * 2 + 4
  const totalHeight = Math.ceil(innerCssHeight * scale) + pad * 2 + 4

  const work = input.workArea
  // If anchor is in the left half of the display (e.g. left-docked taskbar) and
  // lacks room on the left for the submenu, flip submenu expansion to the right.
  const spaceOnLeft = input.anchor.x - work.x
  const spaceOnRight = work.x + work.width - input.anchor.x
  const expandSide: 'left' | 'right' =
    spaceOnLeft < subW + gap + margin && spaceOnRight >= subW + gap + margin ? 'right' : 'left'

  let x: number
  if (expandSide === 'left') {
    // Align the main card's right edge near the tray anchor (clamped to workArea right - margin).
    const desiredMainRight = Math.min(work.x + work.width - margin, input.anchor.x + Math.round(mainW * 0.25))
    x = desiredMainRight - mainW - gap - subW - pad
  } else {
    // Main card sits on the left of the popup canvas, anchored near the cursor.
    const desiredMainLeft = Math.max(work.x + margin, input.anchor.x - Math.round(mainW * 0.25))
    x = desiredMainLeft - pad
  }

  const minX = work.x - pad + margin
  const maxX = work.x + work.width - totalWidth + pad - margin
  if (x > maxX) x = maxX
  if (x < minX) x = minX

  // Bottom-aligned above the taskbar when invoked near the bottom edge,
  // or top-aligned below a top taskbar.
  const distToBottom = work.y + work.height - input.anchor.y
  const distToTop = input.anchor.y - work.y
  let y: number
  if (distToTop < distToBottom && distToTop < 120) {
    y = work.y + margin - pad
  } else {
    const desiredBottom = Math.min(work.y + work.height - margin, input.anchor.y - margin)
    y = desiredBottom - (totalHeight - pad)
  }

  const minY = work.y - pad + margin
  const maxY = work.y + work.height - totalHeight + pad - margin
  if (y > maxY) y = maxY
  if (y < minY) y = minY

  return {
    bounds: {
      x: Math.round(x),
      y: Math.round(y),
      width: totalWidth,
      height: totalHeight,
    },
    expandSide,
    mainTopOffset,
  }
}

export function buildTrayPopupState(input: {
  nonce: number
  lang: Lang
  theme: UiTheme
  platform: NodeJS.Platform
  roots: readonly FolderRoot[]
  activeRootPath: string | null
  launchAtLoginSupported: boolean
  launchAtLogin: boolean
  appIconDataUrl: string
  expandSide: 'left' | 'right'
  mainTopOffset: number
}): TrayMenuState {
  const s = trayStringsFor(input.lang)
  const { roots, activeRootPath, platform } = input
  const newItems: TrayNewDocumentItem[] = [
    { kind: 'docx', label: s.newDoc, ext: '.docx' },
    { kind: 'xlsx', label: s.newSheet, ext: '.xlsx' },
    { kind: 'pptx', label: s.newSlide, ext: '.pptx' },
    { kind: 'md', label: s.newMarkdown, ext: '.md' },
    { kind: 'html', label: s.newHtml, ext: '.html' },
    { kind: 'whiteboard', label: s.newWhiteboard, ext: '.whiteboard' },
    { kind: 'pdf', label: s.newPdf, ext: '.pdf' },
  ]
  const workspaces: TrayWorkspaceItem[] = roots.map((root) => ({
    path: root.path,
    name: root.name,
    isDefault: !root.removable,
    checked:
      roots.length === 1
        ? activeRootPath === null || samePath(activeRootPath, root.path, platform)
        : samePath(activeRootPath, root.path, platform),
    readable: root.readable,
  }))
  const revealWorkspacePath =
    (activeRootPath &&
      roots.find((r) => samePath(r.path, activeRootPath, platform) && r.readable)?.path) ||
    roots.find((r) => r.readable)?.path ||
    null

  return {
    nonce: input.nonce,
    lang: input.lang,
    dir: isRtlLang(input.lang) ? 'rtl' : 'ltr',
    theme: input.theme,
    expandSide: input.expandSide,
    mainTopOffset: input.mainTopOffset,
    appIconDataUrl: input.appIconDataUrl,
    labels: {
      showWindow: s.showWindow,
      newDocument: s.newDocument,
      openLocalFile: s.openLocalFile,
      openWorkspace: s.openWorkspace,
      allWorkspaces: s.allWorkspaces,
      defaultTag: s.defaultTag,
      addWorkspace: s.addWorkspace,
      revealInExplorer:
        platform === 'win32' ? s.revealInExplorerWin : s.revealInExplorerLinux,
      openHome: s.openHome,
      launchAtLogin: s.launchAtLogin,
      settings: s.settings,
      checkForUpdates: s.checkForUpdates,
      quit: s.quit,
    },
    newItems,
    workspaces,
    showAllWorkspaces: roots.length > 1,
    allWorkspacesChecked: activeRootPath === null,
    revealWorkspacePath,
    launchAtLoginSupported: input.launchAtLoginSupported,
    launchAtLogin: input.launchAtLogin,
  }
}

/** Native menu builder (used on Linux where AppIndicator requires a DBus context menu). */
export function buildTrayMenuTemplate(input: BuildTrayMenuInput): MenuItemConstructorOptions[] {
  const s = trayStringsFor(input.lang)
  const { actions, icons, roots, activeRootPath, platform } = input

  const newSubmenu: MenuItemConstructorOptions[] = [
    {
      label: `${s.newDoc} (.docx)`,
      ...(icons?.docx ? { icon: icons.docx } : {}),
      click: () => actions.newDocument('docx'),
    },
    {
      label: `${s.newSheet} (.xlsx)`,
      ...(icons?.xlsx ? { icon: icons.xlsx } : {}),
      click: () => actions.newDocument('xlsx'),
    },
    {
      label: `${s.newSlide} (.pptx)`,
      ...(icons?.pptx ? { icon: icons.pptx } : {}),
      click: () => actions.newDocument('pptx'),
    },
    {
      label: `${s.newMarkdown} (.md)`,
      ...(icons?.md ? { icon: icons.md } : {}),
      click: () => actions.newDocument('md'),
    },
    {
      label: `${s.newHtml} (.html)`,
      ...(icons?.html ? { icon: icons.html } : {}),
      click: () => actions.newDocument('html'),
    },
    {
      label: `${s.newWhiteboard} (.whiteboard)`,
      ...(icons?.whiteboard ? { icon: icons.whiteboard } : {}),
      click: () => actions.newDocument('whiteboard'),
    },
    {
      label: `${s.newPdf} (.pdf)`,
      ...(icons?.pdf ? { icon: icons.pdf } : {}),
      click: () => actions.newDocument('pdf'),
    },
  ]

  const workspaceSubmenu: MenuItemConstructorOptions[] = []
  if (roots.length > 1) {
    workspaceSubmenu.push({
      label: s.allWorkspaces,
      type: 'checkbox',
      checked: activeRootPath === null,
      click: () => actions.openWorkspace(null),
    })
  }
  for (const root of roots) {
    const isDefault = !root.removable
    const rawName = isDefault ? `${root.name} (${s.defaultTag})` : root.name
    workspaceSubmenu.push({
      label: escapeMenuLabel(rawName),
      type: 'checkbox',
      checked:
        roots.length === 1
          ? activeRootPath === null || samePath(activeRootPath, root.path, platform)
          : samePath(activeRootPath, root.path, platform),
      enabled: root.readable,
      click: () => actions.openWorkspace(root.path),
    })
  }

  const revealTarget =
    (activeRootPath &&
      roots.find((r) => samePath(r.path, activeRootPath, platform) && r.readable)?.path) ||
    roots.find((r) => r.readable)?.path ||
    null

  if (workspaceSubmenu.length > 0) {
    workspaceSubmenu.push({ type: 'separator' })
  }
  workspaceSubmenu.push({
    label: s.addWorkspace,
    click: () => actions.addWorkspace(),
  })
  if (revealTarget) {
    workspaceSubmenu.push({
      label: platform === 'win32' ? s.revealInExplorerWin : s.revealInExplorerLinux,
      click: () => actions.revealWorkspaceInExplorer(revealTarget),
    })
  }

  return [
    {
      label: s.showWindow,
      click: () => actions.showWindow(),
    },
    { type: 'separator' },
    {
      label: s.newDocument,
      submenu: newSubmenu,
    },
    {
      label: s.openLocalFile,
      click: () => actions.openLocalFile(),
    },
    {
      label: s.openWorkspace,
      submenu: workspaceSubmenu,
    },
    {
      label: s.openHome,
      ...(icons?.home ? { icon: icons.home } : {}),
      click: () => actions.openHome(),
    },
    { type: 'separator' },
    ...(input.launchAtLoginSupported
      ? [
          {
            label: s.launchAtLogin,
            type: 'checkbox' as const,
            checked: input.launchAtLogin,
            click: (item: { checked: boolean }) => actions.toggleLaunchAtLogin(item.checked),
          },
        ]
      : []),
    {
      label: s.settings,
      click: () => actions.openSettings(),
    },
    {
      label: s.checkForUpdates,
      click: () => actions.checkForUpdates(),
    },
    { type: 'separator' },
    {
      label: s.quit,
      click: () => actions.quit(),
    },
  ]
}

function estimateMainMenuCssHeight(launchAtLoginSupported: boolean): number {
  // 10px card padding/border + rows * 24px + row/sep gaps + 3 separators * 7px + cushion
  const rows = launchAtLoginSupported ? 9 : 8
  const items = rows + 3
  return 10 + rows * 24 + (items - 1) * 1 + 3 * 7 + 8
}

function estimateSubmenuCssHeight(workspaceCount: number): number {
  // New document submenu: 10px padding/border + 7 rows * 25px + 6 * 1px + cushion = 197px
  const newSubH = 10 + 7 * 25 + 6 + 6
  // Workspace submenu: optional All + capped list (max 156px) + Add + Reveal + separators
  const listH = Math.min(156, workspaceCount * 24 + Math.max(0, workspaceCount - 1))
  const wsSubH = 10 + (workspaceCount > 1 ? 25 + 7 : 0) + listH + 2 * 25 + 7 + 10
  return Math.max(newSubH, wsSubH)
}

function resolveAnchorPoint(tray: Tray): Point {
  const cursor = screen.getCursorScreenPoint()
  try {
    const b = tray.getBounds()
    if (b.width > 0 && b.height > 0) {
      const cx = Math.round(b.x + b.width / 2)
      const cy = Math.round(b.y + b.height / 2)
      // When the icon lives inside Windows 11's "Show hidden icons" flyout,
      // tray.getBounds() may report a stale taskbar point far from the click.
      if (Math.hypot(cursor.x - cx, cursor.y - cy) <= 96) {
        return { x: cx, y: b.y }
      }
    }
  } catch {
    // Fall back to live cursor point
  }
  return cursor
}

export function createSystemTray(deps: SystemTrayDeps): SystemTrayController {
  const platform = deps.platform ?? process.platform
  let tray: Tray | null = new Tray(deps.icon)
  let popupNonce = 0
  let lastExpandSide: 'left' | 'right' = 'left'
  let lastMainTopOffset = 0

  const dispatchAction = (action: TrayMenuAction): void => {
    switch (action.type) {
      case 'show-window':
        deps.actions.showWindow()
        break
      case 'open-home':
        deps.actions.openHome()
        break
      case 'new-document':
        deps.actions.newDocument(action.kind)
        break
      case 'open-local-file':
        deps.actions.openLocalFile()
        break
      case 'open-workspace':
        deps.actions.openWorkspace(action.rootPath)
        break
      case 'add-workspace':
        deps.actions.addWorkspace()
        break
      case 'reveal-workspace':
        deps.actions.revealWorkspaceInExplorer(action.dirPath)
        break
      case 'toggle-launch-at-login':
        deps.actions.toggleLaunchAtLogin(action.enabled)
        break
      case 'open-settings':
        deps.actions.openSettings()
        break
      case 'check-for-updates':
        deps.actions.checkForUpdates()
        break
      case 'quit':
        deps.actions.quit()
        break
    }
  }

  const buildCurrentState = (nonce: number, expandSide: 'left' | 'right', mainTopOffset: number) =>
    buildTrayPopupState({
      nonce,
      lang: deps.getLang(),
      theme: deps.getTheme(),
      platform,
      roots: deps.getFolderRoots(),
      activeRootPath: deps.getActiveRootPath(),
      launchAtLoginSupported: deps.launchAtLoginSupported(),
      launchAtLogin: deps.getLaunchAtLogin(),
      appIconDataUrl: deps.appIconDataUrl,
      expandSide,
      mainTopOffset,
    })

  const refresh = (): void => {
    if (!tray || tray.isDestroyed()) return
    const lang = deps.getLang()
    tray.setToolTip(trayStringsFor(lang).tooltip)
    if (platform === 'win32') {
      // Keep an open Scheme-A popup synced if launchAtLogin / workspaces / theme changed.
      updateTrayMenuPopupState(buildCurrentState(popupNonce, lastExpandSide, lastMainTopOffset))
    } else {
      const template = buildTrayMenuTemplate({
        lang,
        platform,
        roots: deps.getFolderRoots(),
        activeRootPath: deps.getActiveRootPath(),
        launchAtLoginSupported: deps.launchAtLoginSupported(),
        launchAtLogin: deps.getLaunchAtLogin(),
        icons: deps.getIcons(),
        actions: deps.actions,
      })
      tray.setContextMenu(Menu.buildFromTemplate(template))
    }
  }

  tray.setToolTip(trayStringsFor(deps.getLang()).tooltip)

  // Left-click and double-click both reveal/focus the main window idempotently.
  tray.on('click', () => {
    hideTrayMenuPopup()
    deps.actions.showWindow()
  })
  tray.on('double-click', () => {
    hideTrayMenuPopup()
    deps.actions.showWindow()
  })

  if (platform === 'win32') {
    tray.on('right-click', () => {
      if (!tray || tray.isDestroyed()) return
      const anchor = resolveAnchorPoint(tray)
      const display = screen.getDisplayNearestPoint(anchor)
      const roots = deps.getFolderRoots()
      const layout = computeTrayPopupLayout({
        anchor,
        workArea: display.workArea,
        mainHeight: estimateMainMenuCssHeight(deps.launchAtLoginSupported()),
        submenuHeight: estimateSubmenuCssHeight(roots.length),
        scale: activeUiScale(),
      })
      lastExpandSide = layout.expandSide
      lastMainTopOffset = layout.mainTopOffset
      const state = buildCurrentState(++popupNonce, layout.expandSide, layout.mainTopOffset)
      showTrayMenuPopup({
        bounds: layout.bounds,
        state,
        onAction: dispatchAction,
      })
    })
  } else {
    refresh()
  }

  return {
    refresh,
    destroy: () => {
      closeTrayMenuPopup()
      if (tray && !tray.isDestroyed()) tray.destroy()
      tray = null
    },
    isActive: () => tray !== null && !tray.isDestroyed(),
  }
}
