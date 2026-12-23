export type TrayMenuTheme = 'light' | 'dark' | 'system'

export type TrayNewDocumentKind =
  | 'docx'
  | 'xlsx'
  | 'pptx'
  | 'md'
  | 'html'
  | 'whiteboard'
  | 'pdf'

export interface TrayNewDocumentItem {
  kind: TrayNewDocumentKind
  label: string
  ext: string
}

export interface TrayWorkspaceItem {
  path: string
  name: string
  isDefault: boolean
  checked: boolean
  readable: boolean
}

export interface TrayMenuLabels {
  showWindow: string
  newDocument: string
  openLocalFile: string
  openWorkspace: string
  allWorkspaces: string
  defaultTag: string
  addWorkspace: string
  revealInExplorer: string
  openHome: string
  launchAtLogin: string
  settings: string
  checkForUpdates: string
  quit: string
}

export interface TrayMenuState {
  nonce: number
  lang: string
  dir: 'ltr' | 'rtl'
  theme: TrayMenuTheme
  /** Which side of the main menu card submenus open on (left near right edge, right near left edge). */
  expandSide: 'left' | 'right'
  /** Pixel offset from top of popup shell to top of the main menu card (keeps card anchored near taskbar). */
  mainTopOffset: number
  /** Data URL of Mifolio's app icon shown in the top "Show Mifolio" row. */
  appIconDataUrl: string
  labels: TrayMenuLabels
  newItems: TrayNewDocumentItem[]
  workspaces: TrayWorkspaceItem[]
  showAllWorkspaces: boolean
  allWorkspacesChecked: boolean
  revealWorkspacePath: string | null
  launchAtLoginSupported: boolean
  launchAtLogin: boolean
}

export type TrayMenuAction =
  | { type: 'show-window' }
  | { type: 'open-home' }
  | { type: 'new-document'; kind: TrayNewDocumentKind }
  | { type: 'open-local-file' }
  | { type: 'open-workspace'; rootPath: string | null }
  | { type: 'add-workspace' }
  | { type: 'reveal-workspace'; dirPath: string }
  | { type: 'toggle-launch-at-login'; enabled: boolean }
  | { type: 'open-settings' }
  | { type: 'check-for-updates' }
  | { type: 'quit' }

export const TRAY_MENU_CHANNELS = {
  getState: 'tray-menu:get-state',
  changed: 'tray-menu:changed',
  action: 'tray-menu:action',
  dismiss: 'tray-menu:dismiss',
} as const

export interface TrayMenuWindowApi {
  getState(): Promise<TrayMenuState | null>
  runAction(action: TrayMenuAction): Promise<void>
  dismiss(): void
  onState(handler: (state: TrayMenuState) => void): () => void
}
