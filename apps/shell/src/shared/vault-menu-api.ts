export type VaultMenuTheme = 'light' | 'dark' | 'system'

export interface VaultMenuItem {
  /** Unique identifier (normalized root path). */
  id: string
  /** Absolute path to the workspace root folder. */
  rootPath: string
  /** Display name of the workspace. */
  label: string
  /** Optional secondary tag, e.g. "Default" / "默认". */
  badge?: string
  /** Whether this workspace is currently selected. */
  checked: boolean
  /** Whether this workspace can be removed. */
  removable: boolean
}

export interface VaultMenuState {
  nonce: number
  lang: string
  dir: 'ltr' | 'rtl'
  theme: VaultMenuTheme
  allLabel: string
  allChecked: boolean
  addLabel: string
  moreTooltip: string
  items: VaultMenuItem[]
}

export interface VaultMenuContextRequest {
  /** Target workspace root path, or null for the "All Workspaces" entry. */
  rootPath: string | null
  /** Client coordinates inside the vault menu popup window. */
  x: number
  y: number
}

export interface VaultMenuWindowApi {
  getState(): Promise<VaultMenuState | null>
  selectRoot(rootPath: string | null): void
  addRoot(): void
  openContextMenu(request: VaultMenuContextRequest): void
  dismiss(): void
  onState(handler: (state: VaultMenuState) => void): () => void
  onContextClosed(handler: () => void): () => void
}

export const VAULT_MENU_CHANNELS = {
  getState: 'vault-menu:get-state',
  changed: 'vault-menu:changed',
  selectRoot: 'vault-menu:select-root',
  addRoot: 'vault-menu:add-root',
  contextMenu: 'vault-menu:context-menu',
  contextClosed: 'vault-menu:context-closed',
  dismiss: 'vault-menu:dismiss',
} as const
