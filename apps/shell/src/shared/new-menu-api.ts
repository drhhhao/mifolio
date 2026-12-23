import type { DocFamily } from '../renderer/src/file-badge'

export const NEW_MENU_CHANNELS = {
  getState: 'new-menu:get-state',
  changed: 'new-menu:changed',
  select: 'new-menu:select',
  dismiss: 'new-menu:dismiss',
} as const

export type NewMenuTheme = 'light' | 'dark' | 'system'

export interface NewMenuItem {
  id: string
  /** Document family for the animated folder icon, or 'open' for the browse tile. */
  kind: DocFamily | 'open'
  label: string
  /** Extension caption (e.g. '.docx') or shortcut hint (e.g. 'Ctrl+O'). */
  subtitle: string
}

export interface NewMenuState {
  /** Monotonic counter so the renderer resets focus/selection on each open. */
  nonce: number
  title: string
  lang: string
  dir: 'ltr' | 'rtl'
  theme: NewMenuTheme
  items: NewMenuItem[]
}

export interface NewMenuWindowApi {
  getState(): Promise<NewMenuState | null>
  select(id: string): void
  dismiss(): void
  onState(handler: (state: NewMenuState) => void): () => void
}
