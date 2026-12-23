import type { TabKind } from '../shared/tabs-api'
import type { TabKeyInput } from './tab-keys'

export type NewDocumentActionKind =
  | 'docs'
  | 'sheets'
  | 'slides'
  | 'markdown'
  | 'html'
  | 'whiteboard'
  | 'pdf'

/**
 * Determine which kind of new document Ctrl+N / Cmd+N should create for the
 * currently active tab. Document tabs create another document of the same
 * kind; Home and Help default to Docs.
 */
export function newDocumentKindForTab(activeKind: TabKind | undefined): NewDocumentActionKind {
  switch (activeKind) {
    case 'sheets':
    case 'slides':
    case 'markdown':
    case 'html':
    case 'whiteboard':
    case 'pdf':
    case 'docs':
      return activeKind
    default:
      return 'docs'
  }
}

/** True when `input` is a plain Ctrl+N (Windows/Linux) or Cmd+N (macOS) keyDown. */
export function isNewShortcutInput(input: TabKeyInput, isMac: boolean): boolean {
  if (input.type !== 'keyDown' || input.alt || input.shift) return false
  const primary = isMac ? input.meta && !input.control : input.control && !input.meta
  if (!primary) return false
  return input.code === 'KeyN' || input.key.toLowerCase() === 'n'
}

const NEW_ACCELERATOR_RE = /^(CmdOrCtrl|CommandOrControl|Ctrl|Control|Cmd|Command)\+N$/i

export function isNewMenuAccelerator(accelerator: string | null | undefined): boolean {
  return typeof accelerator === 'string' && NEW_ACCELERATOR_RE.test(accelerator.trim())
}

interface MenuItemLike {
  readonly accelerator?: string | null
  readonly submenu?: { readonly items: readonly MenuItemLike[] } | null
}

/** True when any top-level menu submenu already binds Ctrl+N / Cmd+N. */
export function menuHasNewAccelerator(items: readonly MenuItemLike[] | undefined): boolean {
  if (!items) return false
  return items.some((top) =>
    top.submenu?.items.some((item) => isNewMenuAccelerator(item.accelerator)),
  )
}
