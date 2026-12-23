/**
 * Keys that move between the shell's tabs and close one, per platform.
 *
 * - macOS: Cmd+Shift+] / Cmd+Shift+[ for the next / previous tab, as in Safari
 *   and Chrome. Ctrl+Tab stays with the documents: in a Docs table it types a
 *   tab character.
 * - Windows and Linux: Ctrl+F6 / Ctrl+Shift+F6 (Office's keys for switching
 *   document windows) work across all tabs. Ctrl+Tab / Ctrl+Shift+Tab also
 *   switch tabs except when a Docs tab is active, where Ctrl+Tab is passed
 *   through to the editor so it can insert a tab character inside tables.
 *   Ctrl+F4 closes the active tab/window. Ctrl+W closes through each app's
 *   menu. F12-series shortcuts are never intercepted here.
 *
 * Handled in the main process before the page or the menu sees the key, so
 * no editor's own binding of the same chord can run as well.
 */

export type TabKeyAction = 'next' | 'previous' | 'close'

/** the parts of Electron's `Input` the decision reads */
export interface TabKeyInput {
  readonly type: string
  readonly key: string
  readonly code: string
  readonly control: boolean
  readonly meta: boolean
  readonly shift: boolean
  readonly alt: boolean
}

export function tabKeyAction(
  input: TabKeyInput,
  isMac: boolean,
  activeKind?: string,
): TabKeyAction | null {
  if (input.type !== 'keyDown' || input.alt) return null
  if (isMac) {
    if (!input.meta || input.control || !input.shift) return null
    if (input.code === 'BracketRight') return 'next'
    if (input.code === 'BracketLeft') return 'previous'
    return null
  }
  if (!input.control || input.meta) return null
  if (input.code === 'F6') return input.shift ? 'previous' : 'next'
  if (input.code === 'Tab') {
    if (activeKind === 'docs') return null
    return input.shift ? 'previous' : 'next'
  }
  if (input.code === 'F4' && !input.shift) return 'close'
  return null
}
