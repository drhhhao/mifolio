import { describe, expect, it } from 'vitest'

import { tabKeyAction, type TabKeyInput } from '../src/main/tab-keys'

const key = (code: string, mods: Partial<TabKeyInput> = {}): TabKeyInput => ({
  type: 'keyDown',
  key: '',
  code,
  control: false,
  meta: false,
  shift: false,
  alt: false,
  ...mods,
})

describe('tabKeyAction', () => {
  it('moves between tabs with ⇧⌘] / ⇧⌘[ on the Mac, as Safari and Chrome do', () => {
    expect(tabKeyAction(key('BracketRight', { meta: true, shift: true }), true)).toBe('next')
    expect(tabKeyAction(key('BracketLeft', { meta: true, shift: true }), true)).toBe('previous')
    // ⌘] / ⌘[ without Shift stay with the documents (font size)
    expect(tabKeyAction(key('BracketRight', { meta: true }), true)).toBeNull()
  })

  it('leaves ⌃Tab on the Mac to the documents (a tab character in a Docs table)', () => {
    expect(tabKeyAction(key('Tab', { control: true }), true)).toBeNull()
    expect(tabKeyAction(key('F4', { control: true }), true)).toBeNull()
  })

  it("uses Office's window keys on Windows and Linux: Ctrl+F6, Ctrl+Shift+F6, Ctrl+Tab, Ctrl+F4", () => {
    expect(tabKeyAction(key('F6', { control: true }), false)).toBe('next')
    expect(tabKeyAction(key('F6', { control: true, shift: true }), false)).toBe('previous')
    expect(tabKeyAction(key('F6', { control: true }), false, 'docs')).toBe('next')
    expect(tabKeyAction(key('F6', { control: true, shift: true }), false, 'docs')).toBe('previous')
    expect(tabKeyAction(key('Tab', { control: true }), false)).toBe('next')
    expect(tabKeyAction(key('Tab', { control: true, shift: true }), false)).toBe('previous')
    expect(tabKeyAction(key('Tab', { control: true }), false, 'sheets')).toBe('next')
    expect(tabKeyAction(key('Tab', { control: true, shift: true }), false, 'slides')).toBe(
      'previous',
    )
    expect(tabKeyAction(key('F4', { control: true }), false)).toBe('close')
    // the Mac chord means nothing there, and Alt+F4 stays the system's
    expect(tabKeyAction(key('BracketRight', { control: true, shift: true }), false)).toBeNull()
    expect(tabKeyAction(key('F4', { alt: true }), false)).toBeNull()
  })

  it('passes Ctrl+Tab through to Docs on Windows and Linux so tables can insert tabs', () => {
    expect(tabKeyAction(key('Tab', { control: true }), false, 'docs')).toBeNull()
    expect(tabKeyAction(key('Tab', { control: true, shift: true }), false, 'docs')).toBeNull()
  })

  it('never intercepts F12-series shortcuts on any platform or tab kind', () => {
    for (const isMac of [false, true]) {
      for (const kind of [undefined, 'home', 'docs', 'sheets', 'slides']) {
        expect(tabKeyAction(key('F12'), isMac, kind)).toBeNull()
        expect(tabKeyAction(key('F12', { shift: true }), isMac, kind)).toBeNull()
        expect(tabKeyAction(key('F12', { control: true }), isMac, kind)).toBeNull()
        expect(tabKeyAction(key('F12', { control: true, shift: true }), isMac, kind)).toBeNull()
      }
    }
  })

  it('acts on the key going down only, and not with Win/Super or AltGr held', () => {
    expect(tabKeyAction(key('Tab', { control: true, type: 'keyUp' }), false)).toBeNull()
    expect(tabKeyAction(key('Tab', { control: true, meta: true }), false)).toBeNull()
    expect(tabKeyAction(key('Tab', { control: true, alt: true }), false)).toBeNull()
  })
})
