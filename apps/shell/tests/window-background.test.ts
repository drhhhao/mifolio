import { readFileSync } from 'node:fs'
import { resolve } from 'node:path'

import { describe, expect, it } from 'vitest'

import { shellWindowBackground } from '../src/main/window-background'

const tokens = readFileSync(resolve(__dirname, '../../../packages/ui/src/tokens.css'), 'utf8')

function bgHomeIn(selector: string): string | undefined {
  return new RegExp(`${selector}\\s*\\{[^}]*?--bg-home:\\s*(#[0-9a-fA-F]{3,8})\\s*;`).exec(
    tokens,
  )?.[1]
}

describe('shellWindowBackground', () => {
  it('picks the dark or light home canvas', () => {
    expect(shellWindowBackground(true)).toBe('#101216')
    expect(shellWindowBackground(false)).toBe('#faf8f3')
  })

  it('matches --bg-home in tokens.css for both themes', () => {
    expect(bgHomeIn(':root')?.toLowerCase()).toBe(shellWindowBackground(false))
    expect(bgHomeIn("\\[data-theme='dark'\\]")?.toLowerCase()).toBe(shellWindowBackground(true))
  })
})
