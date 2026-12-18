import { readFileSync, readdirSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { describe, expect, it } from 'vitest'

const here = dirname(fileURLToPath(import.meta.url))
const read = (rel: string) => readFileSync(join(here, '..', rel), 'utf8')

const ribbonSrc = read('src/renderer/components/Ribbon.tsx')
const sharedSrc = read('src/renderer/components/ribbon-shared.tsx')
const appSrc = read('src/renderer/App.tsx')

/**
 * The ribbon's naming entry, wired end to end.
 *
 * A rendering test would be vacuous here — jsdom applies no stylesheet and the
 * ribbon is a thousand-prop component — so this pins the wiring the way the
 * other slides ribbon test does: the File menu carries a button, the button
 * reaches the naming action, and every language can label it.
 */
describe('built-in AI file naming is offloaded from the slides ribbon', () => {
  it('the File menu omits the Name with AI button', () => {
    expect(ribbonSrc).not.toContain('onNameWithAi')
    expect(ribbonSrc).not.toContain("t('aiNameFile')")
  })

  it('the ribbon props omit onNameWithAi', () => {
    expect(sharedSrc).not.toMatch(/onNameWithAi:/)
  })

  it('the app omits the Name with AI wiring', () => {
    expect(appSrc).not.toMatch(/onNameWithAi=/)
  })

  it('every language keeps the i18n key intact', () => {
    const dir = join(here, '..', 'src', 'renderer', 'i18n', 'ribbon')
    const files = readdirSync(dir).filter((f) => f.endsWith('.ts'))
    expect(files.length).toBeGreaterThan(0)
    for (const file of files) {
      expect(read(`src/renderer/i18n/ribbon/${file}`), file).toMatch(/aiNameFile:/)
    }
  })
})
