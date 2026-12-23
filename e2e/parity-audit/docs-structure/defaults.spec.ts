/**
 * Parity audit: what a new blank document is (styles, page, tab stop, theme) in the zh and
 * en UI, what the style gallery lists, and the view state a new window opens with.
 * The saved blank file is read back with Word COM against a new Word document.
 */
import { test } from '@playwright/test'
import JSZip from 'jszip'
import { copyFileSync, readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { RESULTS, openBlank, snap, writeJson } from './kit'

test.setTimeout(240_000)

for (const lang of ['zh', 'en']) {
  test(`new blank document (${lang})`, async () => {
    const s = await openBlank(lang)
    const p = s.page
    const log: Record<string, unknown> = {}
    try {
      await p.waitForTimeout(1500)
      log.view = await p.evaluate(() => {
        const vis = (sel: string) => {
          const el = document.querySelector(sel) as HTMLElement | null
          if (!el) return null
          const r = el.getBoundingClientRect()
          return r.width > 0 && r.height > 0
        }
        return {
          ruler: vis('.ruler, .h-ruler, [data-ruler]'),
          navPane: vis('.nav-pane, .navigation-pane, [data-pane="navigation"]'),
          zoomText: Array.from(document.querySelectorAll('button, span'))
            .map((e) => e.textContent?.trim() ?? '')
            .filter((t) => /^\d{2,3}%$/.test(t))
            .slice(0, 3),
          pages: document.querySelectorAll('.doc-page').length,
          styleCards: Array.from(document.querySelectorAll('.style-card-label')).map((e) => e.textContent?.trim()),
        }
      })
      await p.keyboard.type('Hello world')
      await p.waitForTimeout(500)
      await p.evaluate(() => (window as any).__aidocs.save())
      let file = ''
      for (let i = 0; i < 60 && !file; i++) {
        await p.waitForTimeout(500)
        file = readdirSync(s.dir).find((f) => f.endsWith('.docx')) ?? ''
      }
      await p.waitForTimeout(1000)
      log.file = file
      if (file) {
        const target = join(RESULTS, `blank-${lang}.docx`)
        copyFileSync(join(s.dir, file), target)
        const zip = await JSZip.loadAsync(readFileSync(target))
        const styles = (await zip.file('word/styles.xml')?.async('string')) ?? ''
        const docXml = (await zip.file('word/document.xml')?.async('string')) ?? ''
        const settings = (await zip.file('word/settings.xml')?.async('string')) ?? ''
        log.docDefaults = /<w:docDefaults>[\s\S]*?<\/w:docDefaults>/.exec(styles)?.[0]
        log.sectPr = /<w:sectPr[\s\S]*?<\/w:sectPr>/.exec(docXml)?.[0]
        log.defaultTab = /<w:defaultTabStop[^>]*>/.exec(settings)?.[0]
        log.styleNames = [...styles.matchAll(/<w:style [^>]*w:styleId="([^"]+)"[^>]*>\s*<w:name w:val="([^"]+)"/g)].map((m) => `${m[1]}=${m[2]}`)
        log.heading1 = /<w:style [^>]*w:styleId="Heading1"[\s\S]*?<\/w:style>/.exec(styles)?.[0]
        log.title = /<w:style [^>]*w:styleId="Title"[\s\S]*?<\/w:style>/.exec(styles)?.[0]
      }
      // the Styles gallery dropdown, when there is one
      const more = p.locator('[data-ribbon-body] button[aria-label*="Styles"], [data-ribbon-body] button[aria-label*="样式"]').first()
      if (await more.count()) {
        await more.click().catch(() => {})
        await p.waitForTimeout(600)
        log.galleryCards = await p.evaluate(() =>
          Array.from(document.querySelectorAll('.style-gallery-menu .style-card-label, .style-card-label')).map((e) => e.textContent?.trim()),
        )
        await p.keyboard.press('Escape')
      }
      await snap(s, `blank-${lang}.png`)
    } finally {
      writeJson(`blank-${lang}.json`, log)
      await s.close()
    }
  })
}
