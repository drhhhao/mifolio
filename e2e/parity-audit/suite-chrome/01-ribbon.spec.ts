/**
 * Ribbon structure scrape: every main tab -> groups -> controls, in zh-CN and en.
 * Writes results/suite-chrome/ribbon-<lang>.json
 */
import { test } from '@playwright/test'
import { clickTab, close, launch, newDoc, record, scrapeBody, scrapeTabs, shot, type Kind } from './lib'

test.setTimeout(240_000)

for (const lang of ['zh-CN', 'en']) {
  test(`ribbon scrape ${lang}`, async () => {
    const s = await launch(`ribbon-${lang}`, lang)
    try {
      // hide the workspace sidebar and widen the window so groups do not collapse
      await s.app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0]?.setSize(2400, 1000))
      await s.shell.locator('.tab-sidebar-toggle-btn').click().catch(() => {})
      for (const kind of ['docs', 'sheets', 'slides'] as Kind[]) {
        const p = await newDoc(s, kind)
        await p.waitForTimeout(800)
        const tabs = await scrapeTabs(p)
        const out: any = { tabs, width: await p.evaluate(() => window.innerWidth), body: {} }
        for (const t of tabs) {
          await clickTab(p, t)
          out.body[t] = await scrapeBody(p)
        }
        // QAT + file tab + search
        out.qat = await p.evaluate(() =>
          Array.from(document.querySelectorAll<HTMLElement>('.gs-qat button')).map(
            (b) => b.getAttribute('aria-label') || b.getAttribute('title') || b.innerText,
          ),
        )
        out.fileTab = await p.evaluate(
          () => (document.querySelector('.ribbon-tab-file') as HTMLElement | null)?.innerText ?? null,
        )
        record(`ribbon-${lang}`, kind, out)
        const first = tabs[0]
        if (first) await clickTab(p, first)
        await shot(s.app, p, `ribbon-${lang}-${kind}`)
      }
    } finally {
      await close(s, `ribbon-${lang}`)
    }
  })
}
