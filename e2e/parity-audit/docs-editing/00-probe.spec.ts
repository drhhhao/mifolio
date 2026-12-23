import { test } from '@playwright/test'
import { writeFileSync, mkdirSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl } from '../../helpers'

const OUT = resolve(__dirname, '../results/docs-editing')

test('probe schema and menu accelerators', async () => {
  test.setTimeout(120_000)
  mkdirSync(OUT, { recursive: true })
  const launched = await launchShell({ onboardingSeen: true, videoDir: 'pa-docs-editing', env: { MIFOLIO_E2E_SILENT: '1' } })
  const { app, page } = launched
  try {
    await page.locator('.quick-card').first().click()
    const ed = await waitForPageWithUrl(app, '://docs/')
    await ed.locator('.doc-page[contenteditable="true"]').waitFor({ timeout: 30_000 })
    await ed.locator('.doc-page[contenteditable="true"]').click()
    await ed.keyboard.type('Hello world')
    const info = await ed.evaluate(() => {
      const e = (window as any).__aidocs.editor
      return {
        nodes: Object.keys(e.schema.nodes),
        marks: Object.keys(e.schema.marks),
        doc: e.state.doc.toJSON(),
        sel: e.state.selection.toJSON(),
        cmds: Object.keys(e.commands).length,
        hasSetContent: typeof e.commands.setContent,
        ext: e.extensionManager.extensions.map((x: any) => x.name),
      }
    })
    const menu = await app.evaluate(({ Menu }) => {
      const out: any[] = []
      const walk = (items: any[], path: string) => {
        for (const it of items) {
          const p = path ? path + ' > ' + it.label : it.label
          if (it.accelerator) out.push({ path: p, acc: it.accelerator, id: it.id, enabled: it.enabled })
          if (it.submenu) walk(it.submenu.items, p)
        }
      }
      walk(Menu.getApplicationMenu()?.items ?? [], '')
      return out
    })
    writeFileSync(join(OUT, 'probe.json'), JSON.stringify({ info, menu }, null, 1))
  } finally {
    await closeAndSaveVideo(launched, 'pa-docs-editing-probe')
  }
})
