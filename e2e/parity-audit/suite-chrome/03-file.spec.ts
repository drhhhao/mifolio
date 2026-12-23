/**
 * File workflow: default names, first Ctrl+S, F12 / Save As filters, Ctrl+P, Ctrl+W / Ctrl+F4 unsaved prompt,
 * Ctrl+N / Ctrl+O, File menu contents. Native dialogs are stubbed and recorded (never shown).
 * Writes results/suite-chrome/file.json
 */
import { test } from '@playwright/test'
import type { Page } from '@playwright/test'
import { readdirSync } from 'node:fs'
import { close, launch, newDoc, record, setDialogResponses, shot, takeDialogLog, type Kind, type Session } from './lib'

test.setTimeout(240_000)

async function tabs(s: Session): Promise<any[]> {
  return s.shell.evaluate(() =>
    Array.from(document.querySelectorAll<HTMLElement>('.tab-strip .tab-item')).map((t) => ({
      title: t.querySelector('.tab-title')?.textContent,
      aria: t.getAttribute('aria-label') || t.getAttribute('title'),
      active: t.classList.contains('active'),
      cls: t.className,
      dirty: !!t.querySelector('.tab-dirty, .is-dirty, .tab-modified, .dirty-dot'),
    })),
  )
}

async function visibleUi(page: Page): Promise<string[]> {
  return page.evaluate(() =>
    Array.from(
      document.querySelectorAll<HTMLElement>(
        '[role="dialog"], [role="menu"], .modal, .file-menu, .backstage, .print-dialog, .gs-form, .dialog',
      ),
    )
      .filter((e) => {
        const r = e.getBoundingClientRect()
        return r.width > 0 && r.height > 0
      })
      .map((e) => `${String(e.className).slice(0, 60)}: ${(e.innerText || '').replace(/\s+/g, ' ').slice(0, 1500)}`),
  )
}

async function typeSomething(page: Page, kind: Kind): Promise<void> {
  if (kind === 'docs') {
    await page.locator('.ProseMirror').click()
    await page.keyboard.type('季度报告 draft')
  } else if (kind === 'sheets') {
    const g = await page.evaluate(() => {
      for (const c of document.querySelectorAll('canvas')) {
        const r = c.getBoundingClientRect()
        if (r.width > 500 && r.height > 300) return { x: r.x, y: r.y }
      }
      return null
    })
    if (g) await page.mouse.click(g.x + 46 + 40, g.y + 24 + 10)
    await page.keyboard.type('123')
    await page.keyboard.press('Enter')
  } else {
    // add a slide (Ctrl+M) to make the deck dirty
    const b = await page.locator('.stage-wrap canvas').first().boundingBox()
    if (b) await page.mouse.click(b.x + 10, b.y + 10)
    await page.keyboard.press('Control+m')
  }
  await page.waitForTimeout(600)
}

for (const lang of ['zh-CN', 'en']) {
  test(`default names ${lang}`, async () => {
    const s = await launch(`names-${lang}`, lang)
    try {
      const out: any = {}
      for (const kind of ['docs', 'sheets', 'slides', 'docs'] as Kind[]) {
        const p = await newDoc(s, kind)
        out[`${kind}-${Object.keys(out).length}`] = {
          tabs: (await tabs(s)).filter((t) => t.active),
          docTitle: await p.title(),
          winTitle: await s.app.evaluate(({ BrowserWindow }) => BrowserWindow.getAllWindows()[0]?.getTitle()),
        }
      }
      record('file', `names-${lang}`, out)
    } finally {
      await close(s, `names-${lang}`)
    }
  })
}

for (const kind of ['docs', 'sheets', 'slides'] as Kind[]) {
  test(`file workflow ${kind}`, async () => {
    const s = await launch(`file-${kind}`, 'zh-CN')
    const out: any = {}
    try {
      const p = await newDoc(s, kind)
      await typeSomething(p, kind)
      out.dirtyTabs = await tabs(s)
      await takeDialogLog(s.app)

      // --- first Ctrl+S on an untitled document (save dialog would be cancelled)
      await setDialogResponses(s.app, { save: null, messageBox: 2 })
      await p.keyboard.press('Control+s')
      await p.waitForTimeout(1500)
      out.ctrlS = {
        dialogs: await takeDialogLog(s.app),
        ui: await visibleUi(p),
        scratchFiles: readdirSync(s.scratch),
        tabs: await tabs(s),
      }
      await shot(s.app, p, `file-${kind}-ctrlS`)
      await p.keyboard.press('Escape')

      // --- F12 (Save As) and Ctrl+Shift+S
      for (const key of ['F12', 'Control+Shift+s']) {
        await p.keyboard.press(key)
        await p.waitForTimeout(1200)
        out[key] = { dialogs: await takeDialogLog(s.app), ui: await visibleUi(p) }
        await shot(s.app, p, `file-${kind}-${key.replace(/\+/g, '')}`)
        await p.keyboard.press('Escape')
        await p.keyboard.press('Escape')
        await p.waitForTimeout(300)
      }

      // --- Ctrl+P
      await p.keyboard.press('Control+p')
      await p.waitForTimeout(2000)
      out.ctrlP = { dialogs: await takeDialogLog(s.app), ui: await visibleUi(p) }
      await shot(s.app, p, `file-${kind}-ctrlP`)
      await p.keyboard.press('Escape')
      await p.waitForTimeout(500)

      // --- Ctrl+O
      await p.keyboard.press('Control+o')
      await p.waitForTimeout(1200)
      out.ctrlO = { dialogs: await takeDialogLog(s.app), ui: await visibleUi(p) }
      await p.keyboard.press('Escape')

      // --- Ctrl+N
      const before = (await tabs(s)).length
      await p.keyboard.press('Control+n')
      await p.waitForTimeout(2500)
      const afterTabs = await tabs(s)
      out.ctrlN = { before, after: afterTabs.length, active: afterTabs.find((t) => t.active), dialogs: await takeDialogLog(s.app) }

      // back to our doc: click its shell tab (2nd item after home)
      await s.shell.locator('.tab-strip .tab-item').nth(1).click()
      await p.waitForTimeout(800)

      // --- Ctrl+W on a dirty doc -> prompt (answer Cancel = index 2)
      await setDialogResponses(s.app, { messageBox: 2, save: null })
      await p.keyboard.press('Control+w')
      await p.waitForTimeout(1500)
      out.ctrlW = { dialogs: await takeDialogLog(s.app), tabs: await tabs(s), ui: await visibleUi(p) }
      await p.keyboard.press('Escape')

      // --- Ctrl+F4
      await p.keyboard.press('Control+F4')
      await p.waitForTimeout(1500)
      out.ctrlF4 = { dialogs: await takeDialogLog(s.app), tabs: await tabs(s) }

      // --- shell tab close button
      const closeBtn = s.shell.locator('.tab-strip .tab-item').nth(1).locator('.tab-close')
      await closeBtn.click().catch(() => {})
      await p.waitForTimeout(1500)
      out.tabCloseBtn = { dialogs: await takeDialogLog(s.app), tabs: await tabs(s), ui: await visibleUi(p) }

      // --- File menu contents
      await p.evaluate(() => (document.querySelector('.ribbon-tab-file') as HTMLElement | null)?.click())
      await p.waitForTimeout(800)
      out.fileMenu = await visibleUi(p)
      out.fileMenuItems = await p.evaluate(() =>
        Array.from(document.querySelectorAll<HTMLElement>('.file-menu button, .file-menu [role="menuitem"], .backstage button'))
          .filter((b) => b.getBoundingClientRect().width > 0)
          .map((b) => (b.innerText || b.getAttribute('aria-label') || '').replace(/\s+/g, ' ').trim()),
      )
      await shot(s.app, p, `file-${kind}-filemenu`)
    } finally {
      record('file', kind, out)
      await close(s, `file-${kind}`)
    }
  })
}
