/**
 * File workflow through the native menu accelerators (silent windows never receive native accelerators,
 * so the menu item bound to the key is clicked the way the key would). Records menu tree, save / save-as /
 * open dialog options, close-unsaved prompt.
 * Writes results/suite-chrome/menu-file.json
 */
import { test } from '@playwright/test'
import type { Page } from '@playwright/test'
import { existsSync, readdirSync } from 'node:fs'
import { close, launch, menuAccel, menuDump, newDoc, record, setDialogResponses, takeDialogLog, type Kind, type Session } from './lib'

test.setTimeout(240_000)

async function tabs(s: Session): Promise<any[]> {
  return s.shell.evaluate(() =>
    Array.from(document.querySelectorAll<HTMLElement>('.tab-strip .tab-item')).map((t) => ({
      title: t.querySelector('.tab-title')?.textContent,
      tip: t.getAttribute('aria-label'),
      active: t.classList.contains('active'),
      html: t.innerHTML.includes('dirty') || t.innerHTML.includes('modified') ? 'has-dirty-marker' : '',
    })),
  )
}

async function makeDirty(page: Page, kind: Kind): Promise<void> {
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
    const b = await page.locator('.stage-wrap canvas').first().boundingBox()
    if (b) await page.mouse.click(b.x + 10, b.y + 10)
    await page.keyboard.press('Control+m')
  }
  await page.waitForTimeout(800)
}

for (const kind of ['docs', 'sheets', 'slides'] as Kind[]) {
  test(`menu file workflow ${kind}`, async () => {
    const s = await launch(`mf-${kind}`, 'zh-CN')
    const out: any = {}
    try {
      const p = await newDoc(s, kind)
      await makeDirty(p, kind)
      out.menu = await menuDump(s.app)
      out.tabsDirty = await tabs(s)
      out.titleDirty = await p.title()
      await takeDialogLog(s.app)

      // first save of an untitled doc; if a save dialog appears it is cancelled
      await setDialogResponses(s.app, { save: null, messageBox: 2 })
      out.ctrlS = { item: await menuAccel(s.app, 'CmdOrCtrl+S') }
      await p.waitForTimeout(2000)
      Object.assign(out.ctrlS, { dialogs: await takeDialogLog(s.app), scratch: readdirSync(s.scratch), tabs: await tabs(s) })
      const tip = (out.ctrlS.tabs as any[]).find((t) => t.active)?.tip as string | undefined
      const savedPath = tip?.split('\n')[1]
      out.ctrlS.savedPathExists = savedPath ? existsSync(savedPath) : null

      for (const a of ['CmdOrCtrl+Shift+S', 'F12', 'CmdOrCtrl+O', 'CmdOrCtrl+P', 'CmdOrCtrl+F12', 'CmdOrCtrl+F2', 'CmdOrCtrl+F1', 'CmdOrCtrl+F6', 'CmdOrCtrl+Tab', 'Alt+F4']) {
        const item = await menuAccel(s.app, a)
        await p.waitForTimeout(1500)
        out[a] = { item, dialogs: await takeDialogLog(s.app) }
        await p.keyboard.press('Escape')
        await p.keyboard.press('Escape')
      }

      // make dirty again then close via the Ctrl+W menu item; prompt answered Cancel (2)
      await makeDirty(p, kind)
      await setDialogResponses(s.app, { save: null, messageBox: 2 })
      out.ctrlW = { item: await menuAccel(s.app, 'CmdOrCtrl+W') }
      await p.waitForTimeout(1500)
      Object.assign(out.ctrlW, { dialogs: await takeDialogLog(s.app), tabs: await tabs(s) })

      // close with "Save" (0) on the dirty doc: what happens for a doc that already has a path
      await setDialogResponses(s.app, { save: null, messageBox: 1 })
      const n0 = (await tabs(s)).length
      const tabClose = s.shell.locator('.tab-strip .tab-item.active .tab-close')
      await tabClose.click().catch(() => {})
      await s.shell.waitForTimeout(1500)
      out.closeDontSave = { dialogs: await takeDialogLog(s.app), before: n0, after: (await tabs(s)).length }

      // Ctrl+N from this editor: which document type does it create?
      out.ctrlN = { item: await menuAccel(s.app, 'CmdOrCtrl+N') }
      await s.shell.waitForTimeout(2500)
      out.ctrlN.tabs = await tabs(s)
    } finally {
      record('menu-file', kind, out)
      await close(s, `mf-${kind}`)
    }
  })
}
