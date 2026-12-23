/** Parity audit: zoom steps (Ctrl+wheel, zoom in/out), view switching keys (Ctrl+Alt+O/N/P), ruler toggle. */
import { test, type Page } from '@playwright/test'
import { join } from 'node:path'
import { FIXTURES, command, openCopy, place, writeJson } from './kit'

test.setTimeout(240_000)

const zoomText = (p: Page) =>
  p.evaluate(() => {
    const t = Array.from(document.querySelectorAll('.status-bar *, .statusbar *, footer *'))
      .map((e) => (e as HTMLElement).innerText?.trim() ?? '')
      .find((x) => /^\d{1,3}%$/.test(x))
    return t ?? null
  })

const viewState = (p: Page) =>
  p.evaluate(() => ({
    body: document.body.className.slice(0, 200),
    root: (document.querySelector('.doc-scroll, .doc-canvas, .editor-shell, main') as HTMLElement | null)?.className.slice(0, 200) ?? null,
    outline: !!document.querySelector('.outline-view, [data-view="outline"], .view-outline'),
    draft: !!document.querySelector('.draft-view, [data-view="draft"], .view-draft'),
    pages: document.querySelectorAll('.doc-page').length,
    ribbonTabs: Array.from(document.querySelectorAll('.ribbon-tab')).map((t) => t.textContent).join(','),
  }))

test('zoom and views', async () => {
  const s = await openCopy(join(FIXTURES, 'refs-fixture.docx'), 'view.docx', 'en')
  await s.page.waitForTimeout(2000)
  const p = s.page
  const log: Record<string, unknown> = {}
  try {
    await place(p, 'R1 body', 'end')
    await command(s.app, 'zoom-set', '100')
    await p.waitForTimeout(400)
    log.start = await zoomText(p)
    const box = await p.locator('.doc-page').first().boundingBox()
    const seq: unknown[] = []
    if (box) {
      await p.mouse.move(box.x + 200, box.y + 200)
      await p.keyboard.down('Control')
      for (let i = 0; i < 3; i++) {
        await p.mouse.wheel(0, -100)
        await p.waitForTimeout(400)
        seq.push(await zoomText(p))
      }
      for (let i = 0; i < 5; i++) {
        await p.mouse.wheel(0, 100)
        await p.waitForTimeout(400)
        seq.push(await zoomText(p))
      }
      await p.keyboard.up('Control')
    }
    log.ctrlWheel = seq
    await command(s.app, 'zoom-set', '105')
    await p.waitForTimeout(300)
    await command(s.app, 'zoom-in')
    await p.waitForTimeout(300)
    const a = await zoomText(p)
    await command(s.app, 'zoom-set', '105')
    await command(s.app, 'zoom-out')
    await p.waitForTimeout(300)
    log.from105 = { in: a, out: await zoomText(p) }
    await command(s.app, 'zoom-set', '5')
    await p.waitForTimeout(300)
    log.min = await zoomText(p)
    await command(s.app, 'zoom-set', '900')
    await p.waitForTimeout(300)
    log.max = await zoomText(p)
    await command(s.app, 'zoom-set', '100')
    await place(p, 'R1 body', 'end')
    log.print = await viewState(p)
    await p.keyboard.press('Control+Alt+KeyO')
    await p.waitForTimeout(800)
    log.ctrlAltO = await viewState(p)
    await p.keyboard.press('Control+Alt+KeyN')
    await p.waitForTimeout(800)
    log.ctrlAltN = await viewState(p)
    await p.keyboard.press('Control+Alt+KeyP')
    await p.waitForTimeout(800)
    log.ctrlAltP = await viewState(p)
  } finally {
    writeJson('view-mifolio.json', log)
    await s.close()
  }
})
