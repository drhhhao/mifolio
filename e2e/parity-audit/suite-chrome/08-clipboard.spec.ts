/**
 * Cross-app clipboard: copy a Sheets range, paste into Docs and Slides (default paste).
 * The user's clipboard (text/html/rtf/image) is saved first and restored at the end.
 * Writes results/suite-chrome/clipboard.json
 */
import { test } from '@playwright/test'
import type { Page } from '@playwright/test'
import { close, launch, newDoc, record, shot, type Session } from './lib'

test.setTimeout(240_000)

async function wcOf(s: Session, page: Page, op: 'copy' | 'paste'): Promise<void> {
  const url = await page.evaluate(() => window.location.href)
  await s.app.evaluate(({ webContents }, a) => {
    const wc = webContents.getAllWebContents().find((w) => !w.isDestroyed() && w.getURL() === a.url)
    if (a.op === 'copy') wc?.copy()
    else wc?.paste()
  }, { url, op })
  await page.waitForTimeout(1200)
}

test('sheets range -> docs / slides', async () => {
  const s = await launch('clip')
  const out: any = {}
  // save the user's clipboard
  const saved = await s.app.evaluate(({ clipboard }) => ({
    formats: clipboard.availableFormats(),
    text: clipboard.readText(),
    html: clipboard.readHTML(),
    rtf: clipboard.readRTF(),
    image: clipboard.readImage().isEmpty() ? null : clipboard.readImage().toPNG().toString('base64'),
  }))
  out.savedFormats = saved.formats
  try {
    const sh = await newDoc(s, 'sheets')
    await sh.evaluate(() => {
      const api = (window as any).__mifolioDebug.univerAPI
      const ws = api.getActiveWorkbook().getActiveSheet()
      ws.getRange('A1:B3').setValues([
        ['名称', '数量'],
        ['苹果', 12],
        ['香蕉', 3.5],
      ])
      ws.getRange('A1:B1').setFontWeight('bold')
      ws.getRange('A1:B1').setBackgroundColor('#FFFF00')
      try {
        ws.getRange('B3').setNumberFormat('0.00')
      } catch {}
      api.getActiveWorkbook().setActiveRange?.(ws.getRange('A1:B3'))
      ws.getRange('A1:B3').activate?.()
    })
    await sh.waitForTimeout(500)
    const g = await sh.evaluate(() => {
      for (const c of document.querySelectorAll('canvas')) {
        const r = c.getBoundingClientRect()
        if (r.width > 500 && r.height > 300) return { x: r.x, y: r.y }
      }
      return null
    })
    await sh.mouse.click(g!.x + 46 + 30, g!.y + 24 + 10)
    await sh.keyboard.press('Shift+ArrowRight')
    await sh.keyboard.press('Shift+ArrowDown')
    await sh.keyboard.press('Shift+ArrowDown')
    await sh.waitForTimeout(300)
    out.selection = await sh.evaluate(() => (window as any).__mifolioDebug.univerAPI.getActiveWorkbook().getActiveRange()?.getA1Notation())
    await sh.keyboard.press('Control+c')
    await sh.waitForTimeout(1200)
    out.afterCopy = await s.app.evaluate(({ clipboard }) => ({
      formats: clipboard.availableFormats(),
      text: clipboard.readText(),
      html: clipboard.readHTML().slice(0, 2500),
    }))
    // Docs
    const d = await newDoc(s, 'docs')
    await d.locator('.ProseMirror').click()
    await d.keyboard.press('Control+v')
    await d.waitForTimeout(1200)
    out.docs = await d.evaluate(() => {
      const pm = document.querySelector('.ProseMirror') as HTMLElement
      const t = pm.querySelector('table')
      return {
        hasTable: !!t,
        rows: t?.querySelectorAll('tr').length ?? 0,
        cols: t?.querySelector('tr')?.children.length ?? 0,
        b3: t?.querySelectorAll('tr')[2]?.children[1]?.textContent ?? null,
        a1Bold: !!t?.querySelector('tr td strong, tr th strong, tr td b') || (t ? getComputedStyle(t.querySelector('td,th') as HTMLElement).fontWeight : null),
        a1Bg: t ? getComputedStyle(t.querySelector('td,th') as HTMLElement).backgroundColor : null,
        html: pm.innerHTML.slice(0, 1500),
      }
    })
    await shot(s.app, d, 'clip-docs')
    // Slides
    const sl = await newDoc(s, 'slides')
    const st = (await sl.locator('.stage-wrap .konvajs-content').boundingBox())!
    await sl.mouse.click(st.x + 5, st.y + 5)
    await sl.keyboard.press('Control+v')
    await sl.waitForTimeout(1200)
    out.slides = await sl.evaluate(async () => {
      const slides = await (window as any).slidesApi.getRenderSlides()
      return (slides?.[0]?.nodes ?? [])
        .filter((n: any) => !n.decoration)
        .map((n: any) => ({ type: n.type, name: n.name, text: n.text?.lines?.map((l: any) => l.runs.map((r: any) => r.text).join('')).join('|'), rows: n.table?.rows?.length, cols: n.table?.columns?.length ?? n.table?.cols?.length }))
    })
    await shot(s.app, sl, 'clip-slides')
  } finally {
    // restore the user's clipboard
    out.restore = await s.app
      .evaluate(({ clipboard, nativeImage }, sv) => {
        clipboard.clear()
        const data: any = {}
        if (sv.text) data.text = sv.text
        if (sv.html) data.html = sv.html
        if (sv.rtf) data.rtf = sv.rtf
        if (sv.image) data.image = nativeImage.createFromBuffer(Buffer.from(sv.image, 'base64'))
        if (Object.keys(data).length) clipboard.write(data)
        return { formats: clipboard.availableFormats(), textSame: clipboard.readText() === sv.text }
      }, saved)
      .catch((e) => String(e))
    record('clipboard', 'mifolio', out)
    await close(s, 'clip')
  }
})
