/**
 * Alt KeyTips: level-0 / level-1 badge maps for every tab, plus common Office multi-key sequences.
 * Writes results/suite-chrome/keytips.json
 */
import { test } from '@playwright/test'
import type { Page } from '@playwright/test'
import { close, launch, newDoc, record, scrapeTabs, shot, type Kind } from './lib'

test.setTimeout(240_000)

async function badges(page: Page): Promise<Array<[string, string]>> {
  return page.evaluate(() =>
    Array.from(document.querySelectorAll<HTMLElement>('[data-keytip]'))
      .filter((b) => !b.classList.contains('gs-keytip-badge--dimmed'))
      .map((b) => {
        let host: HTMLElement | null = b.parentElement
        let label = ''
        for (let i = 0; i < 4 && host && !label; i++) {
          label = (host.getAttribute('aria-label') || host.getAttribute('title') || '').trim()
          if (!label) {
            const txt = Array.from(host.childNodes)
              .filter((n) => n !== b)
              .map((n) => (n as HTMLElement).innerText ?? n.textContent ?? '')
              .join('')
              .trim()
            label = txt
          }
          host = host.parentElement
        }
        return [b.dataset.keytip ?? '', label.replace(/\s+/g, ' ').slice(0, 40)] as [string, string]
      }),
  )
}

async function focusContent(page: Page, kind: Kind): Promise<void> {
  if (kind === 'docs') await page.locator('.ProseMirror').click()
  if (kind === 'slides') {
    const b = await page.locator('.stage-wrap canvas').first().boundingBox()
    if (b) await page.mouse.click(b.x + 20, b.y + 20)
  }
  if (kind === 'sheets') {
    const g = await page.evaluate(() => {
      for (const c of document.querySelectorAll('canvas')) {
        const r = c.getBoundingClientRect()
        if (r.width > 500 && r.height > 300) return { x: r.x, y: r.y }
      }
      return null
    })
    if (g) await page.mouse.click(g.x + 46 + 40, g.y + 24 + 10)
  }
  await page.waitForTimeout(250)
}

async function openUi(page: Page): Promise<string[]> {
  return page.evaluate(() =>
    Array.from(
      document.querySelectorAll<HTMLElement>(
        '[role="menu"], [role="dialog"], [role="listbox"], .layout-menu, .gs-dd, .menu-popover, .dropdown, .modal, .dialog, .rb-menu, .ribbon-menu, .file-menu, .backstage, .popover',
      ),
    )
      .filter((e) => {
        const r = e.getBoundingClientRect()
        return r.width > 0 && r.height > 0 && getComputedStyle(e).visibility !== 'hidden'
      })
      .map((e) => `${e.className || e.getAttribute('role')}: ${(e.innerText || '').replace(/\s+/g, ' ').slice(0, 80)}`),
  )
}

async function seq(page: Page, keys: string[]): Promise<any> {
  const steps: any[] = []
  for (const k of keys) {
    await page.keyboard.press(k)
    await page.waitForTimeout(250)
    steps.push({ key: k, badges: (await badges(page)).map((b) => b[0]).slice(0, 60) })
  }
  return { steps, openUi: await openUi(page), active: await page.evaluate(() => {
    const a = document.activeElement as HTMLElement | null
    return a ? `${a.tagName}.${a.className}`.slice(0, 80) + ` ${a.getAttribute('aria-label') ?? ''}` : null
  }) }
}

async function sheetState(page: Page): Promise<any> {
  return page.evaluate(() => {
    const api = (window as any).__mifolioDebug?.univerAPI
    const wb = api?.getActiveWorkbook()
    const sh = wb?.getActiveSheet()
    if (!sh) return null
    const r = sh.getRange('A1')
    let style: any = null
    try {
      style = r.getCellStyleData?.() ?? null
    } catch {}
    let freeze: any = null
    try {
      freeze = sh.getFreeze?.()
    } catch {}
    let merges: any = null
    try {
      merges = sh.getMergedRanges?.().map((m: any) => m.getA1Notation())
    } catch {}
    let colW: any = null
    try {
      colW = sh.getColumnWidth?.(0)
    } catch {}
    const sel = wb.getActiveRange?.()?.getA1Notation?.()
    return {
      a1: r.getValue(),
      b1: sh.getRange('B1').getValue(),
      style: style && { bd: style.bd, ht: style.ht },
      freeze,
      merges,
      colW,
      sel,
      editing: !!document.querySelector('.univer-editor-container, [data-u-comp="editor"]:focus-within'),
    }
  })
}

for (const kind of ['docs', 'sheets', 'slides'] as Kind[]) {
  test(`keytips map ${kind}`, async () => {
    const s = await launch(`kt-${kind}`, 'zh-CN')
    try {
      const p = await newDoc(s, kind)
      await focusContent(p, kind)
      await p.keyboard.press('Alt')
      await p.waitForTimeout(300)
      const level0 = await badges(p)
      await shot(s.app, p, `keytips-${kind}-l0`)
      await p.keyboard.press('Escape')
      await p.keyboard.press('Escape')
      const tabs = await scrapeTabs(p)
      const level1: Record<string, any> = {}
      // derive the tab letter from the level-0 map by label
      for (const t of tabs) {
        const hit = level0.find((b) => b[1] === t)
        if (!hit) {
          level1[t] = { tip: null }
          continue
        }
        await focusContent(p, kind)
        await p.keyboard.press('Alt')
        await p.waitForTimeout(200)
        for (const ch of hit[0]) await p.keyboard.press(ch)
        await p.waitForTimeout(300)
        level1[t] = { tip: hit[0], items: await badges(p) }
        if (t === tabs[0]) await shot(s.app, p, `keytips-${kind}-l1-home`)
        await p.keyboard.press('Escape')
        await p.keyboard.press('Escape')
        await p.keyboard.press('Escape')
        await p.waitForTimeout(200)
      }
      record('keytips', `${kind}-map`, { level0, level1 })
    } finally {
      await close(s, `kt-${kind}`)
    }
  })
}

test('keytips sequences sheets', async () => {
  const s = await launch('kt-seq-sheets', 'zh-CN')
  try {
    const p = await newDoc(s, 'sheets')
    const out: any = {}
    const reset = async () => {
      await p.keyboard.press('Escape')
      await p.keyboard.press('Escape')
      await p.keyboard.press('Escape')
      await focusContent(p, 'sheets')
    }
    await focusContent(p, 'sheets')
    await p.keyboard.type('Hello world long text')
    await p.keyboard.press('Enter')
    await focusContent(p, 'sheets')
    for (const [name, keys] of [
      ['Alt H B (borders)', ['Alt', 'h', 'b']],
      ['Alt H O I (autofit col)', ['Alt', 'h', 'o', 'i']],
      ['Alt H M C (merge center)', ['Alt', 'h', 'm', 'c']],
      ['Alt N T (table)', ['Alt', 'n', 't']],
      ['Alt W F F (freeze panes)', ['Alt', 'w', 'f', 'f']],
      ['Alt H F S (font size)', ['Alt', 'h', 'f', 's']],
      ['Alt H 1 (bold)', ['Alt', 'h', '1']],
      ['Alt A T (filter)', ['Alt', 'a', 't']],
      ['Alt F (file)', ['Alt', 'f']],
      ['Alt Q (search, chord)', ['Alt+q']],
    ] as Array<[string, string[]]>) {
      await reset()
      if (name.startsWith('Alt H M')) {
        await p.keyboard.press('Shift+ArrowRight')
      }
      const before = await sheetState(p)
      const r = await seq(p, keys)
      await p.waitForTimeout(300)
      const after = await sheetState(p)
      out[name] = { before, ...r, after }
      await shot(s.app, p, `kt-seq-sheets-${name.split(' (')[0]!.replace(/\s+/g, '')}`)
      // undo any effect so the next sequence starts clean
      await p.keyboard.press('Escape')
      await p.keyboard.press('Escape')
      if (!name.startsWith('Alt F') && !name.startsWith('Alt Q')) {
        await focusContent(p, 'sheets')
      }
    }
    record('keytips', 'sheets-seq', out)
  } finally {
    await close(s, 'kt-seq-sheets')
  }
})

test('keytips sequences docs+slides', async () => {
  const s = await launch('kt-seq-ds', 'zh-CN')
  try {
    const out: any = {}
    const d = await newDoc(s, 'docs')
    await focusContent(d, 'docs')
    await d.keyboard.type('Keytip text')
    await d.keyboard.press('Control+a')
    for (const [name, keys] of [
      ['Alt H 1 (bold)', ['Alt', 'h', '1']],
      ['Alt N T (table)', ['Alt', 'n', 't']],
      ['Alt H F F (font name)', ['Alt', 'h', 'f', 'f']],
      ['Alt P O (orientation)', ['Alt', 'p', 'o']],
      ['Alt R C (new comment)', ['Alt', 'r', 'c']],
      ['Alt W Q (zoom)', ['Alt', 'w', 'q']],
      ['Alt H L (styles)', ['Alt', 'h', 'l']],
      ['Alt Q (search, chord)', ['Alt+q']],
    ] as Array<[string, string[]]>) {
      await d.keyboard.press('Escape')
      await d.keyboard.press('Escape')
      await focusContent(d, 'docs')
      await d.keyboard.press('Control+a')
      const htmlBefore = await d.evaluate(() => document.querySelector('.ProseMirror')?.innerHTML.slice(0, 300))
      const r = await seq(d, keys)
      const htmlAfter = await d.evaluate(() => document.querySelector('.ProseMirror')?.innerHTML.slice(0, 300))
      out[`docs ${name}`] = { ...r, htmlBefore, htmlAfter }
      await shot(s.app, d, `kt-seq-docs-${name.split(' (')[0]!.replace(/\s+/g, '')}`)
      await d.keyboard.press('Escape')
      await d.keyboard.press('Escape')
      if (name.startsWith('Alt H 1')) await d.keyboard.press('Control+z')
    }
    const sl = await newDoc(s, 'slides')
    for (const [name, keys] of [
      ['Alt H I (new slide)', ['Alt', 'h', 'i']],
      ['Alt N T (table)', ['Alt', 'n', 't']],
      ['Alt G (design)', ['Alt', 'g']],
      ['Alt H S H (shapes)', ['Alt', 'h', 's', 'h']],
      ['Alt W L (normal view?)', ['Alt', 'w', 'l']],
    ] as Array<[string, string[]]>) {
      await sl.keyboard.press('Escape')
      await sl.keyboard.press('Escape')
      await focusContent(sl, 'slides')
      const before = await sl.evaluate(() => (window as any).slidesApi?.getRenderSlides?.()?.length ?? null)
      const r = await seq(sl, keys)
      const after = await sl.evaluate(() => (window as any).slidesApi?.getRenderSlides?.()?.length ?? null)
      out[`slides ${name}`] = { ...r, slidesBefore: before, slidesAfter: after }
      await shot(s.app, sl, `kt-seq-slides-${name.split(' (')[0]!.replace(/\s+/g, '')}`)
    }
    record('keytips', 'docs-slides-seq', out)
  } finally {
    await close(s, 'kt-seq-ds')
  }
})
