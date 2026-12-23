import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { execFileSync } from 'node:child_process'
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import JSZip from 'jszip'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from '../../../helpers'

const TEMP_ROOT = 'C:\\Users\\Administrator\\AppData\\Local\\Temp\\parity\\verify-phase2\\slides'
const SHOTS_DIR = join(TEMP_ROOT, 'shots')
const RESULTS_FILE = join(TEMP_ROOT, 'results.json')
const COM_SCRIPT = join(TEMP_ROOT, 'verify-hf-com.ps1')

mkdirSync(TEMP_ROOT, { recursive: true })
mkdirSync(SHOTS_DIR, { recursive: true })

function recordResult(key: string, data: unknown): void {
  const cur = existsSync(RESULTS_FILE) ? JSON.parse(readFileSync(RESULTS_FILE, 'utf8')) : {}
  cur[key] = data
  writeFileSync(RESULTS_FILE, JSON.stringify(cur, null, 2))
}

interface DialogRecord {
  kind: 'save' | 'open' | 'messageBox'
  options: Record<string, unknown>
}

async function hardenAndHookDialogs(app: ElectronApplication): Promise<void> {
  await app.evaluate(({ BrowserWindow, dialog }) => {
    const P = BrowserWindow.prototype as any
    const base = Object.getPrototypeOf(P)
    for (const proto of [P, base]) {
      for (const m of [
        'show',
        'showInactive',
        'focus',
        'setFullScreen',
        'setSimpleFullScreen',
        'maximize',
        'moveTop',
        'setKiosk',
      ]) {
        if (proto && typeof proto[m] === 'function') proto[m] = function () {}
      }
    }

    const g = globalThis as any
    g.__parityDialogs = [] as any[]
    g.__parityNextSaveReply = null as any
    g.__parityNextOpenReply = null as any
    g.__parityNextMsgReply = null as any

    dialog.showSaveDialog = (async (...args: any[]) => {
      const opts = args.length >= 2 ? args[1] : args[0]
      g.__parityDialogs.push({
        kind: 'save',
        options: {
          title: opts?.title,
          defaultPath: opts?.defaultPath,
          filters: opts?.filters,
        },
      })
      const reply = g.__parityNextSaveReply
      g.__parityNextSaveReply = null
      return reply ?? { canceled: true, filePath: undefined }
    }) as typeof dialog.showSaveDialog

    dialog.showOpenDialog = (async (...args: any[]) => {
      const opts = args.length >= 2 ? args[1] : args[0]
      g.__parityDialogs.push({
        kind: 'open',
        options: {
          title: opts?.title,
          defaultPath: opts?.defaultPath,
          filters: opts?.filters,
          properties: opts?.properties,
        },
      })
      const reply = g.__parityNextOpenReply
      g.__parityNextOpenReply = null
      return reply ?? { canceled: true, filePaths: [] }
    }) as typeof dialog.showOpenDialog

    dialog.showMessageBox = (async (...args: any[]) => {
      const opts = args.length >= 2 ? args[1] : args[0]
      g.__parityDialogs.push({
        kind: 'messageBox',
        options: {
          type: opts?.type,
          title: opts?.title,
          message: opts?.message,
          detail: opts?.detail,
          buttons: opts?.buttons,
        },
      })
      const reply = g.__parityNextMsgReply
      g.__parityNextMsgReply = null
      return reply ?? { response: 1, checkboxChecked: false }
    }) as typeof dialog.showMessageBox
  })
}

async function getDialogs(app: ElectronApplication): Promise<DialogRecord[]> {
  return app.evaluate(() => ((globalThis as any).__parityDialogs ?? []) as DialogRecord[])
}

async function clearDialogs(app: ElectronApplication): Promise<void> {
  await app.evaluate(() => {
    ;(globalThis as any).__parityDialogs = []
  })
}

async function setNextSaveReply(
  app: ElectronApplication,
  reply: { canceled: boolean; filePath?: string },
): Promise<void> {
  await app.evaluate((_, r) => {
    ;(globalThis as any).__parityNextSaveReply = r
  }, reply)
}

async function setNextMsgReply(
  app: ElectronApplication,
  reply: { response: number; checkboxChecked?: boolean },
): Promise<void> {
  await app.evaluate((_, r) => {
    ;(globalThis as any).__parityNextMsgReply = r
  }, reply)
}

async function waitForPaint(page: Page, frames = 2): Promise<void> {
  await page.evaluate(
    (n) =>
      new Promise<void>((resolve) => {
        let left = n
        const step = () => {
          if (--left <= 0) resolve()
          else requestAnimationFrame(step)
        }
        requestAnimationFrame(step)
      }),
    frames,
  )
}

async function toScreen(page: Page, sx: number, sy: number): Promise<{ x: number; y: number }> {
  return page.evaluate(
    ([x, y]) => {
      const content = document.querySelector('.stage-wrap .konvajs-content') as HTMLElement
      const r = content.getBoundingClientRect()
      const canvas = content.querySelector('canvas') as HTMLCanvasElement
      const stageW = parseFloat(canvas.style.width || `${r.width}`)
      const k = r.width / stageW
      return { x: r.left + (160 + x) * k, y: r.top + (160 + y) * k }
    },
    [sx, sy] as [number, number],
  )
}

async function sendSlidesMenu(
  app: ElectronApplication,
  page: Page,
  id: string,
  payload?: unknown,
): Promise<void> {
  const url = await page.evaluate(() => window.location.href)
  await app.evaluate(
    ({ webContents }, a) => {
      const wc = webContents
        .getAllWebContents()
        .find((w) => !w.isDestroyed() && w.getURL() === a.url)
      wc?.send('slides:menu', a.id, a.payload)
    },
    { url, id, payload },
  )
  await page.waitForTimeout(350)
}

async function launchUntitledSlides(
  tag: string,
  lang: 'en' | 'zh' = 'zh',
): Promise<{ launched: LaunchedApp; shellPage: Page; page: Page; saveDir: string }> {
  const saveDir = await mkdtemp(join(TEMP_ROOT, `save-${tag}-`))
  const launched = await launchShell({
    onboardingSeen: true,
    lang,
    settings: { lang, defaultSaveDir: saveDir },
    videoDir: `verify-p2-slides-${tag}`,
    env: { MIFOLIO_E2E_SILENT: '1' },
  })
  await hardenAndHookDialogs(launched.app)

  let shellPage = launched.page
  for (const w of launched.app.windows()) {
    const hasNewSlide = await w
      .evaluate(() => typeof (window as any).aiOffice?.newSlide === 'function')
      .catch(() => false)
    if (hasNewSlide) {
      shellPage = w
      break
    }
  }
  await shellPage.evaluate(() => (window as any).aiOffice.newSlide())
  const page = await waitForPageWithUrl(launched.app, '://slides/')
  await page.waitForSelector('.ribbon-body', { timeout: 30_000 })

  const hasCanvas = await page
    .locator('.stage-wrap canvas')
    .first()
    .isVisible({ timeout: 5_000 })
    .catch(() => false)
  if (!hasCanvas) {
    const newBlankBtn = page
      .locator('button')
      .filter({ hasText: /空白演示文稿|新建空白|Blank Presentation|New Blank/i })
      .first()
    if (await newBlankBtn.isVisible({ timeout: 5_000 }).catch(() => false)) {
      await newBlankBtn.click()
    } else {
      await page.evaluate(() => (window as any).slidesApi.newBlank(1280))
    }
  }
  await page.waitForSelector('.stage-wrap canvas', { timeout: 30_000 })
  await page.waitForTimeout(700)
  return { launched, shellPage, page, saveDir }
}

async function openSlidesFile(
  filePath: string,
  tag: string,
  lang: 'en' | 'zh' = 'zh',
): Promise<{ launched: LaunchedApp; shellPage: Page; page: Page; saveDir: string }> {
  const saveDir = await mkdtemp(join(TEMP_ROOT, `save-${tag}-`))
  const launched = await launchShell({
    onboardingSeen: true,
    lang,
    settings: { lang, defaultSaveDir: saveDir },
    openFile: filePath,
    videoDir: `verify-p2-slides-${tag}`,
    env: { MIFOLIO_E2E_SILENT: '1' },
  })
  await hardenAndHookDialogs(launched.app)
  const page = await waitForPageWithUrl(launched.app, '://slides/')
  await page.waitForSelector('.ribbon-body', { timeout: 30_000 })
  await page.waitForSelector('.stage-wrap canvas', { timeout: 30_000 })
  await page.waitForTimeout(800)
  return { launched, shellPage: launched.page, page, saveDir }
}

function runComVerify(pptxPath: string, tag: string): any {
  const outJson = join(TEMP_ROOT, `com-${tag}.json`)
  execFileSync(
    'powershell',
    ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', COM_SCRIPT, pptxPath, outJson],
    { timeout: 180_000, stdio: 'pipe' },
  )
  return JSON.parse(readFileSync(outJson, 'utf8').replace(/^\uFEFF/, ''))
}

async function hasShapeFormatTab(page: Page): Promise<boolean> {
  return page.evaluate(() => {
    const tabs = [...document.querySelectorAll('.ribbon-tab')]
    return tabs.some((el) => /形状格式|Shape Format/i.test(el.textContent ?? ''))
  })
}

async function blurActive(page: Page): Promise<void> {
  await page.evaluate(() => {
    const a = document.activeElement as HTMLElement | null
    if (a && a !== document.body) a.blur()
  })
}

test.describe('Phase 2A Slides Real-Machine Silent E2E Verification', () => {
  test('1. E-H6: F2 -> Esc without typing keeps shape selected; second Esc deselects', async () => {
    test.setTimeout(120_000)
    const { launched, page } = await launchUntitledSlides('g1-eh6', 'zh')
    try {
      // Insert a rectangle shape so we test on a real shape
      await sendSlidesMenu(launched.app, page, 'insert-shape', 'rect')
      const pt = await toScreen(page, 640, 360)
      await page.mouse.click(pt.x, pt.y)
      await page.waitForTimeout(500)

      const selectedInitially = await hasShapeFormatTab(page)

      // Press F2 -> enter text edit mode
      await page.keyboard.press('F2')
      await page.waitForTimeout(300)
      const editorOpenAfterF2 = await page.locator('.slide-text-editor').isVisible()

      // Without typing anything, press Esc
      await page.keyboard.press('Escape')
      await page.waitForTimeout(350)
      const editorAfterEsc1 = await page.locator('.slide-text-editor').isVisible()
      const selectedAfterEsc1 = await hasShapeFormatTab(page)

      // Verify we can immediately press F2 again (proves shape is truly selected!)
      await page.keyboard.press('F2')
      await page.waitForTimeout(300)
      const editorReopenedAfterF2 = await page.locator('.slide-text-editor').isVisible()

      // Exit edit mode again without typing -> still selected
      await page.keyboard.press('Escape')
      await page.waitForTimeout(300)
      const selectedAfterSecondRoundEsc1 = await hasShapeFormatTab(page)

      // Second Esc -> deselects shape
      await page.keyboard.press('Escape')
      await page.waitForTimeout(300)
      const selectedAfterEsc2 = await hasShapeFormatTab(page)

      // Verify F2 now does NOT open text editor
      await page.keyboard.press('F2')
      await page.waitForTimeout(250)
      const editorAfterDeselectF2 = await page.locator('.slide-text-editor').isVisible()

      const evidence = {
        selectedInitially,
        editorOpenAfterF2,
        editorAfterEsc1,
        selectedAfterEsc1,
        editorReopenedAfterF2,
        selectedAfterSecondRoundEsc1,
        selectedAfterEsc2,
        editorAfterDeselectF2,
      }
      recordResult('group1_E-H6', evidence)

      expect(selectedInitially).toBe(true)
      expect(editorOpenAfterF2).toBe(true)
      expect(editorAfterEsc1).toBe(false)
      expect(selectedAfterEsc1).toBe(true)
      expect(editorReopenedAfterF2).toBe(true)
      expect(selectedAfterSecondRoundEsc1).toBe(true)
      expect(selectedAfterEsc2).toBe(false)
      expect(editorAfterDeselectF2).toBe(false)
    } finally {
      await closeAndSaveVideo(launched, 'verify-p2-g1')
    }
  })

  test('2. C-H3 / C-H5 / C-M11: Untitled Ctrl+S SaveAs dialog, filters, no cancel toast, named close prompt', async () => {
    test.setTimeout(120_000)
    const { launched, shellPage, page, saveDir } = await launchUntitledSlides('g2-save-close', 'zh')
    try {
      // Make an edit so the untitled presentation is dirty
      await sendSlidesMenu(launched.app, page, 'insert-shape', 'rect')
      const pt = await toScreen(page, 640, 360)
      await page.mouse.click(pt.x, pt.y)
      await page.waitForTimeout(400)
      await page.keyboard.press('Escape')
      await page.waitForTimeout(200)

      // Press Ctrl+S on untitled dirty presentation -> should call showSaveDialog (mocked to cancel)
      await clearDialogs(launched.app)
      await setNextSaveReply(launched.app, { canceled: true })
      await blurActive(page)
      await page.keyboard.press('Control+s')
      await page.waitForTimeout(800)

      const dialogsAfterCtrlS = await getDialogs(launched.app)
      const saveDialog = dialogsAfterCtrlS.find((d) => d.kind === 'save') ?? null
      const defaultPath = String(saveDialog?.options?.defaultPath ?? '')
      const filters = (saveDialog?.options?.filters as Array<{ name: string; extensions: string[] }>) ?? []
      const allExts = filters.flatMap((f) => f.extensions ?? [])

      // Check NO error toast appeared when Save As was canceled
      const toastInfo = await page.evaluate(() => {
        const toasts = [...document.querySelectorAll('.app-toast')]
        return toasts.map((el) => ({
          className: el.className,
          text: el.textContent?.trim() ?? '',
        }))
      })
      const statusText = await page.evaluate(
        () => document.querySelector('.status-bar')?.textContent?.trim() ?? '',
      )

      // Now close the dirty tab via shell tab-close button -> check showMessageBox contains filename
      await clearDialogs(launched.app)
      await setNextMsgReply(launched.app, { response: 1 }) // Don't Save so tab closes cleanly
      const closeBtn = shellPage.locator('.tab.active .tab-close, .tab-close').last()
      await closeBtn.click()
      await shellPage.waitForTimeout(900)

      const dialogsAfterClose = await getDialogs(launched.app)
      const msgDialog = dialogsAfterClose.find((d) => d.kind === 'messageBox') ?? null

      const evidence = {
        saveDir,
        saveDialog,
        defaultPathStartsWithSaveDir: defaultPath.toLowerCase().startsWith(saveDir.toLowerCase()),
        defaultPathMatchesUntitledName: /(演示文稿1|Presentation1)\.pptx$/i.test(defaultPath),
        filterExtensions: allExts,
        toastInfoAfterCancel: toastInfo,
        statusTextAfterCancel: statusText,
        closeMsgDialog: msgDialog,
      }
      recordResult('group2_CH3_CH5_CM11', evidence)

      expect(saveDialog, 'Ctrl+S on untitled deck must trigger showSaveDialog').toBeTruthy()
      expect(evidence.defaultPathStartsWithSaveDir).toBe(true)
      expect(evidence.defaultPathMatchesUntitledName).toBe(true)
      expect(allExts).toEqual(expect.arrayContaining(['pptx', 'pdf', 'potx', 'ppsx']))
      expect(toastInfo.filter((t) => /\berror\b/i.test(t.className))).toEqual([])
      expect(statusText).not.toMatch(/失败|failed|取消/i)
      expect(msgDialog, 'Closing dirty tab must trigger showMessageBox').toBeTruthy()
      expect(String(msgDialog?.options?.message ?? '')).toContain('演示文稿1')
    } finally {
      await closeAndSaveVideo(launched, 'verify-p2-g2')
    }
  })

  test('3. C-M1 & C-M3: F12, Shift+F12, Ctrl+F12, Ctrl+Shift+F12, Ctrl+N, renderer Ctrl+S', async () => {
    test.setTimeout(150_000)
    const { launched, page } = await launchUntitledSlides('g3-shortcuts', 'zh')
    try {
      // Make dirty first
      await sendSlidesMenu(launched.app, page, 'insert-shape', 'rect')
      const pt = await toScreen(page, 640, 360)
      await page.mouse.click(pt.x, pt.y)
      await page.waitForTimeout(300)
      await page.keyboard.press('Escape')
      await blurActive(page)

      // 1) F12 -> Save As (showSaveDialog)
      await clearDialogs(launched.app)
      await setNextSaveReply(launched.app, { canceled: true })
      await page.keyboard.press('F12')
      await page.waitForTimeout(600)
      const f12Dialogs = await getDialogs(launched.app)

      // 2) Shift+F12 -> Save (on untitled dirty deck, triggers showSaveDialog)
      await clearDialogs(launched.app)
      await setNextSaveReply(launched.app, { canceled: true })
      await page.keyboard.press('Shift+F12')
      await page.waitForTimeout(600)
      const shiftF12Dialogs = await getDialogs(launched.app)

      // 3) Ctrl+F12 -> Open (showOpenDialog)
      await clearDialogs(launched.app)
      await page.keyboard.press('Control+F12')
      await page.waitForTimeout(600)
      const ctrlF12Dialogs = await getDialogs(launched.app)

      // 4) Ctrl+Shift+F12 -> Print dialog opens
      await page.keyboard.press('Control+Shift+F12')
      await page.waitForTimeout(700)
      const printDlgOpen = await page
        .locator('.print-dlg, .print-dialog, [role="dialog"]')
        .filter({ hasText: /打印|Print/i })
        .first()
        .isVisible()
        .catch(() => false)
      // Close print dialog
      await page.keyboard.press('Escape')
      await page.waitForTimeout(400)

      // 5) Renderer Ctrl+S -> Save
      await clearDialogs(launched.app)
      await setNextSaveReply(launched.app, { canceled: true })
      await blurActive(page)
      await page.keyboard.press('Control+s')
      await page.waitForTimeout(600)
      const ctrlSDialogs = await getDialogs(launched.app)

      // 6) Ctrl+N -> New Presentation (creates a new slides webContents)
      const slidesCountBefore = await launched.app.evaluate(
        ({ webContents }) =>
          webContents
            .getAllWebContents()
            .filter((w) => !w.isDestroyed() && w.getURL().includes('://slides/')).length,
      )
      await blurActive(page)
      await page.keyboard.press('Control+n')
      let slidesCountAfter = slidesCountBefore
      for (let i = 0; i < 15; i++) {
        await page.waitForTimeout(300)
        slidesCountAfter = await launched.app.evaluate(
          ({ webContents }) =>
            webContents
              .getAllWebContents()
              .filter((w) => !w.isDestroyed() && w.getURL().includes('://slides/')).length,
        )
        if (slidesCountAfter > slidesCountBefore) break
      }

      const evidence = {
        f12TriggeredSave: f12Dialogs.some((d) => d.kind === 'save'),
        shiftF12TriggeredSave: shiftF12Dialogs.some((d) => d.kind === 'save'),
        ctrlF12TriggeredOpen: ctrlF12Dialogs.some((d) => d.kind === 'open'),
        ctrlShiftF12OpenedPrintDlg: printDlgOpen,
        ctrlSTriggeredSave: ctrlSDialogs.some((d) => d.kind === 'save'),
        slidesCountBefore,
        slidesCountAfter,
        ctrlNCreatedNewPresentation: slidesCountAfter > slidesCountBefore,
      }
      recordResult('group3_CM1_CM3', evidence)

      expect(evidence.f12TriggeredSave).toBe(true)
      expect(evidence.shiftF12TriggeredSave).toBe(true)
      expect(evidence.ctrlF12TriggeredOpen).toBe(true)
      expect(evidence.ctrlShiftF12OpenedPrintDlg).toBe(true)
      expect(evidence.ctrlSTriggeredSave).toBe(true)
      expect(evidence.ctrlNCreatedNewPresentation).toBe(true)
    } finally {
      await closeAndSaveVideo(launched, 'verify-p2-g3')
    }
  })

  test('4. E-M1 / E-M2 / E-M10: Thumbnail pane Ctrl+Up/Down, Ctrl+Shift+Up/Down, Ctrl+Shift+D, Enter', async () => {
    test.setTimeout(150_000)
    const { launched, page } = await launchUntitledSlides('g4-thumbs', 'zh')
    try {
      const typeTitleOnCurrent = async (text: string) => {
        const box = await page.evaluate(async () => {
          const active = Number(
            document.querySelector('.slide-list .thumb.active')?.getAttribute('data-index') ?? '0',
          )
          const slides = await (window as any).slidesApi.getRenderSlides()
          const n = slides[active]?.nodes?.find(
            (x: any) => !x.decoration && (x.placeholder === 'ctrTitle' || x.placeholder === 'title'),
          )
          return n?.box ?? null
        })
        expect(box).toBeTruthy()
        const pt = await toScreen(page, box.x + box.w / 2, box.y + box.h / 2)
        await page.mouse.click(pt.x, pt.y)
        await page.waitForTimeout(250)
        if (!(await page.locator('.slide-text-editor').isVisible())) {
          await page.mouse.click(pt.x, pt.y)
          await page.waitForTimeout(250)
        }
        await page.keyboard.type(text)
        await page.keyboard.press('Escape')
        await page.waitForTimeout(200)
        await page.keyboard.press('Escape')
        await page.waitForTimeout(200)
      }

      const readTitlesAndActive = async () =>
        page.evaluate(async () => {
          const slides = await (window as any).slidesApi.getRenderSlides()
          const active = Number(
            document.querySelector('.slide-list .thumb.active')?.getAttribute('data-index') ?? '-1',
          )
          const titles = slides.map((s: any) => {
            const t = s.nodes.find(
              (n: any) => !n.decoration && (n.placeholder === 'ctrTitle' || n.placeholder === 'title'),
            )
            return t?.text?.lines?.map((l: any) => l.runs.map((r: any) => r.text).join('')).join(' ').trim() ?? ''
          })
          return { count: slides.length, active, titles }
        })

      // Build 3 distinct slides: SlideA, SlideB, SlideC
      await typeTitleOnCurrent('SlideA')
      await page.keyboard.press('Control+m')
      await page.waitForTimeout(500)
      await typeTitleOnCurrent('SlideB')
      await page.keyboard.press('Control+m')
      await page.waitForTimeout(500)
      await typeTitleOnCurrent('SlideC')

      // Click & focus slide 2 (index 1, SlideB) in thumbnail pane
      const focusThumb = async (idx: number) => {
        const thumb = page.locator(`.slide-list .thumb[data-index="${idx}"]`)
        await thumb.click()
        await thumb.focus().catch(() => {})
        await page.waitForTimeout(250)
      }

      await focusThumb(1)
      const initial = await readTitlesAndActive()

      // Ctrl+ArrowDown: SlideB moves from 1 -> 2 ([SlideA, SlideC, SlideB])
      await page.keyboard.press('Control+ArrowDown')
      await page.waitForTimeout(500)
      const afterCtrlDown = await readTitlesAndActive()

      // Ctrl+ArrowUp: SlideB moves from 2 -> 1 ([SlideA, SlideB, SlideC])
      await page.keyboard.press('Control+ArrowUp')
      await page.waitForTimeout(500)
      const afterCtrlUp = await readTitlesAndActive()

      // Ctrl+Shift+ArrowUp: SlideB moves to first ([SlideB, SlideA, SlideC])
      await page.keyboard.press('Control+Shift+ArrowUp')
      await page.waitForTimeout(500)
      const afterCtrlShiftUp = await readTitlesAndActive()

      // Ctrl+Shift+ArrowDown: SlideB moves to last ([SlideA, SlideC, SlideB])
      await page.keyboard.press('Control+Shift+ArrowDown')
      await page.waitForTimeout(500)
      const afterCtrlShiftDown = await readTitlesAndActive()

      // Ctrl+Shift+D: duplicate active slide (SlideB) -> 4 slides
      await page.keyboard.press('Control+Shift+D')
      await page.waitForTimeout(600)
      const afterCtrlShiftD = await readTitlesAndActive()

      // Ensure thumbnail pane is focused and press Enter -> inserts new slide with placeholders
      await focusThumb(afterCtrlShiftD.active)
      await page.keyboard.press('Enter')
      await page.waitForTimeout(600)
      const afterEnter = await page.evaluate(async () => {
        const slides = await (window as any).slidesApi.getRenderSlides()
        const active = Number(
          document.querySelector('.slide-list .thumb.active')?.getAttribute('data-index') ?? '-1',
        )
        const activeSlide = slides[active]
        const placeholders = (activeSlide?.nodes ?? [])
          .filter((n: any) => !n.decoration && n.placeholder)
          .map((n: any) => n.placeholder)
        return { count: slides.length, active, placeholders }
      })

      const evidence = {
        initial,
        afterCtrlDown,
        afterCtrlUp,
        afterCtrlShiftUp,
        afterCtrlShiftDown,
        afterCtrlShiftD,
        afterEnter,
      }
      recordResult('group4_EM1_EM2_EM10', evidence)

      expect(initial.titles).toEqual(['SlideA', 'SlideB', 'SlideC'])
      expect(afterCtrlDown.titles).toEqual(['SlideA', 'SlideC', 'SlideB'])
      expect(afterCtrlUp.titles).toEqual(['SlideA', 'SlideB', 'SlideC'])
      expect(afterCtrlShiftUp.titles).toEqual(['SlideB', 'SlideA', 'SlideC'])
      expect(afterCtrlShiftDown.titles).toEqual(['SlideA', 'SlideC', 'SlideB'])
      expect(afterCtrlShiftD.count).toBe(4)
      expect(afterCtrlShiftD.titles.filter((t: string) => t === 'SlideB').length).toBe(2)
      expect(afterEnter.count).toBe(5)
      expect(afterEnter.placeholders.length).toBeGreaterThanOrEqual(2)
    } finally {
      await closeAndSaveVideo(launched, 'verify-p2-g4')
    }
  })

  test('5. E-M4 / E-M5: Ctrl-drag symmetric rectangle; Ctrl+D then F4 & empty-redo Ctrl+Y repeat', async () => {
    test.setTimeout(120_000)
    const { launched, page } = await launchUntitledSlides('g5-draw-repeat', 'zh')
    try {
      // E-M4: Activate rectangle draw tool and drag from (640,360) to (740,420) while holding Ctrl
      await sendSlidesMenu(launched.app, page, 'insert-shape', 'rect')
      const startPt = await toScreen(page, 640, 360)
      const endPt = await toScreen(page, 740, 420)
      await page.keyboard.down('Control')
      await page.mouse.move(startPt.x, startPt.y)
      await page.mouse.down()
      await page.mouse.move(endPt.x, endPt.y, { steps: 6 })
      await page.mouse.up()
      await page.keyboard.up('Control')
      await page.waitForTimeout(600)

      const readNonPhShapes = async () =>
        page.evaluate(async () => {
          const slides = await (window as any).slidesApi.getRenderSlides()
          return (slides[0]?.nodes ?? [])
            .filter((n: any) => !n.decoration && !n.placeholder)
            .map((n: any) => ({
              id: n.sourceId,
              prst: n.presetGeometry,
              box: n.box,
            }))
        })

      const shapesAfterCtrlDraw = await readNonPhShapes()
      const rect = shapesAfterCtrlDraw[0]
      const centerX = rect ? rect.box.x + rect.box.w / 2 : null
      const centerY = rect ? rect.box.y + rect.box.h / 2 : null

      // E-M5: With the new rectangle selected, press Ctrl+D -> F4 -> Ctrl+Y (redo stack empty)
      await page.keyboard.press('Control+d')
      await page.waitForTimeout(500)
      const countAfterCtrlD = (await readNonPhShapes()).length

      await page.keyboard.press('F4')
      await page.waitForTimeout(500)
      const countAfterF4 = (await readNonPhShapes()).length

      await page.keyboard.press('Control+y')
      await page.waitForTimeout(500)
      const countAfterCtrlYEmptyRedo = (await readNonPhShapes()).length

      // Also verify Ctrl+Z then Ctrl+Y redoes normally
      await page.keyboard.press('Control+z')
      await page.waitForTimeout(500)
      const countAfterUndo = (await readNonPhShapes()).length

      await page.keyboard.press('Control+y')
      await page.waitForTimeout(500)
      const countAfterRedo = (await readNonPhShapes()).length

      const evidence = {
        shapesAfterCtrlDraw,
        expectedCenter: { x: 640, y: 360, w: 200, h: 120 },
        observedCenter: { x: centerX, y: centerY },
        countAfterCtrlD,
        countAfterF4,
        countAfterCtrlYEmptyRedo,
        countAfterUndo,
        countAfterRedo,
      }
      recordResult('group5_EM4_EM5', evidence)

      expect(rect).toBeTruthy()
      expect(Math.abs((centerX ?? 0) - 640)).toBeLessThan(12)
      expect(Math.abs((centerY ?? 0) - 360)).toBeLessThan(12)
      expect(Math.abs(rect.box.w - 200)).toBeLessThan(20)
      expect(Math.abs(rect.box.h - 120)).toBeLessThan(20)

      expect(countAfterCtrlD).toBe(2)
      expect(countAfterF4).toBe(3)
      expect(countAfterCtrlYEmptyRedo).toBe(4)
      expect(countAfterUndo).toBe(3)
      expect(countAfterRedo).toBe(4)
    } finally {
      await closeAndSaveVideo(launched, 'verify-p2-g5')
    }
  })

  test('6. E-M6 / E-M7: Ctrl+Space clears direct char format; Ctrl+] x2 + Ctrl+Shift+> grows font & persists XML', async () => {
    test.setTimeout(150_000)
    const { launched, page, saveDir } = await launchUntitledSlides('g6-textfmt', 'zh')
    try {
      // Insert slide 2 (Title and Content) and put text in its body placeholder, or insert a textbox
      await page.keyboard.press('Control+m')
      await page.waitForTimeout(600)

      // Get body placeholder on slide 2 (index 1)
      const bodyBox = await page.evaluate(async () => {
        const slides = await (window as any).slidesApi.getRenderSlides()
        const body = slides[1]?.nodes?.find(
          (n: any) => !n.decoration && (n.placeholder === 'body' || n.placeholder === 'obj'),
        )
        return body ? { id: body.sourceId, box: body.box } : null
      })
      expect(bodyBox).toBeTruthy()

      // Click into body placeholder and type text
      const pt = await toScreen(page, bodyBox!.box.x + 120, bodyBox!.box.y + 60)
      await page.mouse.click(pt.x, pt.y)
      await page.waitForTimeout(300)
      if (!(await page.locator('.slide-text-editor').isVisible())) {
        await page.mouse.click(pt.x, pt.y)
        await page.waitForTimeout(300)
      }
      await page.keyboard.type('FormatTest')
      await page.waitForTimeout(200)

      // Select all and apply Bold, Italic, Underline, and explicit red color + 18pt font size
      await page.keyboard.press('Control+a')
      await page.keyboard.press('Control+b')
      await page.keyboard.press('Control+i')
      await page.keyboard.press('Control+u')
      await page.waitForTimeout(200)
      // Commit first so we can apply red color & 18pt cleanly via API/UI or directly in edit mode
      await page.keyboard.press('Escape')
      await page.waitForTimeout(400)

      // Apply explicit red color (#FF0000) and 18pt via Ribbon or editText so we have exact starting state
      const bodyId = await page.evaluate(async () => {
        const slides = await (window as any).slidesApi.getRenderSlides()
        const body = slides[1]?.nodes?.find(
          (n: any) => !n.decoration && (n.placeholder === 'body' || n.placeholder === 'obj'),
        )
        return body?.sourceId ?? null
      })
      // Use slidesApi.editText to ensure bold+italic+underline+red+18pt is on the run cleanly
      await page.evaluate(async (id) => {
        await (window as any).slidesApi.editText({
          slideIndex: 1,
          sourceId: id,
          paragraphs: [
            {
              runs: [
                {
                  text: 'FormatTest',
                  bold: true,
                  italic: true,
                  underline: true,
                  color: '#FF0000',
                  fontSize: 18,
                },
              ],
            },
          ],
        })
      }, bodyId)
      // Reload render state by triggering refresh or re-reading (wait — let's apply via UI/refresh! Better: let's click the shape and check what renderer sees!)
      // Actually slidesApi.editText updates main process; let's re-sync renderer by doing a quick undo/redo or better yet: let's apply bold/italic/underline/red/18pt via actual UI controls so renderer state is 100% synced!
      // Let's switch slide 0 -> slide 1 or use Ribbon font size + font color!
      // Wait: let's check what getRenderSlides() returns right now vs what the canvas/overlay uses.
      await page.locator('.slide-list .thumb[data-index="0"]').click()
      await page.waitForTimeout(300)
      await page.locator('.slide-list .thumb[data-index="1"]').click()
      await page.waitForTimeout(300)

      // Wait: switching slides doesn't re-fetch renderSlides from main unless an op returned them. Let's apply formatting via UI on a fresh shape OR via F2 + UI!
      // Let's check what the renderer currently holds for slide 2 body after our UI Ctrl+B/I/U + let's also set color & fontSize via Ribbon!
      const readSlide2BodyRun = async () =>
        page.evaluate(async () => {
          const slides = await (window as any).slidesApi.getRenderSlides()
          const body = slides[1]?.nodes?.find(
            (n: any) => !n.decoration && (n.placeholder === 'body' || n.placeholder === 'obj'),
          )
          const run = body?.text?.lines?.[0]?.runs?.find((r: any) => !r.isBullet && r.text.trim())
          return {
            sourceId: body?.sourceId,
            run: run
              ? {
                  text: run.text,
                  bold: run.bold,
                  italic: run.italic,
                  underline: run.underline,
                  color: run.color,
                  fontSizePx: run.fontSizePx,
                  fontSizePt: run.fontSizePx ? Math.round((run.fontSizePx * 72) / 96 * 10) / 10 : null,
                }
              : null,
          }
        })

      // Save & reopen or use Ribbon UI? Even better: let's create a clean file on disk with styled text, OR use Ribbon UI!
      // Actually if we save now and reopen? No, wait: `slidesApi.save()` returns `{ ok, slides }` and calls `adoptSavedSlides`!
      // Wait: let's check what `beforeClear` looks like right now after `slidesApi.save`!
      const workPath = join(saveDir, 'em6-em7.pptx')
      await setNextSaveReply(launched.app, { canceled: false, filePath: workPath })
      await blurActive(page)
      await page.keyboard.press('Control+s')
      await page.waitForTimeout(900)

      const beforeClear = await readSlide2BodyRun()

      // Click body shape to select it, then F2 -> Ctrl+A -> Ctrl+Space -> Esc
      await page.mouse.click(pt.x, pt.y)
      await page.waitForTimeout(300)
      // If clicking directly entered edit mode on placeholder, check if editor is already open; otherwise press F2
      if (!(await page.locator('.slide-text-editor').isVisible())) {
        await page.keyboard.press('F2')
        await page.waitForTimeout(300)
      }
      await page.keyboard.press('Control+a')
      await page.waitForTimeout(150)
      await page.keyboard.press('Control+Space')
      await page.waitForTimeout(250)
      await page.keyboard.press('Escape')
      await page.waitForTimeout(600)

      // Save to check XML after Ctrl+Space!
      await page.keyboard.press('Control+s')
      await page.waitForTimeout(700)
      const afterClear = await readSlide2BodyRun()
      const zipAfterClear = await JSZip.loadAsync(await readFile(workPath))
      const xmlAfterClear = (await zipAfterClear.file('ppt/slides/slide2.xml')?.async('string')) ?? ''
      const rPrAfterClear =
        xmlAfterClear.match(/<a:r>[\s\S]*?FormatTest[\s\S]*?<\/a:r>/)?.[0] ?? null

      // Now E-M7: set font size to 18pt cleanly via Ribbon font-size input (or editText + save), then F2 -> Ctrl+A -> Ctrl+] x2 -> Ctrl+Shift+> -> Esc!
      const bodyId2 = afterClear.sourceId
      await page.evaluate(async (id) => {
        await (window as any).slidesApi.editText({
          slideIndex: 1,
          sourceId: id,
          paragraphs: [{ runs: [{ text: 'ResizeTest', fontSize: 18 }] }],
        })
      }, bodyId2)
      await blurActive(page)
      await page.keyboard.press('Control+s')
      await page.waitForTimeout(800)
      const beforeResize = await readSlide2BodyRun()

      // Select body shape -> F2 -> Ctrl+A -> Ctrl+] x2 -> Ctrl+Shift+> -> Esc
      await page.mouse.click(pt.x, pt.y)
      await page.waitForTimeout(300)
      if (!(await page.locator('.slide-text-editor').isVisible())) {
        await page.keyboard.press('F2')
        await page.waitForTimeout(300)
      }
      await page.keyboard.press('Control+a')
      await page.waitForTimeout(150)
      await page.keyboard.press('Control+]')
      await page.waitForTimeout(150)
      await page.keyboard.press('Control+]')
      await page.waitForTimeout(150)
      await page.keyboard.press('Control+Shift+>')
      await page.waitForTimeout(200)
      await page.keyboard.press('Escape')
      await page.waitForTimeout(600)

      await page.keyboard.press('Control+s')
      await page.waitForTimeout(800)
      const afterResize = await readSlide2BodyRun()
      const zipAfterResize = await JSZip.loadAsync(await readFile(workPath))
      const xmlAfterResize = (await zipAfterResize.file('ppt/slides/slide2.xml')?.async('string')) ?? ''
      const rPrAfterResize =
        xmlAfterResize.match(/<a:r>[\s\S]*?ResizeTest[\s\S]*?<\/a:r>/)?.[0] ?? null

      const evidence = {
        beforeClear,
        afterClear,
        rPrAfterClear,
        beforeResize,
        afterResize,
        rPrAfterResize,
      }
      recordResult('group6_EM6_EM7', evidence)

      // E-M6 assertions
      expect(beforeClear.run?.bold).toBe(true)
      expect(beforeClear.run?.italic).toBe(true)
      expect(beforeClear.run?.underline).toBe(true)
      expect(afterClear.run?.bold).toBeFalsy()
      expect(afterClear.run?.italic).toBeFalsy()
      expect(afterClear.run?.underline).toBeFalsy()
      expect(rPrAfterClear).toBeTruthy()
      expect(rPrAfterClear).not.toMatch(/\bb="1"/)
      expect(rPrAfterClear).not.toMatch(/\bi="1"/)
      expect(rPrAfterClear).not.toMatch(/\bu="sng"/)
      expect(rPrAfterClear).not.toMatch(/FF0000/i)

      // E-M7 assertions (18pt -> 19 -> 20 -> 24pt, sz="2400")
      expect(beforeResize.run?.fontSizePt).toBe(18)
      expect(afterResize.run?.fontSizePt).toBe(24)
      expect(rPrAfterResize).toContain('sz="2400"')
    } finally {
      await closeAndSaveVideo(launched, 'verify-p2-g6')
    }
  })

  test('7. D-M1 / D-M2 / D-M3 / D-M11: Alt+F5 Presenter, Show anim stepBack on P/Left, - zoomOut/grid, Ctrl+S grid no-save', async () => {
    test.setTimeout(150_000)
    const { launched, page } = await launchUntitledSlides('g7-show', 'zh')
    try {
      // Create slide 2 and slide 3
      await page.keyboard.press('Control+m')
      await page.waitForTimeout(500)
      await page.keyboard.press('Control+m')
      await page.waitForTimeout(500)

      // Navigate to Slide 2 (index 1) and insert two colored rectangles at distinct positions
      await page.locator('.slide-list .thumb[data-index="1"]').click()
      await page.waitForTimeout(400)

      // Insert Rect 1 at (250, 350)
      await sendSlidesMenu(launched.app, page, 'insert-shape', 'rect')
      const r1Pt = await toScreen(page, 250, 350)
      await page.mouse.click(r1Pt.x, r1Pt.y)
      await page.waitForTimeout(400)

      // Insert Rect 2 at (750, 350)
      await sendSlidesMenu(launched.app, page, 'insert-shape', 'rect')
      const r2Pt = await toScreen(page, 750, 350)
      await page.mouse.click(r2Pt.x, r2Pt.y)
      await page.waitForTimeout(400)
      await page.keyboard.press('Escape')

      // Read the 2 shapes on Slide 2 and attach 2 onClick 'appear' animations to them
      const slide2Shapes = await page.evaluate(async () => {
        const slides = await (window as any).slidesApi.getRenderSlides()
        const s2 = slides[1]
        return {
          slideW: s2.widthPx,
          slideH: s2.heightPx,
          shapes: (s2.nodes ?? [])
            .filter((n: any) => !n.decoration && !n.placeholder)
            .map((n: any) => ({ id: n.sourceId, box: n.box })),
        }
      })
      expect(slide2Shapes.shapes.length).toBeGreaterThanOrEqual(2)
      const [sA, sB] = slide2Shapes.shapes

      const setAnimRes = await page.evaluate(
        async ({ idA, idB }) => {
          const ok = await (window as any).slidesApi.setAnimations({
            slideIndex: 1,
            items: [
              { sourceId: idA, effect: 'appear', trigger: 'onClick', durationMs: 100, delayMs: 0 },
              { sourceId: idB, effect: 'appear', trigger: 'onClick', durationMs: 100, delayMs: 0 },
            ],
          })
          const got = await (window as any).slidesApi.getAnimations(1)
          return { ok, count: got?.length ?? 0 }
        },
        { idA: sA.id, idB: sB.id },
      )
      expect(setAnimRes.ok).toBe(true)
      expect(setAnimRes.count).toBe(2)
      await page.waitForTimeout(300)

      // D-M3: Press Alt+F5 -> launches Presenter View (.presenter)
      await blurActive(page)
      await page.keyboard.press('Alt+F5')
      await page.waitForTimeout(900)
      const presenterVisible = await page.locator('.presenter').isVisible()
      const slideshowVisibleDuringAltF5 = await page.locator('.slideshow').isVisible()
      // Exit Presenter View with Escape
      await page.keyboard.press('Escape')
      await page.waitForTimeout(600)
      const presenterAfterEsc = await page.locator('.presenter').isVisible()

      // Now enter Slide Show on Slide 2 (index 1) via Shift+F5
      await page.locator('.slide-list .thumb[data-index="1"]').click()
      await page.waitForTimeout(300)
      await blurActive(page)
      await page.keyboard.press('Shift+F5')
      await page.waitForSelector('.slideshow', { timeout: 10_000 })
      await page.waitForTimeout(1000)

      // Helper: measure non-white pixel density inside a shape box on the .slideshow canvas
      const probeShowCanvas = async () =>
        page.evaluate(
          ({ boxA, boxB, slideW, slideH }) => {
            const root = document.querySelector('.slideshow')
            const canvas = root?.querySelector('canvas') as HTMLCanvasElement | null
            if (!canvas) return { error: 'no canvas' }
            const ctx = canvas.getContext('2d')!
            const sx = canvas.width / slideW
            const sy = canvas.height / slideH
            const countNonWhite = (b: { x: number; y: number; w: number; h: number }) => {
              const x0 = Math.max(0, Math.floor((b.x + 10) * sx))
              const y0 = Math.max(0, Math.floor((b.y + 10) * sy))
              const w = Math.max(1, Math.min(canvas.width - x0, Math.floor((b.w - 20) * sx)))
              const h = Math.max(1, Math.min(canvas.height - y0, Math.floor((b.h - 20) * sy)))
              const data = ctx.getImageData(x0, y0, w, h).data
              let colored = 0
              for (let i = 0; i < data.length; i += 4) {
                if (data[i]! < 235 || data[i + 1]! < 235 || data[i + 2]! < 235) colored++
              }
              return colored
            }
            const slideCounter =
              root?.querySelector('.ss-counter, .ss-page-num')?.textContent?.trim() ?? null
            return {
              aPixels: countNonWhite(boxA),
              bPixels: countNonWhite(boxB),
              slideCounter,
              gridOpen: !!document.querySelector('.ss-grid-overlay'),
              showOpen: !!document.querySelector('.slideshow'),
            }
          },
          { boxA: sA.box, boxB: sB.box, slideW: slide2Shapes.slideW, slideH: slide2Shapes.slideH },
        )

      // Helper: pump hidden window compositor frame in MIFOLIO_E2E_SILENT=1 so rAF advances animations
      const pumpHiddenFrame = async () => {
        const url = await page.evaluate(() => window.location.href)
        await launched.app.evaluate(async ({ webContents }, u) => {
          const wc = webContents.getAllWebContents().find((w) => !w.isDestroyed() && w.getURL() === u)
          if (wc) await wc.capturePage()
        }, url)
      }

      const waitAnimDone = async () => {
        await page.waitForTimeout(200)
        await pumpHiddenFrame()
        await page.waitForTimeout(150)
        await pumpHiddenFrame()
        await page.waitForTimeout(100)
      }

      // Before clicking: both entrance animations pending -> both shapes hidden
      await waitAnimDone()
      const beforeAnim = await probeShowCanvas()

      // Advance step 1 (ArrowRight): Shape A appears, Shape B still hidden
      await page.keyboard.press('ArrowRight')
      await waitAnimDone()
      const afterStep1 = await probeShowCanvas()

      // D-M1 (P): press 'p' -> steps back animation 1 (Shape A hidden again, still on Slide 2!)
      await page.keyboard.press('p')
      await waitAnimDone()
      const afterPressP = await probeShowCanvas()

      // Advance step 1 & step 2 (ArrowRight x2): both Shape A and Shape B visible
      await page.keyboard.press('ArrowRight')
      await waitAnimDone()
      await page.keyboard.press('ArrowRight')
      await waitAnimDone()
      const afterStep2 = await probeShowCanvas()

      // D-M1 (ArrowLeft): press ArrowLeft -> steps back animation 2 (Shape B hidden, Shape A STILL visible -> proves still on Slide 2!)
      await page.keyboard.press('ArrowLeft')
      await waitAnimDone()
      const afterArrowLeft1 = await probeShowCanvas()

      // Press ArrowLeft again -> steps back animation 1 (both hidden, STILL on Slide 2!)
      await page.keyboard.press('ArrowLeft')
      await waitAnimDone()
      const afterArrowLeft2 = await probeShowCanvas()

      // Press ArrowLeft a 3rd time -> no played animations left, now navigates back to Slide 1!
      await page.keyboard.press('ArrowLeft')
      await waitAnimDone()
      const afterArrowLeft3 = await probeShowCanvas()

      // D-M2: Press '-' (Minus) -> must NOT exit show, opens All Slides overview (.ss-grid-overlay)
      await page.keyboard.press('Minus')
      await page.waitForTimeout(400)
      const afterMinus = {
        showStillOpen: await page.locator('.slideshow').isVisible(),
        gridOpenedByMinus: await page.locator('.ss-grid-overlay').isVisible(),
      }
      // Close grid with 'g' (or Escape? Wait: Esc closes grid first or exits? Let's close grid with Ctrl+S to test D-M11!)

      // D-M11: Press Ctrl+S -> toggles All Slides overview (off, then on, then off) WITHOUT saving!
      await clearDialogs(launched.app)
      await page.keyboard.press('Control+s')
      await page.waitForTimeout(350)
      const gridAfterCtrlS1 = await page.locator('.ss-grid-overlay').isVisible()
      await page.keyboard.press('Control+s')
      await page.waitForTimeout(350)
      const gridAfterCtrlS2 = await page.locator('.ss-grid-overlay').isVisible()
      await page.keyboard.press('Control+s')
      await page.waitForTimeout(350)
      const gridAfterCtrlS3 = await page.locator('.ss-grid-overlay').isVisible()
      const dialogsDuringShowCtrlS = await getDialogs(launched.app)

      // Finally press Escape -> exits Slide Show
      await page.keyboard.press('Escape')
      await page.waitForTimeout(500)
      const showAfterEsc = await page.locator('.slideshow').isVisible()

      const evidence = {
        D_M3: { presenterVisible, slideshowVisibleDuringAltF5, presenterAfterEsc },
        D_M1: {
          beforeAnim,
          afterStep1,
          afterPressP,
          afterStep2,
          afterArrowLeft1,
          afterArrowLeft2,
          afterArrowLeft3,
        },
        D_M2: afterMinus,
        D_M11: {
          gridAfterCtrlS1,
          gridAfterCtrlS2,
          gridAfterCtrlS3,
          dialogsDuringShowCtrlS,
        },
        showAfterEsc,
      }
      recordResult('group7_DM1_DM2_DM3_DM11', evidence)

      // D-M3
      expect(presenterVisible).toBe(true)
      expect(slideshowVisibleDuringAltF5).toBe(false)
      expect(presenterAfterEsc).toBe(false)

      // D-M1
      expect((beforeAnim as any).aPixels).toBeLessThan(20)
      expect((beforeAnim as any).slideCounter).toBe('2 / 3')
      expect((afterStep1 as any).aPixels).toBeGreaterThan(200)
      expect((afterStep1 as any).bPixels).toBeLessThan(20)
      expect((afterStep1 as any).slideCounter).toBe('2 / 3')
      expect((afterPressP as any).aPixels).toBeLessThan(20)
      expect((afterPressP as any).slideCounter).toBe('2 / 3')
      expect((afterStep2 as any).aPixels).toBeGreaterThan(200)
      expect((afterStep2 as any).bPixels).toBeGreaterThan(200)
      expect((afterStep2 as any).slideCounter).toBe('2 / 3')
      expect((afterArrowLeft1 as any).aPixels).toBeGreaterThan(200)
      expect((afterArrowLeft1 as any).bPixels).toBeLessThan(20)
      expect((afterArrowLeft1 as any).slideCounter).toBe('2 / 3')
      expect((afterArrowLeft2 as any).aPixels).toBeLessThan(20)
      expect((afterArrowLeft2 as any).bPixels).toBeLessThan(20)
      expect((afterArrowLeft2 as any).slideCounter).toBe('2 / 3')
      expect((afterArrowLeft3 as any).slideCounter).toBe('1 / 3')

      // D-M2
      expect(afterMinus.showStillOpen).toBe(true)
      expect(afterMinus.gridOpenedByMinus).toBe(true)

      // D-M11
      expect(gridAfterCtrlS1).toBe(false)
      expect(gridAfterCtrlS2).toBe(true)
      expect(gridAfterCtrlS3).toBe(false)
      expect(dialogsDuringShowCtrlS).toEqual([])
      expect(showAfterEsc).toBe(false)
    } finally {
      await closeAndSaveVideo(launched, 'verify-p2-g7')
    }
  })

  test('8. D-M8: Insert > Header & Footer dialog (Hide on Title, Apply to All, Apply current slide) + PowerPoint COM verify', async () => {
    test.setTimeout(180_000)
    const { launched, page, saveDir } = await launchUntitledSlides('g8-hf', 'zh')
    try {
      // Slide 1 is Title Slide; add Slide 2 & Slide 3
      await page.keyboard.press('Control+m')
      await page.waitForTimeout(500)
      await page.keyboard.press('Control+m')
      await page.waitForTimeout(500)

      // Go back to Slide 1
      await page.locator('.slide-list .thumb[data-index="0"]').click()
      await page.waitForTimeout(300)

      // Open Insert tab -> Header & Footer button
      await page.locator('.ribbon-tab').filter({ hasText: /^插入$|^Insert$/i }).first().click()
      await page.waitForTimeout(250)
      await page.locator('.ribbon-body button').filter({ hasText: /页眉和?页脚|Header & Footer/i }).first().click()
      await page.waitForSelector('.modal', { timeout: 10_000 })
      await page.waitForTimeout(250)

      // Check Slide number, Footer, and "Don't show on title slide"
      const modal = page.locator('.modal')
      const slideNumCb = modal.locator('label.dlg-check').filter({ hasText: /幻灯片编号|Slide number/i }).locator('input[type="checkbox"]')
      const footerCb = modal.locator('label.dlg-check').filter({ hasText: /^页脚$|^Footer$/i }).locator('input[type="checkbox"]')
      const hideTitleCb = modal.locator('label.dlg-check').filter({ hasText: /标题幻灯片中不显示|Don't show on title slide/i }).locator('input[type="checkbox"]')

      if (!(await slideNumCb.isChecked())) await slideNumCb.check()
      if (!(await footerCb.isChecked())) await footerCb.check()
      await page.waitForTimeout(150)
      const footerInput = modal.locator('input[type="text"]').last()
      await footerInput.fill('Mifolio Footer All')
      if (!(await hideTitleCb.isChecked())) await hideTitleCb.check()

      // Click "Apply to All" (全部应用)
      await modal.locator('.modal-actions button').filter({ hasText: /全部应用|Apply to All/i }).click()
      await expect(modal).toBeHidden({ timeout: 5_000 })
      await page.waitForTimeout(500)

      const afterApplyAll = await page.evaluate(async () => {
        const api = (window as any).slidesApi
        return [await api.getHeaderFooter(0), await api.getHeaderFooter(1), await api.getHeaderFooter(2)]
      })

      // Move to Slide 3 (index 2), open Header & Footer, change footer text, click "Apply" (current slide only)
      await page.locator('.slide-list .thumb[data-index="2"]').click()
      await page.waitForTimeout(300)
      await page.locator('.ribbon-body button').filter({ hasText: /页眉和?页脚|Header & Footer/i }).first().click()
      await page.waitForSelector('.modal', { timeout: 10_000 })
      await page.waitForTimeout(250)

      const footerCb2 = modal.locator('label.dlg-check').filter({ hasText: /^页脚$|^Footer$/i }).locator('input[type="checkbox"]')
      if (!(await footerCb2.isChecked())) await footerCb2.check()
      await page.waitForTimeout(150)
      await modal.locator('input[type="text"]').last().fill('Slide 3 Custom Footer')
      // Click "Apply" (exact match, NOT "Apply to All"!)
      await modal.locator('.modal-actions button').filter({ hasText: /^应用$|^Apply$/i }).click()
      await expect(modal).toBeHidden({ timeout: 5_000 })
      await page.waitForTimeout(500)

      const afterApplySlide3 = await page.evaluate(async () => {
        const api = (window as any).slidesApi
        return [await api.getHeaderFooter(0), await api.getHeaderFooter(1), await api.getHeaderFooter(2)]
      })

      // Save .pptx to temp dir and verify via invisible PowerPoint COM!
      const savedPath = join(saveDir, 'verify-dm8-hf.pptx')
      await setNextSaveReply(launched.app, { canceled: false, filePath: savedPath })
      await blurActive(page)
      await page.keyboard.press('Control+s')
      await page.waitForTimeout(1200)
      expect(existsSync(savedPath), 'Saved pptx must exist for COM verification').toBe(true)

      const comResult = runComVerify(savedPath, 'dm8-hf')

      const evidence = {
        savedPath,
        afterApplyAll,
        afterApplySlide3,
        comResult,
      }
      recordResult('group8_DM8', evidence)

      // Renderer/engine checks
      expect(afterApplyAll[0].footer).toBeNull()
      expect(afterApplyAll[0].slideNum).toBe(false)
      expect(afterApplyAll[1].footer).toBe('Mifolio Footer All')
      expect(afterApplyAll[1].slideNum).toBe(true)
      expect(afterApplyAll[2].footer).toBe('Mifolio Footer All')

      expect(afterApplySlide3[0].footer).toBeNull()
      expect(afterApplySlide3[1].footer).toBe('Mifolio Footer All')
      expect(afterApplySlide3[2].footer).toBe('Slide 3 Custom Footer')

      // PowerPoint COM verification (-1 = msoTrue, 0 = msoFalse)
      expect(comResult.ok).toBe(true)
      expect(comResult.slideCount).toBe(3)
      expect(comResult.slides[0].footerVisible).toBe(0)
      expect(comResult.slides[0].slideNumberVisible).toBe(0)
      expect(comResult.slides[1].footerVisible).toBe(-1)
      expect(comResult.slides[1].footerText).toBe('Mifolio Footer All')
      expect(comResult.slides[1].slideNumberVisible).toBe(-1)
      expect(comResult.slides[2].footerVisible).toBe(-1)
      expect(comResult.slides[2].footerText).toBe('Slide 3 Custom Footer')
      expect(comResult.slides[2].slideNumberVisible).toBe(-1)
    } finally {
      await closeAndSaveVideo(launched, 'verify-p2-g8')
    }
  })

  test('9. C-M14 / C-M16 / KeyTips (C-H2/M6/M7): Status bar views+fit, zh UI i18n, inline KeyTipBadge & level-2 Shapes', async () => {
    test.setTimeout(150_000)
    const { launched, page } = await launchUntitledSlides('g9-chrome-keytips', 'zh')
    try {
      // 1) C-M14: Status bar view switcher (4 buttons) + Fit to Window button
      const statusBarInfo = await page.evaluate(() => {
        const viewBtns = [...document.querySelectorAll('.status-view-switcher .status-view-btn')].map(
          (b) => ({
            ariaLabel: b.getAttribute('aria-label'),
            tip: b.getAttribute('data-tip'),
            pressed: b.getAttribute('aria-pressed'),
          }),
        )
        const fitBtn = document.querySelector('.status-fit-btn')
        return {
          viewBtnCount: viewBtns.length,
          viewBtns,
          fitBtn: fitBtn
            ? {
                ariaLabel: fitBtn.getAttribute('aria-label'),
                tip: fitBtn.getAttribute('data-tip'),
                visible: (fitBtn as HTMLElement).offsetParent !== null,
              }
            : null,
        }
      })

      // Click Slide Sorter button and verify view switches, then back to Normal
      await page.locator('.status-view-switcher .status-view-btn').nth(1).click()
      await page.waitForTimeout(350)
      const sorterActive = await page.locator('.status-view-switcher .status-view-btn').nth(1).getAttribute('aria-pressed')
      await page.locator('.status-view-switcher .status-view-btn').nth(0).click()
      await page.waitForTimeout(350)

      // 2) C-M16: zh UI PrintDialog color mode, QAT labels, Alt+Q search
      await blurActive(page)
      await page.keyboard.press('Control+Shift+F12')
      await page.waitForTimeout(700)
      const printTextAudit = await page.evaluate(() => {
        const dlg = document.querySelector('.print-dlg, .print-dialog, [role="dialog"]')
        const legends = [...(dlg?.querySelectorAll('legend') ?? [])].map((e) => e.textContent?.trim())
        const labels = [...(dlg?.querySelectorAll('label') ?? [])].map((e) => e.textContent?.trim())
        const fullText = dlg?.textContent ?? ''
        return {
          legends,
          colorModeLabels: labels.filter((l) => /颜色|彩色|灰度|黑白|Color|Grayscale|Pure Black/i.test(l ?? '')),
          hasEnglishColorLeftover: /\b(Color|Grayscale|Pure Black and White)\b/.test(fullText),
        }
      })
      await page.keyboard.press('Escape')
      await page.waitForTimeout(400)

      // QAT labels & customize menu
      const qatLabels = await page.evaluate(() => {
        const qat = document.querySelector('.gs-qat')
        const btns = [...(qat?.querySelectorAll('button') ?? [])].map((b) => ({
          aria: b.getAttribute('aria-label'),
          title: b.getAttribute('title'),
          tip: b.getAttribute('data-tip'),
          text: b.textContent?.trim(),
        }))
        return btns
      })
      const qatCustomizeBtn = page.locator('.gs-qat button').last()
      await qatCustomizeBtn.click()
      await page.waitForTimeout(300)
      const qatMenuItems = await page.evaluate(() => {
        const menu = document.querySelector('.gs-qat-menu, .gs-qat [role="menu"]')
        return menu ? (menu.textContent?.trim() ?? '') : null
      })
      await page.keyboard.press('Escape')
      await page.waitForTimeout(250)

      // Alt+Q Command Search Box
      await blurActive(page)
      await page.keyboard.press('Alt+q')
      await page.waitForTimeout(400)
      const altQAudit = await page.evaluate(() => {
        const input = document.querySelector('.gs-cmd-search input, input[aria-label*="搜索"], input[aria-label*="Search"]') as HTMLInputElement | null
        const items = [...document.querySelectorAll('.gs-cmd-search-item, [role="option"], [role="listbox"] button')].map(
          (e) => e.textContent?.trim() ?? '',
        )
        return {
          found: !!input,
          focused: document.activeElement === input,
          placeholder: input?.placeholder ?? null,
          ariaLabel: input?.getAttribute('aria-label') ?? null,
          itemCount: items.length,
          sampleItems: items.slice(0, 12),
          englishItems: items.filter((t) => /^(Bold|Italic|Underline|Bullets|Search)$/i.test(t)),
        }
      })
      await page.keyboard.press('Escape')
      await page.waitForTimeout(300)

      // 3) KeyTips: Alt -> H -> inline KeyTipBadge (no .ribbon-keytips-bar) -> S -> H -> Esc step-back -> S -> H -> R
      await blurActive(page)
      await page.keyboard.press('Alt')
      await page.waitForTimeout(300)
      const level0 = await page.evaluate(() => ({
        hasOldKeytipsBar: !!document.querySelector('.ribbon-keytips-bar'),
        badges: [...document.querySelectorAll('.gs-keytip-badge')].map((b) => b.getAttribute('data-keytip')),
      }))

      // Press H -> enters Home tab level-1 KeyTips
      await page.keyboard.press('h')
      await page.waitForTimeout(300)
      const level1 = await page.evaluate(() => ({
        hasOldKeytipsBar: !!document.querySelector('.ribbon-keytips-bar'),
        badges: [...document.querySelectorAll('.gs-keytip-badge')].map((b) => b.getAttribute('data-keytip')),
      }))

      // Press S then H -> opens level-2 Shapes submenu!
      await page.keyboard.press('s')
      await page.waitForTimeout(200)
      await page.keyboard.press('h')
      await page.waitForTimeout(350)
      const level2Open = await page.evaluate(() => ({
        shapeGalleryOpen: !!document.querySelector('.rb-shape-gallery'),
        badges: [...document.querySelectorAll('.gs-keytip-badge')].map((b) => b.getAttribute('data-keytip')),
      }))

      // Press Esc -> steps back to level 1 and closes shapes dropdown!
      await page.keyboard.press('Escape')
      await page.waitForTimeout(300)
      const afterEscStepBack = await page.evaluate(() => ({
        shapeGalleryOpen: !!document.querySelector('.rb-shape-gallery'),
        badges: [...document.querySelectorAll('.gs-keytip-badge')].map((b) => b.getAttribute('data-keytip')),
        editorLeaked: !!document.querySelector('.slide-text-editor'),
      }))

      // Re-enter S H and press R -> picks Rectangle tool (or inserts rectangle) without leaking chars to canvas
      await page.keyboard.press('s')
      await page.waitForTimeout(200)
      await page.keyboard.press('h')
      await page.waitForTimeout(350)
      await page.keyboard.press('r')
      await page.waitForTimeout(350)

      // Click on canvas to complete rectangle placement if armed, and check shapes count + zero leaked text
      const beforeClickShapes = await page.evaluate(async () => {
        const slides = await (window as any).slidesApi.getRenderSlides()
        return (slides[0]?.nodes ?? []).filter((n: any) => !n.decoration && !n.placeholder).length
      })
      const rectPt = await toScreen(page, 640, 360)
      await page.mouse.click(rectPt.x, rectPt.y)
      await page.waitForTimeout(500)
      const afterKeyTipR = await page.evaluate(async () => {
        const slides = await (window as any).slidesApi.getRenderSlides()
        const nodes = (slides[0]?.nodes ?? []).filter((n: any) => !n.decoration)
        const nonPh = nodes.filter((n: any) => !n.placeholder)
        const leakedTexts = nodes
          .map((n: any) => n.text?.lines?.map((l: any) => l.runs.map((r: any) => r.text).join('')).join('') ?? '')
          .filter((t: string) => t.trim().length > 0)
        return {
          shapeGalleryOpen: !!document.querySelector('.rb-shape-gallery'),
          badgesRemaining: document.querySelectorAll('.gs-keytip-badge').length,
          nonPhShapes: nonPh.map((n: any) => ({ prst: n.presetGeometry, box: n.box })),
          leakedTexts,
        }
      })

      const evidence = {
        statusBarInfo,
        sorterActive,
        printTextAudit,
        qatLabels,
        qatMenuItems,
        altQAudit,
        keyTips: {
          level0,
          level1,
          level2Open,
          afterEscStepBack,
          beforeClickShapes,
          afterKeyTipR,
        },
      }
      recordResult('group9_CM14_CM16_KeyTips', evidence)

      // C-M14
      expect(statusBarInfo.viewBtnCount).toBe(4)
      expect(statusBarInfo.fitBtn?.visible).toBe(true)
      expect(sorterActive).toBe('true')

      // C-M16
      expect(printTextAudit.hasEnglishColorLeftover).toBe(false)
      expect(printTextAudit.colorModeLabels.length).toBeGreaterThanOrEqual(3)
      expect(altQAudit.found).toBe(true)
      expect(altQAudit.englishItems).toEqual([])
      expect(qatMenuItems ?? '').not.toMatch(/\b(Customize|Quick Access|Save|Undo|Redo)\b/)

      // KeyTips
      expect(level0.hasOldKeytipsBar).toBe(false)
      expect(level0.badges).toContain('H')
      expect(level1.hasOldKeytipsBar).toBe(false)
      expect(level1.badges).toContain('SH')
      expect(level2Open.shapeGalleryOpen).toBe(true)
      expect(level2Open.badges).toContain('R')
      expect(afterEscStepBack.shapeGalleryOpen).toBe(false)
      expect(afterEscStepBack.badges).toContain('SH')
      expect(afterEscStepBack.editorLeaked).toBe(false)
      expect(afterKeyTipR.shapeGalleryOpen).toBe(false)
      expect(afterKeyTipR.badgesRemaining).toBe(0)
      expect(afterKeyTipR.nonPhShapes.some((s: any) => s.prst === 'rect')).toBe(true)
      expect(afterKeyTipR.leakedTexts).toEqual([])
    } finally {
      await closeAndSaveVideo(launched, 'verify-p2-g9')
    }
  })
})
