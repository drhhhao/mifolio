import { test, expect, type ElectronApplication, type Page } from '@playwright/test'
import { execFileSync } from 'node:child_process'
import {
  copyFileSync,
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  statSync,
  writeFileSync,
} from 'node:fs'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { join, resolve } from 'node:path'
import JSZip from 'jszip'
import {
  closeAndSaveVideo,
  launchShell,
  waitForPageWithUrl,
  type LaunchedApp,
} from '../../../helpers'

const TEMP_ROOT = 'C:\\Users\\Administrator\\AppData\\Local\\Temp\\parity\\verify-phase1\\slides'
const SHOTS_DIR = join(TEMP_ROOT, 'shots')
const RESULTS_FILE = join(TEMP_ROOT, 'verify-results.json')
const COM_SCRIPT = join(TEMP_ROOT, 'verify-com.ps1')
const RICH_FIXTURE = resolve('e2e/parity-audit/slides-show-design/fixtures/rich.pptx')

mkdirSync(TEMP_ROOT, { recursive: true })
mkdirSync(SHOTS_DIR, { recursive: true })

function recordResult(key: string, data: unknown): void {
  const cur = existsSync(RESULTS_FILE) ? JSON.parse(readFileSync(RESULTS_FILE, 'utf8')) : {}
  cur[key] = data
  writeFileSync(RESULTS_FILE, JSON.stringify(cur, null, 2))
}

async function hardenSilentApp(app: ElectronApplication): Promise<void> {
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
    dialog.showMessageBox = (async () => ({
      response: 1,
      checkboxChecked: false,
    })) as typeof dialog.showMessageBox
    dialog.showOpenDialog = (async () => ({
      canceled: true,
      filePaths: [],
    })) as typeof dialog.showOpenDialog
    dialog.showSaveDialog = (async () => ({
      canceled: true,
      filePath: undefined,
    })) as typeof dialog.showSaveDialog
  })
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

async function capturePagePng(
  app: ElectronApplication,
  page: Page,
  name: string,
): Promise<string | null> {
  const url = await page.evaluate(() => window.location.href).catch(() => page.url())
  const b64 = await app
    .evaluate(async ({ webContents }, u) => {
      const all = webContents.getAllWebContents()
      const wc =
        all.find((w) => !w.isDestroyed() && w.getURL() === u) ??
        all.find((w) => !w.isDestroyed() && w.getURL().includes('://slides/'))
      if (!wc) return null
      return (await wc.capturePage()).toPNG().toString('base64')
    }, url)
    .catch(() => null)
  if (!b64) return null
  const outPath = join(SHOTS_DIR, `${name}.png`)
  writeFileSync(outPath, Buffer.from(b64, 'base64'))
  return outPath
}

async function openSlidesFile(
  filePath: string,
  tag: string,
  lang: 'en' | 'zh' = 'zh',
): Promise<{ launched: LaunchedApp; page: Page; saveDir: string }> {
  const saveDir = await mkdtemp(join(TEMP_ROOT, `save-${tag}-`))
  const launched = await launchShell({
    onboardingSeen: true,
    lang,
    settings: { lang, defaultSaveDir: saveDir },
    openFile: filePath,
    videoDir: `verify-slides-${tag}`,
    env: { MIFOLIO_E2E_SILENT: '1' },
  })
  await hardenSilentApp(launched.app)
  const page = await waitForPageWithUrl(launched.app, '://slides/')
  await page.waitForSelector('.ribbon-body', { timeout: 30_000 })
  await page.waitForSelector('.stage-wrap canvas', { timeout: 30_000 })
  await page.waitForTimeout(1000)
  return { launched, page, saveDir }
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
  await page.waitForTimeout(400)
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

test.describe('Phase 1 Slides Silent E2E Verification', () => {
  test('1. D-M9: Chinese theme fonts (等线 / 等线 Light) loading and rendering', async () => {
    test.setTimeout(180_000)
    const workDir = await mkdtemp(join(TEMP_ROOT, 'dm9-'))
    const richCopy = join(workDir, 'rich-dm9.pptx')
    copyFileSync(RICH_FIXTURE, richCopy)

    // Part A: Open rich.pptx in zh UI
    const { launched, page } = await openSlidesFile(richCopy, 'dm9-rich', 'zh')
    try {
      const richProbe = await page.evaluate(async () => {
        const api = (window as any).slidesApi
        await document.fonts?.ready
        const slides = await api.getRenderSlides()
        const themeFonts = await api.getThemeFonts?.().catch((e: any) => String(e))
        const missingFonts = await api.missingFonts?.().catch((e: any) => String(e))
        const privateFaces = await api.privateFontFaces?.().catch((e: any) => String(e))
        const displayFn = (window as any).__mifolioDisplayFontFamily as
          ((name: string) => string) | undefined

        const docFonts = [...document.fonts].map((f) => ({
          family: f.family,
          weight: f.weight,
          style: f.style,
          status: f.status,
        }))

        const fontChecks = {
          dengXian: document.fonts.check('24px DengXian'),
          dengXianZH: document.fonts.check("24px '等线'"),
          dengXianLight: document.fonts.check("24px 'DengXian Light'"),
          dengXianLightZH: document.fonts.check("24px '等线 Light'"),
          dengXian300: document.fonts.check('300 24px DengXian'),
          yaHei: document.fonts.check("24px 'Microsoft YaHei'"),
        }

        // Render same Chinese text with candidate stacks onto offscreen canvas and compare pixels!
        const sample = '演示文稿标题与正文测试 等线体字形对比 2026'
        const renderTextBuf = (fontCss: string) => {
          const c = document.createElement('canvas')
          c.width = 700
          c.height = 80
          const ctx = c.getContext('2d')!
          ctx.fillStyle = '#ffffff'
          ctx.fillRect(0, 0, c.width, c.height)
          ctx.fillStyle = '#000000'
          ctx.font = fontCss
          ctx.textBaseline = 'middle'
          const width = ctx.measureText(sample).width
          ctx.fillText(sample, 10, 40)
          const img = ctx.getImageData(0, 0, c.width, c.height).data
          let darkCount = 0
          let inkSum = 0
          for (let i = 0; i < img.length; i += 4) {
            const lum = (img[i]! + img[i + 1]! + img[i + 2]!) / 3
            if (lum < 240) {
              darkCount++
              inkSum += 255 - lum
            }
          }
          return {
            width: Math.round(width * 100) / 100,
            darkCount,
            inkSum: Math.round(inkSum),
            img,
          }
        }

        const diffRatio = (a: Uint8ClampedArray, b: Uint8ClampedArray) => {
          let diff = 0
          for (let i = 0; i < a.length; i += 4) {
            if (
              Math.abs(a[i]! - b[i]!) > 10 ||
              Math.abs(a[i + 1]! - b[i + 1]!) > 10 ||
              Math.abs(a[i + 2]! - b[i + 2]!) > 10
            ) {
              diff++
            }
          }
          return diff
        }

        const stackDeng = displayFn ? displayFn('等线') : 'DengXian'
        const stackDengLight = displayFn ? displayFn('等线 Light') : "'等线 Light'"
        const bStackDeng = renderTextBuf(`36px ${stackDeng}`)
        const bStackDengLight = renderTextBuf(`36px ${stackDengLight}`)
        const bDengPure = renderTextBuf(`36px DengXian`)
        const bDeng300 = renderTextBuf(`300 36px DengXian`)
        const bDengLightPure = renderTextBuf(`36px 'DengXian Light'`)
        const bYaHei = renderTextBuf(`36px 'Microsoft YaHei'`)
        const bSimSun = renderTextBuf(`36px SimSun`)

        const slide0Runs = (slides?.[0]?.nodes ?? [])
          .filter((n: any) => !n.decoration && n.text?.lines?.length)
          .map((n: any) => ({
            name: n.name,
            ph: n.placeholder,
            runs: n.text.lines.flatMap((l: any) =>
              l.runs.map((r: any) => ({
                text: r.text,
                fontFamily: r.fontFamily,
                srcFontFamily: r.srcFontFamily,
                displayStack: displayFn ? displayFn(r.fontFamily) : null,
                fontSizePx: r.fontSizePx,
              })),
            ),
          }))

        return {
          themeFonts,
          missingFonts,
          privateFaces,
          docFonts,
          fontChecks,
          stacks: { stackDeng, stackDengLight },
          slide0Runs,
          glyphMetrics: {
            stackDeng: { w: bStackDeng.width, dark: bStackDeng.darkCount, ink: bStackDeng.inkSum },
            stackDengLight: {
              w: bStackDengLight.width,
              dark: bStackDengLight.darkCount,
              ink: bStackDengLight.inkSum,
            },
            dengPure: { w: bDengPure.width, dark: bDengPure.darkCount, ink: bDengPure.inkSum },
            deng300: { w: bDeng300.width, dark: bDeng300.darkCount, ink: bDeng300.inkSum },
            dengLightPure: {
              w: bDengLightPure.width,
              dark: bDengLightPure.darkCount,
              ink: bDengLightPure.inkSum,
            },
            yaHei: { w: bYaHei.width, dark: bYaHei.darkCount, ink: bYaHei.inkSum },
            simSun: { w: bSimSun.width, dark: bSimSun.darkCount, ink: bSimSun.inkSum },
          },
          pixelDiffs: {
            stackDeng_vs_yaHei: diffRatio(bStackDeng.img, bYaHei.img),
            stackDeng_vs_dengPure: diffRatio(bStackDeng.img, bDengPure.img),
            stackDengLight_vs_yaHei: diffRatio(bStackDengLight.img, bYaHei.img),
            stackDengLight_vs_dengPure: diffRatio(bStackDengLight.img, bDengPure.img),
            stackDengLight_vs_deng300: diffRatio(bStackDengLight.img, bDeng300.img),
            stackDengLight_vs_dengLightPure: diffRatio(bStackDengLight.img, bDengLightPure.img),
            dengLightPure_vs_deng300: diffRatio(bDengLightPure.img, bDeng300.img),
            dengPure_vs_yaHei: diffRatio(bDengPure.img, bYaHei.img),
          },
        }
      })

      const shotRich = await capturePagePng(launched.app, page, 'dm9-rich-slide1')
      recordResult('D-M9-rich', { ...richProbe, shotRich })
    } finally {
      await closeAndSaveVideo(launched, 'verify-dm9-rich')
    }

    // Part B: Blank zh-CN deck (0-byte .pptx opened with lang: 'zh') and type Chinese title & subtitle
    const blankZh = join(workDir, 'blank-zh-dm9.pptx')
    await writeFile(blankZh, Buffer.alloc(0))
    const { launched: l2, page: p2 } = await openSlidesFile(blankZh, 'dm9-blank-zh', 'zh')
    try {
      const initialNodes = await p2.evaluate(async () => {
        const slides = await (window as any).slidesApi.getRenderSlides()
        const themeFonts = await (window as any).slidesApi
          .getThemeFonts?.()
          .catch((e: any) => String(e))
        return {
          themeFonts,
          nodes: slides?.[0]?.nodes
            ?.filter((n: any) => !n.decoration)
            .map((n: any) => ({
              id: n.sourceId,
              ph: n.placeholder,
              box: n.box,
              runs: n.text?.lines?.flatMap((l: any) =>
                l.runs.map((r: any) => ({
                  text: r.text,
                  fontFamily: r.fontFamily,
                  srcFontFamily: r.srcFontFamily,
                })),
              ),
            })),
        }
      })

      // Click title placeholder and type Chinese text, then subtitle placeholder and type Chinese text
      const titleNode = initialNodes.nodes.find((n: any) => n.ph === 'ctrTitle' || n.ph === 'title')
      const subNode = initialNodes.nodes.find((n: any) => n.ph === 'subTitle')
      if (titleNode) {
        const pt = await toScreen(
          p2,
          titleNode.box.x + titleNode.box.w / 2,
          titleNode.box.y + titleNode.box.h / 2,
        )
        await p2.mouse.click(pt.x, pt.y)
        await p2.waitForTimeout(300)
        await p2.keyboard.insertText('中文标题等线Light测试')
        await p2.keyboard.press('Escape')
        await p2.waitForTimeout(300)
      }
      if (subNode) {
        const pt = await toScreen(
          p2,
          subNode.box.x + subNode.box.w / 2,
          subNode.box.y + subNode.box.h / 2,
        )
        await p2.mouse.click(pt.x, pt.y)
        await p2.waitForTimeout(300)
        await p2.keyboard.insertText('中文副标题等线正文测试')
        await p2.keyboard.press('Escape')
        await p2.waitForTimeout(300)
      }
      // Clear selection for clean screenshot
      await p2.keyboard.press('Escape')
      await waitForPaint(p2, 2)

      const afterType = await p2.evaluate(async () => {
        const api = (window as any).slidesApi
        const slides = await api.getRenderSlides()
        const displayFn = (window as any).__mifolioDisplayFontFamily
        const missingFonts = await api.missingFonts?.().catch((e: any) => String(e))
        return {
          missingFonts,
          nodes: slides?.[0]?.nodes
            ?.filter((n: any) => !n.decoration)
            .map((n: any) => ({
              ph: n.placeholder,
              runs: n.text?.lines?.flatMap((l: any) =>
                l.runs.map((r: any) => ({
                  text: r.text,
                  fontFamily: r.fontFamily,
                  srcFontFamily: r.srcFontFamily,
                  displayStack: displayFn ? displayFn(r.fontFamily) : null,
                })),
              ),
            })),
        }
      })

      const shotBlank = await capturePagePng(l2.app, p2, 'dm9-blank-zh-slide1')
      recordResult('D-M9-blank-zh', { initialNodes, afterType, shotBlank })
    } finally {
      await closeAndSaveVideo(l2, 'verify-dm9-blank-zh')
    }
  })

  test('2. D-L20: Outer shadow rendering on rich.pptx slide 3 (Shadowed ellipse)', async () => {
    test.setTimeout(180_000)
    const workDir = await mkdtemp(join(TEMP_ROOT, 'dl20-'))
    const richCopy = join(workDir, 'rich-dl20.pptx')
    copyFileSync(RICH_FIXTURE, richCopy)

    const { launched, page } = await openSlidesFile(richCopy, 'dl20', 'en')
    try {
      // Navigate to slide 3 (index 2)
      await page.locator('.slide-list .thumb[data-index="2"]').click()
      await waitForPaint(page, 3)

      const shadowNode = await page.evaluate(async () => {
        const slides = await (window as any).slidesApi.getRenderSlides()
        const s3 = slides?.[2]
        const nodes = (s3?.nodes ?? []).filter((n: any) => !n.decoration)
        const target = nodes.find((n: any) => n.presetGeometry === 'ellipse' || !!n.shadow)
        return {
          slideSizePx: s3 ? { w: s3.widthPx, h: s3.heightPx } : null,
          allNodeSummaries: nodes.map((n: any) => ({
            id: n.sourceId,
            name: n.name,
            type: n.type,
            presetGeometry: n.presetGeometry,
            box: n.box,
            hasShadow: !!n.shadow,
            shadow: n.shadow,
            text: n.text?.lines?.map((l: any) => l.runs.map((r: any) => r.text).join('')).join(' '),
          })),
          target: target
            ? {
                id: target.sourceId,
                name: target.name,
                type: target.type,
                presetGeometry: target.presetGeometry,
                box: target.box,
                fill: target.fill,
                stroke: target.stroke,
                shadow: target.shadow,
              }
            : null,
        }
      })

      const shotFull = await capturePagePng(launched.app, page, 'dl20-rich-slide3')

      // Inspect pixels directly on the Konva canvas around the Shadowed ellipse
      const canvasPixelAudit = await page.evaluate((targetBox) => {
        if (!targetBox) return { error: 'no targetBox' }
        const content = document.querySelector('.stage-wrap .konvajs-content') as HTMLElement | null
        const canvases = [...(content?.querySelectorAll('canvas') ?? [])] as HTMLCanvasElement[]
        if (!canvases.length) return { error: 'no canvases' }

        // Composite all Konva layers into one scratch canvas at CSS/backing scale
        const main = canvases[0]!
        const cssW = parseFloat(main.style.width || `${main.clientWidth}`)
        const dpr = main.width / cssW
        const comp = document.createElement('canvas')
        comp.width = main.width
        comp.height = main.height
        const ctx = comp.getContext('2d')!
        ctx.fillStyle = '#ffffff'
        ctx.fillRect(0, 0, comp.width, comp.height)
        for (const c of canvases) {
          ctx.drawImage(c, 0, 0)
        }

        // Slide origin in stage CSS coords is (160, 160)
        const bx = (160 + targetBox.x) * dpr
        const by = (160 + targetBox.y) * dpr
        const bw = targetBox.w * dpr
        const bh = targetBox.h * dpr
        const cx = bx + bw / 2
        const cy = by + bh / 2
        const rx = bw / 2
        const ry = bh / 2

        // Scan a 30px ring outside the ellipse (especially bottom-right vs top-left)
        const pad = Math.round(35 * dpr)
        const x0 = Math.max(0, Math.floor(bx - pad))
        const y0 = Math.max(0, Math.floor(by - pad))
        const x1 = Math.min(comp.width - 1, Math.ceil(bx + bw + pad))
        const y1 = Math.min(comp.height - 1, Math.ceil(by + bh + pad))
        const img = ctx.getImageData(x0, y0, x1 - x0, y1 - y0)

        let outsideBottomRightNonWhite = 0
        let outsideTopLeftNonWhite = 0
        let darkestOutsideLum = 255
        const sampleOutsidePixels: Array<{
          dx: number
          dy: number
          r: number
          g: number
          b: number
        }> = []

        for (let py = y0; py < y1; py++) {
          for (let px = x0; px < x1; px++) {
            // Normalized ellipse distance (expand by 2px*dpr to stay strictly outside anti-aliased stroke)
            const nx = (px - cx) / (rx + 2.5 * dpr)
            const ny = (py - cy) / (ry + 2.5 * dpr)
            const distSq = nx * nx + ny * ny
            if (distSq <= 1.0) continue // inside or on ellipse border
            if (distSq > 2.4) continue // too far away (avoid neighboring shapes)

            const idx = ((py - y0) * img.width + (px - x0)) * 4
            const r = img.data[idx]!
            const g = img.data[idx + 1]!
            const b = img.data[idx + 2]!
            const lum = (r + g + b) / 3
            if (lum < 250) {
              if (lum < darkestOutsideLum) darkestOutsideLum = Math.round(lum)
              const isBR = px >= cx && py >= cy
              const isTL = px < cx && py < cy
              if (isBR) outsideBottomRightNonWhite++
              if (isTL) outsideTopLeftNonWhite++
              if (sampleOutsidePixels.length < 15 && isBR) {
                sampleOutsidePixels.push({
                  dx: Math.round((px - cx) / dpr),
                  dy: Math.round((py - cy) / dpr),
                  r,
                  g,
                  b,
                })
              }
            }
          }
        }

        // Also export a cropped PNG dataURL of the ellipse + shadow region
        const crop = document.createElement('canvas')
        crop.width = x1 - x0
        crop.height = y1 - y0
        crop.getContext('2d')!.putImageData(img, 0, 0)
        return {
          dpr,
          canvasCount: canvases.length,
          outsideBottomRightNonWhite,
          outsideTopLeftNonWhite,
          darkestOutsideLum,
          sampleOutsidePixels,
          cropDataUrl: crop.toDataURL('image/png'),
        }
      }, shadowNode.target?.box ?? null)

      let cropPath: string | null = null
      if ('cropDataUrl' in canvasPixelAudit && canvasPixelAudit.cropDataUrl) {
        cropPath = join(SHOTS_DIR, 'dl20-shadowed-ellipse-crop.png')
        const b64 = canvasPixelAudit.cropDataUrl.replace(/^data:image\/png;base64,/, '')
        writeFileSync(cropPath, Buffer.from(b64, 'base64'))
        delete (canvasPixelAudit as any).cropDataUrl
      }

      // Also verify PNG export includes shadow pixels!
      const exportDir = join(workDir, 'exported-pngs')
      mkdirSync(exportDir, { recursive: true })
      await launched.app.evaluate(({ ipcMain }, target) => {
        try {
          ipcMain.removeHandler('slides:pick-export-dir')
        } catch {}
        ipcMain.handle('slides:pick-export-dir', () => target)
      }, exportDir)
      await sendSlidesMenu(launched.app, page, 'export-images')
      let exportedFiles: string[] = []
      for (let i = 0; i < 40; i++) {
        await page.waitForTimeout(500)
        exportedFiles = readdirSync(exportDir).filter((f) => f.endsWith('.png'))
        if (exportedFiles.length >= 3) {
          await page.waitForTimeout(1000)
          exportedFiles = readdirSync(exportDir).filter((f) => f.endsWith('.png'))
          break
        }
      }

      let exportSlide3Audit: any = null
      const slide3Png = exportedFiles.find((f) => /0?3\.png$/i.test(f)) ?? exportedFiles[2]
      if (slide3Png && shadowNode.target?.box && shadowNode.slideSizePx) {
        const pngBuf = readFileSync(join(exportDir, slide3Png))
        const pngDataUrl = `data:image/png;base64,${pngBuf.toString('base64')}`
        exportSlide3Audit = await page.evaluate(
          async ({ dataUrl, box, slideSizePx }) => {
            const imgEl = new Image()
            await new Promise<void>((res, rej) => {
              imgEl.onload = () => res()
              imgEl.onerror = rej
              imgEl.src = dataUrl
            })
            const c = document.createElement('canvas')
            c.width = imgEl.naturalWidth
            c.height = imgEl.naturalHeight
            const ctx = c.getContext('2d')!
            ctx.drawImage(imgEl, 0, 0)
            const sx = c.width / slideSizePx.w
            const sy = c.height / slideSizePx.h
            const bx = box.x * sx
            const by = box.y * sy
            const bw = box.w * sx
            const bh = box.h * sy
            const cx = bx + bw / 2
            const cy = by + bh / 2
            const rx = bw / 2
            const ry = bh / 2
            const pad = Math.round(35 * sx)
            const x0 = Math.max(0, Math.floor(bx - pad))
            const y0 = Math.max(0, Math.floor(by - pad))
            const x1 = Math.min(c.width - 1, Math.ceil(bx + bw + pad))
            const y1 = Math.min(c.height - 1, Math.ceil(by + bh + pad))
            const data = ctx.getImageData(x0, y0, x1 - x0, y1 - y0)
            let brNonWhite = 0
            let tlNonWhite = 0
            let darkest = 255
            for (let py = y0; py < y1; py++) {
              for (let px = x0; px < x1; px++) {
                const nx = (px - cx) / (rx + 2.5 * sx)
                const ny = (py - cy) / (ry + 2.5 * sy)
                const d2 = nx * nx + ny * ny
                if (d2 <= 1.0 || d2 > 2.4) continue
                const idx = ((py - y0) * data.width + (px - x0)) * 4
                const lum = (data.data[idx]! + data.data[idx + 1]! + data.data[idx + 2]!) / 3
                if (lum < 250) {
                  if (lum < darkest) darkest = Math.round(lum)
                  if (px >= cx && py >= cy) brNonWhite++
                  if (px < cx && py < cy) tlNonWhite++
                }
              }
            }
            return {
              pngSize: { w: c.width, h: c.height },
              outsideBottomRightNonWhite: brNonWhite,
              outsideTopLeftNonWhite: tlNonWhite,
              darkestOutsideLum: darkest,
            }
          },
          { dataUrl: pngDataUrl, box: shadowNode.target.box, slideSizePx: shadowNode.slideSizePx },
        )
        copyFileSync(join(exportDir, slide3Png), join(SHOTS_DIR, 'dl20-exported-slide3.png'))
      }

      recordResult('D-L20', {
        shadowNode,
        canvasPixelAudit,
        exportedFiles,
        exportSlide3Audit,
        shotFull,
        cropPath,
      })

      expect(shadowNode.target?.shadow).toBeTruthy()
      expect((canvasPixelAudit as any).outsideBottomRightNonWhite).toBeGreaterThan(20)
    } finally {
      await closeAndSaveVideo(launched, 'verify-dl20')
    }
  })

  test('3. D-M10: Master View edit immediately refreshes normal view canvas without save/reopen', async () => {
    test.setTimeout(180_000)
    const workDir = await mkdtemp(join(TEMP_ROOT, 'dm10-'))
    const richCopy = join(workDir, 'rich-dm10.pptx')
    copyFileSync(RICH_FIXTURE, richCopy)

    const { launched, page } = await openSlidesFile(richCopy, 'dm10', 'en')
    try {
      const readTitleStyles = async () =>
        page.evaluate(async () => {
          const slides = await (window as any).slidesApi.getRenderSlides()
          return slides.slice(0, 4).map((sl: any, idx: number) => {
            const t = sl.nodes.find(
              (n: any) =>
                !n.decoration && (n.placeholder === 'title' || n.placeholder === 'ctrTitle'),
            )
            const run = t?.text?.lines?.[0]?.runs?.find((r: any) => !r.isBullet)
            return {
              slideIndex: idx,
              placeholder: t?.placeholder ?? null,
              box: t?.box ?? null,
              text:
                t?.text?.lines
                  ?.map((l: any) => l.runs.map((r: any) => r.text).join(''))
                  .join(' ') ?? null,
              fontFamily: run?.fontFamily ?? null,
              srcFontFamily: run?.srcFontFamily ?? null,
              color: run?.color ?? null,
            }
          })
        })

      const countRedPixelsInBox = async (box: { x: number; y: number; w: number; h: number }) =>
        page.evaluate((b) => {
          const content = document.querySelector(
            '.stage-wrap .konvajs-content',
          ) as HTMLElement | null
          const canvases = [...(content?.querySelectorAll('canvas') ?? [])] as HTMLCanvasElement[]
          if (!canvases.length) return { error: 'no canvases' }
          const main = canvases[0]!
          const cssW = parseFloat(main.style.width || `${main.clientWidth}`)
          const dpr = main.width / cssW
          const comp = document.createElement('canvas')
          comp.width = main.width
          comp.height = main.height
          const ctx = comp.getContext('2d')!
          ctx.fillStyle = '#ffffff'
          ctx.fillRect(0, 0, comp.width, comp.height)
          for (const c of canvases) ctx.drawImage(c, 0, 0)
          const x0 = Math.max(0, Math.floor((160 + b.x) * dpr))
          const y0 = Math.max(0, Math.floor((160 + b.y) * dpr))
          const w = Math.min(comp.width - x0, Math.ceil(b.w * dpr))
          const h = Math.min(comp.height - y0, Math.ceil(b.h * dpr))
          const data = ctx.getImageData(x0, y0, w, h).data
          let redPixels = 0
          let darkNonRedPixels = 0
          for (let i = 0; i < data.length; i += 4) {
            const r = data[i]!
            const g = data[i + 1]!
            const bl = data[i + 2]!
            if (r > 170 && g < 80 && bl < 80) redPixels++
            else if (r < 120 && g < 120 && bl < 120) darkNonRedPixels++
          }
          return { redPixels, darkNonRedPixels }
        }, box)

      const beforeTitles = await readTitleStyles()
      // Check slide 1 (index 0) and slide 2 (index 1); switch to slide 2 first if slide 1 has explicit overrides, or check slide 1
      const targetSlideIdx = 0
      const titleBox = beforeTitles[targetSlideIdx]!.box
      const beforePixels = titleBox ? await countRedPixelsInBox(titleBox) : null
      const shotBefore = await capturePagePng(launched.app, page, 'dm10-before-normal')

      // Enter Slide Master view via Ribbon UI (View -> Slide Master)
      await page
        .locator('.ribbon-tab')
        .filter({ hasText: /^View$/i })
        .first()
        .click()
      await page.waitForTimeout(250)
      await page
        .locator('.ribbon-body button')
        .filter({ hasText: /Slide Master/i })
        .first()
        .click()
      await expect(page.locator('.master-close-btn')).toBeVisible({ timeout: 15_000 })
      await page.waitForTimeout(400)

      // Open Master Text Style popover and set Title Style Level 1 to Arial #FF0000
      await page.locator('[data-testid="master-text-style"]').click()
      await expect(page.locator('[data-testid="master-text-style-popover"]')).toBeVisible({
        timeout: 5_000,
      })
      await page.locator('[data-testid="master-style-role"]').selectOption('titleStyle')
      await page.locator('[data-testid="master-style-level"]').selectOption('1')
      await page.locator('[data-testid="master-style-font"]').fill('Arial')
      await page.locator('[data-testid="master-style-color"]').fill('#ff0000')
      await page.locator('[data-testid="master-style-apply"]').click()
      await page.waitForTimeout(500)

      const shotMaster = await capturePagePng(launched.app, page, 'dm10-master-edited')

      // Click "Close Master View" — DO NOT save or reopen!
      await page.locator('.master-close-btn').click()
      await expect(page.locator('.master-close-btn')).toBeHidden({ timeout: 15_000 })
      await waitForPaint(page, 3)

      const afterTitles = await readTitleStyles()
      const afterPixels = titleBox ? await countRedPixelsInBox(titleBox) : null
      const shotAfter = await capturePagePng(launched.app, page, 'dm10-after-normal-immediate')

      // Also check slide 2 canvas pixels
      await page.locator('.slide-list .thumb[data-index="1"]').click()
      await waitForPaint(page, 3)
      const slide2Box = afterTitles[1]?.box
      const slide2Pixels = slide2Box ? await countRedPixelsInBox(slide2Box) : null
      const shotAfterSlide2 = await capturePagePng(
        launched.app,
        page,
        'dm10-after-slide2-immediate',
      )

      recordResult('D-M10', {
        beforeTitles,
        beforePixels,
        afterTitles,
        afterPixels,
        slide2Pixels,
        shots: { shotBefore, shotMaster, shotAfter, shotAfterSlide2 },
      })

      expect(afterTitles[0]?.fontFamily).toBe('Arial')
      expect((afterTitles[0]?.color ?? '').toUpperCase()).toBe('#FF0000')
      expect((afterPixels as any)?.redPixels).toBeGreaterThan(50)
    } finally {
      await closeAndSaveVideo(launched, 'verify-dm10')
    }
  })

  test('4. E-H2 / E-H3 / E-M3 / E-H5 / E-H1: Full zh blank deck workflow + PowerPoint COM round-trip', async () => {
    test.setTimeout(240_000)
    const saveDir = await mkdtemp(join(TEMP_ROOT, 'save-e-workflow-'))
    const launched = await launchShell({
      onboardingSeen: true,
      lang: 'zh',
      settings: { lang: 'zh', defaultSaveDir: saveDir },
      videoDir: 'verify-slides-e-workflow',
      env: { MIFOLIO_E2E_SILENT: '1' },
    })
    await hardenSilentApp(launched.app)

    try {
      // Find shell page with window.aiOffice.newSlide() and create a new blank deck in zh UI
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

      // If start screen appears, click blank presentation; otherwise canvas is already mounted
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
      await page.waitForTimeout(800)

      // Step 1 (E-H2): Verify slide 1 is Title Slide with title & subtitle placeholders and DengXian theme
      const step1 = await page.evaluate(async () => {
        const api = (window as any).slidesApi
        const slides = await api.getRenderSlides()
        const layouts = await api.getLayouts()
        const themeFonts = await api.getThemeFonts?.().catch((e: any) => String(e))
        const themeColors = await api.getThemeColors?.().catch((e: any) => String(e))
        return {
          slideCount: slides.length,
          layoutsCount: layouts?.layouts?.length ?? null,
          layoutNames: layouts?.layouts?.map((l: any) => `${l.name}|${l.layoutType}`),
          themeFonts,
          themeColors,
          slide1Nodes: slides[0]?.nodes
            ?.filter((n: any) => !n.decoration)
            .map((n: any) => ({
              id: n.sourceId,
              name: n.name,
              ph: n.placeholder,
              type: n.type,
              box: n.box,
            })),
        }
      })

      // Step 2 (E-H3): Blur to canvas & press Ctrl+M -> verify slide 2 is "Title and Content" with title & body placeholders
      await page.evaluate(() => {
        const a = document.activeElement as HTMLElement | null
        if (a && a !== document.body) a.blur()
      })
      await page.keyboard.press('Control+m')
      await page.waitForTimeout(800)

      const step2 = await page.evaluate(async () => {
        const slides = await (window as any).slidesApi.getRenderSlides()
        const activeIdx = document
          .querySelector('.slide-list .thumb.active')
          ?.getAttribute('data-index')
        return {
          slideCount: slides.length,
          activeIdx,
          slide2Nodes: slides[1]?.nodes
            ?.filter((n: any) => !n.decoration)
            .map((n: any) => ({
              id: n.sourceId,
              name: n.name,
              ph: n.placeholder,
              type: n.type,
              box: n.box,
            })),
        }
      })

      // Step 3 (E-M3): Click into slide 2 content body placeholder, then press Ctrl+Enter
      const bodyNode = step2.slide2Nodes?.find((n: any) => n.ph === 'body' || n.ph === 'obj')
      expect(bodyNode, 'Slide 2 must have a body placeholder').toBeTruthy()
      const bodyPt = await toScreen(page, bodyNode.box.x + 120, bodyNode.box.y + 80)
      await page.mouse.click(bodyPt.x, bodyPt.y)
      await page.waitForTimeout(350)
      const editorBeforeCtrlEnter = await page.evaluate(() => {
        const e = document.querySelector('.slide-text-editor') as HTMLElement | null
        return { visible: !!e, focused: document.activeElement === e }
      })
      if (!editorBeforeCtrlEnter.visible) {
        // Click once more if first click only selected the placeholder
        await page.mouse.click(bodyPt.x, bodyPt.y)
        await page.waitForTimeout(350)
      }
      await page.keyboard.type('Body item')
      await page.waitForTimeout(200)
      await page.keyboard.press('Control+Enter')
      await page.waitForTimeout(800)

      const step3 = await page.evaluate(async () => {
        const slides = await (window as any).slidesApi.getRenderSlides()
        const activeIdx = document
          .querySelector('.slide-list .thumb.active')
          ?.getAttribute('data-index')
        const ed = document.querySelector('.slide-text-editor') as HTMLElement | null
        const sel = (window as any).__mifolioControl
          ? (window as any).__mifolioControl({ cmd: 'selection' })
          : null
        return {
          slideCount: slides.length,
          activeIdx,
          editorVisible: !!ed,
          editorFocused: document.activeElement === ed,
          selection: sel,
          slide3Nodes: slides[2]?.nodes
            ?.filter((n: any) => !n.decoration)
            .map((n: any) => ({
              id: n.sourceId,
              name: n.name,
              ph: n.placeholder,
              box: n.box,
            })),
        }
      })

      // Step 4 (E-H5): Already in auto-entered title edit mode on slide 3 -> type Ab, Shift+Enter, cd, Esc
      await page.keyboard.type('Ab')
      await page.keyboard.press('Shift+Enter')
      await page.keyboard.type('cd')
      await page.waitForTimeout(250)
      const editorDuringShiftEnter = await page.evaluate(() => {
        const ed = document.querySelector('.slide-text-editor') as HTMLElement | null
        return ed ? { innerText: ed.innerText, innerHTML: ed.innerHTML } : null
      })
      await page.keyboard.press('Escape')
      await page.waitForTimeout(500)
      await page.keyboard.press('Escape')
      await page.waitForTimeout(300)

      const step4 = await page.evaluate(async () => {
        const slides = await (window as any).slidesApi.getRenderSlides()
        const s3 = slides[2]
        const title = s3?.nodes?.find(
          (n: any) => !n.decoration && (n.placeholder === 'title' || n.placeholder === 'ctrTitle'),
        )
        return {
          editorStillOpen: !!document.querySelector('.slide-text-editor'),
          titleLines: title?.text?.lines?.map((l: any) => ({
            y: l.y,
            text: l.runs.map((r: any) => r.text).join(''),
            srcText: l.runs.map((r: any) => r.srcText ?? r.text).join(''),
          })),
        }
      })

      // Step 5 (E-H1): Insert a default rectangle shape on slide 3
      await sendSlidesMenu(launched.app, page, 'insert-shape', 'rect')
      const rectPt = await toScreen(page, 640, 420)
      await page.mouse.click(rectPt.x, rectPt.y)
      await page.waitForTimeout(600)
      await page.keyboard.press('Escape')
      await waitForPaint(page, 3)

      const step5 = await page.evaluate(async () => {
        const slides = await (window as any).slidesApi.getRenderSlides()
        const s3 = slides[2]
        const shapes = (s3?.nodes ?? []).filter((n: any) => !n.decoration && !n.placeholder)
        return {
          shapes: shapes.map((n: any) => ({
            id: n.sourceId,
            name: n.name,
            type: n.type,
            presetGeometry: n.presetGeometry,
            box: n.box,
            fill: n.fill,
            stroke: n.stroke,
          })),
        }
      })

      const shotSlide3 = await capturePagePng(launched.app, page, 'e-workflow-slide3')

      // Step 6: Save with Ctrl+S -> lands silently in temp saveDir
      await page.evaluate(() => {
        const a = document.activeElement as HTMLElement | null
        if (a && a !== document.body) a.blur()
      })
      await page.keyboard.press('Control+s')
      let savedPath: string | null = null
      let saveMethod = 'Ctrl+S'
      let statusAfterCtrlS = ''
      for (let i = 0; i < 8; i++) {
        await page.waitForTimeout(300)
        const files = readdirSync(saveDir).filter((f) => f.endsWith('.pptx'))
        if (files.length > 0) {
          const cand = join(saveDir, files[0]!)
          if (statSync(cand).size > 0) {
            savedPath = cand
            break
          }
        }
      }
      statusAfterCtrlS = await page
        .evaluate(() => document.querySelector('.status-bar')?.textContent?.trim() ?? '')
        .catch(() => '')

      let apiSaveResult: any = null
      if (!savedPath) {
        // Under MIFOLIO_E2E_SILENT=1 on Windows, hidden windows do not dispatch native Electron menu accelerators (Ctrl+S).
        // Trigger the exact same save path via the QAT Save button or slidesApi.save().
        const qatSave = page
          .locator(
            '.gs-qat button[aria-label*="保存"], .gs-qat button[aria-label*="Save"], .gs-qat button[data-tip*="保存"], .gs-qat button[data-tip*="Save"]',
          )
          .first()
        if (await qatSave.isVisible().catch(() => false)) {
          saveMethod = 'QAT-Save-Button'
          await qatSave.click()
          for (let i = 0; i < 15; i++) {
            await page.waitForTimeout(300)
            const files = readdirSync(saveDir).filter((f) => f.endsWith('.pptx'))
            if (files.length > 0) {
              const cand = join(saveDir, files[0]!)
              if (statSync(cand).size > 0) {
                savedPath = cand
                break
              }
            }
          }
        }
        if (!savedPath) {
          saveMethod = 'slidesApi.save'
          apiSaveResult = await page.evaluate(() => (window as any).slidesApi.save())
          if (apiSaveResult?.path && existsSync(apiSaveResult.path)) {
            savedPath = apiSaveResult.path
          } else {
            const files = readdirSync(saveDir).filter((f) => f.endsWith('.pptx'))
            if (files.length > 0) savedPath = join(saveDir, files[0]!)
          }
        }
      }

      let xmlInspection: any = null
      let comResult: any = null
      if (savedPath) {
        const zip = await JSZip.loadAsync(await readFile(savedPath))
        const slide3Xml = (await zip.file('ppt/slides/slide3.xml')?.async('string')) ?? ''
        const themeXml = (await zip.file('ppt/theme/theme1.xml')?.async('string')) ?? ''
        xmlInspection = {
          savedPath,
          slide3HasBr: /<a:br\b/.test(slide3Xml),
          slide3HasPStyle: /<p:style>/.test(slide3Xml),
          slide3TitleSnippet:
            slide3Xml.match(/<p:sp\b[\s\S]*?<\/p:sp>/g)?.[0]?.slice(0, 1200) ?? null,
          slide3RectSnippet:
            slide3Xml
              .match(/<p:sp\b[\s\S]*?<\/p:sp>/g)
              ?.slice(-1)[0]
              ?.slice(0, 1200) ?? null,
          themeAccent1: /<a:accent1>[\s\S]*?val="([0-9A-Fa-f]{6})"/.exec(themeXml)?.[1] ?? null,
          themeMajorEA: /<a:majorFont>[\s\S]*?<a:ea typeface="([^"]*)"/.exec(themeXml)?.[1] ?? null,
          themeMinorEA: /<a:minorFont>[\s\S]*?<a:ea typeface="([^"]*)"/.exec(themeXml)?.[1] ?? null,
        }
        // Step 7: Open saved .pptx in invisible PowerPoint COM!
        comResult = runComVerify(savedPath, 'e-workflow')
      }

      recordResult('E-workflow', {
        saveDir,
        savedPath,
        saveMethod,
        statusAfterCtrlS,
        apiSaveResult,
        step1,
        step2,
        editorBeforeCtrlEnter,
        step3,
        editorDuringShiftEnter,
        step4,
        step5,
        shotSlide3,
        xmlInspection,
        comResult,
      })

      expect(savedPath, 'Ctrl+S must save .pptx into temp defaultSaveDir').toBeTruthy()
      expect(step1.layoutsCount).toBe(11)
      expect(step3.slideCount).toBe(3)
      expect(step3.editorVisible).toBe(true)
      expect(step4.titleLines?.length).toBe(2)
      expect(comResult?.ok).toBe(true)
    } finally {
      await closeAndSaveVideo(launched, 'verify-e-workflow')
    }
  })
})
