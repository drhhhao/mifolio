/**
 * Shared helpers for the slides-editing parity audit (silent E2E, records behavior, does not assert).
 * Each test opens a 0-byte .pptx (Mifolio opens it as its blank template under that path, so
 * Save writes back) or a fixture, drives it through CDP keyboard/mouse, and writes JSON results.
 */
import type { ElectronApplication, Page } from '@playwright/test'
import { mkdirSync, writeFileSync, readFileSync, existsSync } from 'node:fs'
import { mkdtemp, readFile, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import JSZip from 'jszip'
import { closeAndSaveVideo, launchShell, waitForPageWithUrl, type LaunchedApp } from '../../helpers'

export const OUT = resolve(__dirname, '../results/slides-editing')
export const SHOTS = join(OUT, 'shots')

export interface Deck {
  launched: LaunchedApp
  app: ElectronApplication
  page: Page
  path: string
}

export async function scratchPptx(name: string, bytes?: Buffer | Uint8Array): Promise<string> {
  const dir = await mkdtemp(join(tmpdir(), 'pa-slides-'))
  const p = join(dir, name)
  await writeFile(p, bytes ?? Buffer.alloc(0))
  return p
}

export async function openDeck(path: string, tag: string): Promise<Deck> {
  mkdirSync(SHOTS, { recursive: true })
  const launched = await launchShell({
    onboardingSeen: true,
    settings: { lang: 'en' },
    openFile: path,
    videoDir: `pa-slides-${tag}`,
    env: { MIFOLIO_E2E_SILENT: '1' },
  })
  const page = await waitForPageWithUrl(launched.app, '://slides/')
  await page.waitForSelector('.ribbon-body', { timeout: 30_000 })
  await page.waitForSelector('.stage-wrap canvas', { timeout: 30_000 })
  await page.waitForTimeout(800)
  return { launched, app: launched.app, page, path }
}

export async function closeDeck(d: Deck, tag: string): Promise<void> {
  await closeAndSaveVideo(d.launched, `pa-slides-${tag}`).catch(() => {})
}

/** Send a menu command id (+payload) the way the native menu does. */
export async function cmd(d: Deck, id: string, payload?: string): Promise<void> {
  const url = await d.page.evaluate(() => window.location.href)
  await d.app.evaluate(
    ({ webContents }, a) => {
      const wc = webContents
        .getAllWebContents()
        .find((w) => !w.isDestroyed() && w.getURL() === a.url)
      wc?.send('slides:menu', a.id, a.payload)
    },
    { url, id, payload },
  )
  await d.page.waitForTimeout(350)
}

export async function renderSlides(d: Deck): Promise<any[]> {
  return (await d.page.evaluate(() => (window as any).slidesApi.getRenderSlides())) ?? []
}

export async function selection(d: Deck): Promise<any> {
  return d.page.evaluate(() => {
    const f = (window as any).__mifolioControl
    return f ? f({ cmd: 'selection' }) : null
  })
}

/** Nodes of a slide trimmed to the interesting fields. */
export function brief(n: any): any {
  const text = n.text?.lines
    ?.map((l: any) => l.runs.filter((r: any) => !r.isBullet).map((r: any) => r.text).join(''))
    .join('|')
  const run0 = n.text?.lines?.[0]?.runs?.find((r: any) => !r.isBullet)
  return {
    id: n.sourceId,
    type: n.type,
    name: n.name,
    ph: n.placeholder,
    box: n.box && {
      x: round(n.box.x),
      y: round(n.box.y),
      w: round(n.box.w),
      h: round(n.box.h),
      rot: n.box.rotationDeg,
    },
    fill: n.fill?.kind === 'solid' ? n.fill.color : n.fill?.kind,
    stroke: n.stroke ? `${n.stroke.color}/${n.stroke.widthPt}` : undefined,
    text,
    run0: run0 && {
      size: run0.fontSizePx ? round((run0.fontSizePx * 72) / 96 / (n.scale ?? 1)) : undefined,
      sizePx: run0.fontSizePx,
      color: run0.color,
      bold: run0.bold,
      italic: run0.italic,
      underline: run0.underline,
      font: run0.fontFamily,
    },
    align: n.text?.lines?.[0]?.align,
    anchor: n.text?.anchor ?? n.text?.vAnchor,
    flipH: n.box?.flipH ?? n.flipH,
    locked: n.locked,
    aspectLocked: n.aspectLocked,
    children: n.children?.map(brief),
  }
}

export const round = (v: number) => (typeof v === 'number' ? Math.round(v * 100) / 100 : v)

export async function nodes(d: Deck, slideIndex: number): Promise<any[]> {
  const all = await renderSlides(d)
  return (all[slideIndex]?.nodes ?? []).filter((n: any) => !n.decoration).map(brief)
}

/** Slide px (96 dpi, FIT_WIDTH viewport) → screen coordinates of the Konva stage. */
export async function toScreen(d: Deck, x: number, y: number): Promise<{ x: number; y: number }> {
  return d.page.evaluate(
    ([sx, sy]) => {
      const content = document.querySelector('.stage-wrap .konvajs-content') as HTMLElement
      const r = content.getBoundingClientRect()
      const canvas = content.querySelector('canvas') as HTMLCanvasElement
      // stage = slide + 160px bleed on each side
      const stageW = parseFloat(canvas.style.width || `${r.width}`)
      const k = r.width / stageW
      const slideW = stageW - 320
      void slideW
      return { x: r.left + (160 + sx) * k, y: r.top + (160 + sy) * k }
    },
    [x, y] as [number, number],
  )
}

export async function stageInfo(d: Deck): Promise<any> {
  return d.page.evaluate(() => {
    const content = document.querySelector('.stage-wrap .konvajs-content') as HTMLElement | null
    const canvas = content?.querySelector('canvas') as HTMLCanvasElement | null
    const r = content?.getBoundingClientRect()
    return {
      rect: r && { l: r.left, t: r.top, w: r.width, h: r.height },
      canvasStyle: canvas && { w: canvas.style.width, h: canvas.style.height },
      inner: { w: window.innerWidth, h: window.innerHeight },
      active: document.activeElement?.className,
    }
  })
}

export async function click(d: Deck, x: number, y: number, mods: string[] = []): Promise<void> {
  const p = await toScreen(d, x, y)
  for (const m of mods) await d.page.keyboard.down(m)
  await d.page.mouse.click(p.x, p.y)
  for (const m of mods.slice().reverse()) await d.page.keyboard.up(m)
  await d.page.waitForTimeout(300)
}

export async function drag(
  d: Deck,
  x1: number,
  y1: number,
  x2: number,
  y2: number,
  mods: string[] = [],
  steps = 12,
): Promise<void> {
  const a = await toScreen(d, x1, y1)
  const b = await toScreen(d, x2, y2)
  await d.page.mouse.move(a.x, a.y)
  for (const m of mods) await d.page.keyboard.down(m)
  await d.page.mouse.down()
  await d.page.mouse.move(a.x + (b.x - a.x) * 0.1, a.y + (b.y - a.y) * 0.1, { steps: 3 })
  await d.page.mouse.move(b.x, b.y, { steps })
  await d.page.mouse.up()
  for (const m of mods.slice().reverse()) await d.page.keyboard.up(m)
  await d.page.waitForTimeout(400)
}

export async function blurToCanvas(d: Deck): Promise<void> {
  await d.page.evaluate(() => {
    const a = document.activeElement as HTMLElement | null
    if (a && a !== document.body) a.blur()
  })
}

export async function key(d: Deck, k: string, wait = 300): Promise<void> {
  await d.page.keyboard.press(k)
  await d.page.waitForTimeout(wait)
}

export async function save(d: Deck): Promise<unknown> {
  const r = await d.page.evaluate(() => (window as any).slidesApi.save())
  await d.page.waitForTimeout(300)
  return r
}

export async function slideXml(path: string, n: number): Promise<string> {
  const zip = await JSZip.loadAsync(await readFile(path))
  return (await zip.file(`ppt/slides/slide${n}.xml`)?.async('string')) ?? ''
}

export async function zipEntry(path: string, entry: string): Promise<string> {
  const zip = await JSZip.loadAsync(await readFile(path))
  return (await zip.file(entry)?.async('string')) ?? ''
}

export async function zipList(path: string): Promise<string[]> {
  const zip = await JSZip.loadAsync(await readFile(path))
  return Object.keys(zip.files)
}

export async function shot(d: Deck, name: string): Promise<void> {
  const url = await d.page.evaluate(() => window.location.href)
  const b64 = await d.app
    .evaluate(async ({ webContents }, u) => {
      const wc = webContents.getAllWebContents().find((w) => !w.isDestroyed() && w.getURL() === u)
      if (!wc) return null
      return (await wc.capturePage()).toPNG().toString('base64')
    }, url)
    .catch(() => null)
  if (b64) writeFileSync(join(SHOTS, `${name}.png`), Buffer.from(b64, 'base64'))
}

/** Merge `data` under `key` into results/<file>.json */
export function record(file: string, key: string, data: unknown): void {
  mkdirSync(OUT, { recursive: true })
  const p = join(OUT, `${file}.json`)
  const cur = existsSync(p) ? JSON.parse(readFileSync(p, 'utf8')) : {}
  cur[key] = data
  writeFileSync(p, JSON.stringify(cur, null, 1))
}

/** Insert a gallery shape by click (default size) or drag in slide px. */
export async function insertShape(
  d: Deck,
  kind: string,
  at: { x: number; y: number; x2?: number; y2?: number },
  mods: string[] = [],
): Promise<void> {
  await cmd(d, kind === 'textbox' ? 'insert-text-box' : 'insert-shape', kind === 'textbox' ? undefined : kind)
  if (at.x2 === undefined) await click(d, at.x, at.y, mods)
  else await drag(d, at.x, at.y, at.x2, at.y2!, mods)
  await d.page.waitForTimeout(400)
}

export async function undoCount(d: Deck): Promise<any> {
  return d.page.evaluate(async () => {
    const api = (window as any).slidesApi
    return api.historyState ? await api.historyState() : null
  })
}

/** Ordered slides of a saved deck: part path, layout name, hidden flag, top-level shape names. */
export async function deckOutline(path: string): Promise<any[]> {
  const zip = await JSZip.loadAsync(await readFile(path))
  const txt = async (p: string) => (await zip.file(p)?.async('string')) ?? ''
  const pres = await txt('ppt/presentation.xml')
  const presRels = await txt('ppt/_rels/presentation.xml.rels')
  const relTarget = (rels: string, id: string) =>
    new RegExp(`<Relationship[^>]*Id="${id}"[^>]*Target="([^"]+)"`).exec(rels)?.[1] ??
    new RegExp(`<Relationship[^>]*Target="([^"]+)"[^>]*Id="${id}"`).exec(rels)?.[1]
  const ids = [...pres.matchAll(/<p:sldId [^>]*r:id="([^"]+)"/g)].map((m) => m[1]!)
  const out: any[] = []
  for (const id of ids) {
    const target = relTarget(presRels, id)!
    const part = `ppt/${target.replace(/^\/?ppt\//, '')}`
    const xml = await txt(part)
    const rels = await txt(part.replace(/slides\/(slide\d+\.xml)$/, 'slides/_rels/$1.rels'))
    const lay = /Target="\.\.\/slideLayouts\/([^"]+)"/.exec(rels)?.[1]
    const layXml = lay ? await txt(`ppt/slideLayouts/${lay}`) : ''
    out.push({
      part,
      layout: /<p:cSld name="([^"]*)"/.exec(layXml)?.[1] ?? lay,
      layoutType: /<p:sldLayout[^>]*\btype="([^"]*)"/.exec(layXml)?.[1],
      hidden: /<p:sld\b[^>]*\bshow="0"/.test(xml),
      shapes: [...xml.matchAll(/<p:cNvPr [^>]*name="([^"]*)"/g)].map((m) => m[1]).slice(1),
      ph: [...xml.matchAll(/<p:ph\b([^>]*)\/?>/g)].map((m) => (/type="([^"]+)"/.exec(m[1]!)?.[1] ?? 'body') + (/idx="(\d+)"/.exec(m[1]!) ? `#${/idx="(\d+)"/.exec(m[1]!)![1]}` : '')),
    })
  }
  return out
}

export const FIXTURE = resolve(__dirname, 'fixtures/fixture.pptx')
export const PIC = resolve(__dirname, 'fixtures/pic.png')

export async function fixtureCopy(name: string): Promise<string> {
  return scratchPptx(name, await readFile(FIXTURE))
}

/** Select slide i via its thumbnail and focus the rail. */
export async function railSelect(d: Deck, i: number): Promise<void> {
  await d.page.locator(`.slide-list .thumb[data-index="${i}"]`).click()
  await d.page.waitForTimeout(250)
}
