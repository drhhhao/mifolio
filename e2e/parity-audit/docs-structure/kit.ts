/**
 * Parity audit (docs-structure) shared helpers: open a Word-authored fixture in
 * Docs silently, place the caret by paragraph label, press keys over CDP, run a
 * Docs command by id, save in place and copy the saved file to the results dir.
 * Records behaviour; never asserts Word's expectation.
 */
import { type ElectronApplication, type Page } from '@playwright/test'
import { copyFileSync, mkdirSync, mkdtempSync, realpathSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { launchShell, closeAndSaveVideo, waitForPageWithUrl, type LaunchedApp } from '../../helpers'

export const RESULTS = resolve(__dirname, '../results/docs-structure')
export const FIXTURES = 'C:/Users/Administrator/AppData/Local/Temp/parity/docs-structure'
mkdirSync(RESULTS, { recursive: true })

export interface Session {
  dir: string
  docPath: string
  launched: LaunchedApp
  app: ElectronApplication
  page: Page
  close: () => Promise<void>
}

export function writeJson(name: string, data: unknown): void {
  writeFileSync(join(RESULTS, name), JSON.stringify(data, null, 2))
}

/** opens a copy of `fixture` (absolute path) in Docs */
export async function openCopy(fixture: string, name: string, lang = 'en'): Promise<Session> {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'parity-ds-')))
  const docPath = join(dir, name)
  copyFileSync(fixture, docPath)
  const launched = await launchShell({
    onboardingSeen: true,
    settings: { defaultSaveDir: dir },
    videoDir: 'parity-docs-structure',
    openFile: docPath,
    lang,
    env: { MIFOLIO_E2E_SILENT: '1' },
  })
  const page = await waitForPageWithUrl(launched.app, '://docs/')
  await page.locator('.doc-page[contenteditable="true"]').first().waitFor({ timeout: 30_000 })
  await settle(page)
  return {
    dir,
    docPath,
    launched,
    app: launched.app,
    page,
    close: async () => {
      await closeAndSaveVideo(launched, 'parity-docs-structure')
    },
  }
}

/** a new blank document from the home screen */
export async function openBlank(lang = 'en'): Promise<Session> {
  const dir = realpathSync(mkdtempSync(join(tmpdir(), 'parity-ds-blank-')))
  const launched = await launchShell({
    onboardingSeen: true,
    settings: { defaultSaveDir: dir },
    videoDir: 'parity-docs-structure',
    lang,
    env: { MIFOLIO_E2E_SILENT: '1' },
  })
  await launched.page.locator('.quick-card').first().click()
  const page = await waitForPageWithUrl(launched.app, '://docs/')
  await page.locator('.doc-page[contenteditable="true"]').first().waitFor({ timeout: 30_000 })
  await settle(page)
  return {
    dir,
    docPath: '',
    launched,
    app: launched.app,
    page,
    close: async () => {
      await closeAndSaveVideo(launched, 'parity-docs-structure')
    },
  }
}

export async function settle(page: Page, ms = 600): Promise<void> {
  await page.evaluate(() => document.fonts.ready.then(() => undefined)).catch(() => {})
  await page.waitForTimeout(ms)
}

/** runs a Docs command the way the menu bar does */
export const command = (app: ElectronApplication, id: string, payload?: string) =>
  app.evaluate(
    ({ webContents }, [id, payload]) => {
      const wc = webContents.getAllWebContents().find((w) => w.getURL().includes('://docs/'))
      wc?.send('menu:command', id, payload)
      return !!wc
    },
    [id, payload] as [string, string | undefined],
  )

type Ed = {
  state: any
  view: any
  chain: () => any
  commands: any
}

/** caret/selection by paragraph label (first textblock whose text starts with `label`) */
export const place = (
  page: Page,
  label: string,
  how: 'end' | 'start' | 'all' | { at: number } | { from: number; to: number },
) =>
  page.evaluate(
    ([label, how]) => {
      const editor = (window as any).__aidocs.editor as Ed
      let from = -1
      let size = 0
      editor.state.doc.descendants((node: any, pos: number) => {
        if (from >= 0) return false
        if (!node.isTextblock) return true
        if ((node.textContent as string).startsWith(label)) {
          from = pos + 1
          size = node.content.size
        }
        return false
      })
      if (from < 0) return false
      let sel: { from: number; to: number }
      if (how === 'end') sel = { from: from + size, to: from + size }
      else if (how === 'start') sel = { from, to: from }
      else if (how === 'all') sel = { from, to: from + size }
      else if ('at' in (how as any)) sel = { from: from + (how as any).at, to: from + (how as any).at }
      else sel = { from: from + (how as any).from, to: from + (how as any).to }
      editor.view.focus()
      editor.chain().focus().setTextSelection(sel).run()
      return true
    },
    [label, how] as [string, unknown],
  )

/** each top-level-ish textblock: type, text, attrs */
export const blocks = (page: Page) =>
  page.evaluate(() => {
    const editor = (window as any).__aidocs.editor as Ed
    const out: any[] = []
    editor.state.doc.descendants((node: any, pos: number) => {
      if (!node.isTextblock) return true
      const marks: string[] = []
      node.forEach((child: any) => {
        for (const m of child.marks ?? [])
          marks.push(`${m.type.name}:${JSON.stringify(m.attrs).slice(0, 160)}`)
      })
      const attrs: Record<string, unknown> = {}
      for (const [k, v] of Object.entries(node.attrs)) if (v !== null && v !== undefined && v !== false) attrs[k] = v
      out.push({ pos, type: node.type.name, text: node.textContent, attrs, marks: [...new Set(marks)] })
      return false
    })
    return out
  })

export const selectionInfo = (page: Page) =>
  page.evaluate(() => {
    const editor = (window as any).__aidocs.editor as Ed
    const { from, to, empty } = editor.state.selection
    const $from = editor.state.selection.$from
    return {
      from,
      to,
      empty,
      kind: editor.state.selection.constructor?.name,
      parentType: $from.parent.type.name,
      parentText: $from.parent.textContent,
      offset: $from.parentOffset,
    }
  })

/** saves in place and waits for the file to change; returns the copy in the results dir */
export async function saveTo(s: Session, resultName: string): Promise<string> {
  const before = statSync(s.docPath).mtimeMs
  await s.page.evaluate(() => (window as any).__aidocs.save())
  const deadline = Date.now() + 30_000
  while (Date.now() < deadline) {
    await s.page.waitForTimeout(300)
    const now = statSync(s.docPath).mtimeMs
    const edited = await s.page.evaluate(() => (window as any).__aidocs.edited?.() ?? false)
    if (now !== before && !edited) break
  }
  await s.page.waitForTimeout(500)
  const target = join(RESULTS, resultName)
  copyFileSync(s.docPath, target)
  return target
}

export async function snap(s: Session, name: string): Promise<void> {
  await s.page.screenshot({ path: join(RESULTS, name) }).catch((e) => console.log('snap failed', String(e)))
}

export async function press(page: Page, keys: string[], gap = 450): Promise<void> {
  for (const k of keys) {
    await page.keyboard.press(k)
    await page.waitForTimeout(gap)
  }
}
