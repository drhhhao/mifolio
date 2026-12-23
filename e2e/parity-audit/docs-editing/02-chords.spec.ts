/**
 * Chord sweep: press every chord Word binds (FindKey table) plus a grid of
 * Ctrl / Ctrl+Shift / Ctrl+Alt / Alt / Alt+Shift letters, digits and
 * punctuation, F1-F12 and navigation keys under every modifier, in a
 * silent Mifolio Docs window; record what each did (document diff, selection,
 * dialogs/panes that appeared, main-process dialog/openExternal calls).
 */
import { test, type ElectronApplication, type Page } from '@playwright/test'
import { existsSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { closeAndSaveVideo } from '../../helpers'
import { OUT, closeStray, launchDocs, mainCalls, pwKey, resetDoc, setSel, snap, writeJson } from './harness'

const T1 = ['Alpha beta gamma delta. Second sentence here.', 'Next paragraph text.', 'Third one.']
const wordKeysPath = join(OUT, 'word-keys.json')
const wordKeys: Record<string, { cmd: string }> = existsSync(wordKeysPath)
  ? JSON.parse(readFileSync(wordKeysPath, 'utf8').replace(/^\uFEFF/, ''))
  : {}

const LETTERS = 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'.split('')
const DIGITS = '0123456789'.split('')
const PUNCT = ['=', '-', ',', '.', '/', ';', "'", '[', ']', '\\', '`']
const FKEYS = Array.from({ length: 12 }, (_, i) => `F${i + 1}`)
const NAV = ['Space', 'Enter', 'Tab', 'Backspace', 'Delete', 'Insert', 'Home', 'End', 'PageUp', 'PageDown', 'Left', 'Up', 'Right', 'Down', 'NumPlus', 'NumMinus']
const MODS = ['', 'Shift+', 'Ctrl+', 'Ctrl+Shift+', 'Alt+', 'Alt+Shift+', 'Ctrl+Alt+', 'Ctrl+Alt+Shift+']

/** never pressed in the sweep: they close the window/doc, go full screen or leave the editor */
const RISKY = new Set(['Alt+F4', 'Ctrl+W', 'Ctrl+F4', 'F11', 'Ctrl+N', 'Ctrl+Shift+H', 'Ctrl+Tab', 'Ctrl+Shift+Tab', 'Alt+Shift+F4', 'Ctrl+Alt+F4', 'Alt+Tab', 'Alt+Shift+Tab', 'Ctrl+Alt+Delete', 'Ctrl+Shift+F4', 'Ctrl+Alt+Shift+F4'])

function chordSet(): Map<string, string[]> {
  const batches = new Map<string, Set<string>>()
  const add = (batch: string, c: string) => {
    if (RISKY.has(c)) return
    if (!batches.has(batch)) batches.set(batch, new Set())
    batches.get(batch)!.add(c)
  }
  const batchOf = (c: string) => {
    const key = c.endsWith('++') ? '+' : c.split('+').pop()!
    if (/^F\d+$/.test(key)) return 'fkeys'
    if (NAV.includes(key) || key === 'Esc' || key === 'Num5' || key === 'NumMul' || key === 'NumDiv') return 'nav'
    const mod = c.slice(0, c.length - key.length)
    return mod.replace(/\+$/, '').replace(/\+/g, '-') || 'plain'
  }
  for (const c of Object.keys(wordKeys)) add(batchOf(c), c)
  for (const m of ['Ctrl+', 'Ctrl+Shift+', 'Ctrl+Alt+', 'Alt+Shift+', 'Alt+', 'Ctrl+Alt+Shift+'])
    for (const k of [...LETTERS, ...DIGITS, ...PUNCT]) add(batchOf(m + k), m + k)
  for (const m of MODS) for (const k of FKEYS) add('fkeys', m + k)
  for (const m of MODS) for (const k of NAV) add('nav', m + k)
  const out = new Map<string, string[]>()
  for (const [b, s] of batches) if (b !== 'plain' && b !== 'Shift') out.set(b, [...s])
  // plain/Shift printable chords just type text; F-keys and nav keys are covered above
  return out
}

const UI_RE = /(dialog|pane|panel|popover|menu|dropdown|keytip|find|toast|modal|backstage|picker|gallery|search|print|overlay|flyout|callout|tooltip|sidebar|navigation|thesaurus|spell|comment|zoom)/i

async function uiState(ed: Page): Promise<{ classes: string[]; pageW: number; focus: string; hidden: string }> {
  return ed.evaluate((src) => {
    const re = new RegExp(src, 'i')
    const set = new Set<string>()
    for (const el of document.querySelectorAll('body *')) {
      if (el.closest('.doc-page')) continue
      const cls = typeof (el as HTMLElement).className === 'string' ? (el as HTMLElement).className : ''
      const role = el.getAttribute('role') ?? ''
      const tok = cls.split(/\s+/).find((t) => re.test(t)) ?? (re.test(role) ? `role=${role}` : '')
      if (!tok) continue
      const r = (el as HTMLElement).getBoundingClientRect()
      if (r.width <= 0 || r.height <= 0) continue
      const cs = getComputedStyle(el)
      if (cs.visibility === 'hidden' || cs.display === 'none' || cs.opacity === '0') continue
      set.add(tok + (el.getAttribute('aria-label') ? `[${el.getAttribute('aria-label')!.slice(0, 40)}]` : ''))
    }
    const page = document.querySelector('.doc-page') as HTMLElement | null
    const a = document.activeElement as HTMLElement | null
    return {
      classes: [...set].sort(),
      pageW: Math.round(page?.getBoundingClientRect().width ?? 0),
      focus: a ? `${a.tagName}.${String(a.className).slice(0, 50)}${a.getAttribute('aria-label') ? `[${a.getAttribute('aria-label')}]` : ''}` : '',
      hidden: document.visibilityState,
    }
  }, UI_RE.source)
}

function diffSnap(before: any, after: any): Record<string, unknown> {
  const d: Record<string, unknown> = {}
  if (before.text !== after.text) d.text = after.text
  const pb = JSON.stringify(before.paras.map((p: any) => [p.type, p.attrs]))
  const pa = JSON.stringify(after.paras.map((p: any) => [p.type, p.attrs]))
  if (pb !== pa)
    d.paras = after.paras
      .map((p: any, i: number) => ({ i, type: p.type, attrs: p.attrs }))
      .filter((p: any, i: number) => JSON.stringify([p.type, p.attrs]) !== JSON.stringify([before.paras[i]?.type, before.paras[i]?.attrs]))
  const rb = JSON.stringify(before.runs)
  const ra = JSON.stringify(after.runs)
  if (rb !== ra) d.runs = after.runs.filter((r: any) => r.marks)
  if (JSON.stringify(before.storedMarks) !== JSON.stringify(after.storedMarks)) d.storedMarks = after.storedMarks
  return d
}

async function sweep(app: ElectronApplication, ed: Page, chords: string[]): Promise<Record<string, unknown>> {
  const res: Record<string, unknown> = {}
  for (const chord of chords) {
    try {
      await closeStray(ed)
      await resetDoc(ed, T1)
      await setSel(ed, 6, 10)
      await ed.waitForTimeout(60)
      const b = await snap(ed)
      const ub = await uiState(ed)
      await mainCalls(app)
      await ed.keyboard.press(pwKey(chord))
      await ed.waitForTimeout(350)
      const a = await snap(ed)
      const ua = await uiState(ed)
      const calls = await mainCalls(app)
      const entry: Record<string, unknown> = { ...diffSnap(b, a) }
      const added = ua.classes.filter((c) => !ub.classes.includes(c))
      const removed = ub.classes.filter((c) => !ua.classes.includes(c))
      if (added.length) entry.uiAdded = added
      if (removed.length) entry.uiRemoved = removed
      if (ua.pageW !== ub.pageW) entry.pageW = [ub.pageW, ua.pageW]
      if (ua.focus !== ub.focus) entry.focus = ua.focus
      if (ua.hidden !== 'visible') entry.visibility = ua.hidden
      if (calls.length) entry.main = calls
      if (Object.keys(entry).length === 0) entry.none = true
      res[chord] = entry
    } catch (err) {
      res[chord] = { error: String(err).slice(0, 200) }
    }
    // leave dialogs/keytips/extend mode
    await ed.keyboard.press('Escape').catch(() => {})
    await ed.keyboard.press('Escape').catch(() => {})
    await ed.locator('.doc-page[contenteditable="true"]').first().click({ timeout: 3000 }).catch(() => {})
  }
  return res
}

const BATCHES = chordSet()
const ONLY_BATCH = process.env.PA_BATCH ?? ''
const SKIP = new Set((process.env.PA_SKIP ?? '').split(',').filter(Boolean))
for (const [batch, all] of BATCHES) {
  if (ONLY_BATCH && batch !== ONLY_BATCH) continue
  const chords = all.filter((c) => !SKIP.has(c))
  test(`chord sweep: ${batch} (${chords.length})`, async () => {
    test.setTimeout(90_000 + chords.length * 4_000)
    const { launched, app, ed } = await launchDocs(`chords-${batch}`)
    let res: Record<string, unknown> = {}
    try {
      res = await sweep(app, ed, chords)
    } finally {
      writeJson(`mifolio-chords-${batch}${SKIP.size ? '-rerun' : ''}.json`, res)
      await closeAndSaveVideo(launched, `pa-docs-editing-chords-${batch}`)
    }
  })
}

for (const chord of ONLY_BATCH ? [] : ['Ctrl+N', 'Ctrl+Shift+H', 'Ctrl+Tab', 'Ctrl+W', 'F11']) {
  test(`risky chord in its own window: ${chord}`, async () => {
    test.setTimeout(90_000)
    const { launched, app, ed } = await launchDocs(`risky-${chord.replace(/\W/g, '_')}`)
    const res: Record<string, unknown> = {}
    try {
      await resetDoc(ed, T1)
      await setSel(ed, 6, 10)
      const wc0 = await app.evaluate(({ BrowserWindow, webContents }) => ({
        fullscreen: BrowserWindow.getAllWindows().map((w) => w.isFullScreen()),
        urls: webContents.getAllWebContents().map((w) => w.getURL().replace(/\?.*/, '')),
      }))
      if (chord === 'F11') {
        // do not actually toggle full screen on the user's desktop: read the menu binding only
        res.menu = await app.evaluate(({ Menu }) => {
          const out: string[] = []
          const walk = (items: Electron.MenuItem[]) => {
            for (const it of items) {
              if (it.accelerator === 'F11') out.push(it.label)
              if (it.submenu) walk(it.submenu.items)
            }
          }
          walk(Menu.getApplicationMenu()?.items ?? [])
          return out
        })
      } else {
        await ed.keyboard.press(pwKey(chord))
        await new Promise((r) => setTimeout(r, 1500))
        res.after = await app.evaluate(({ BrowserWindow, webContents }) => ({
          fullscreen: BrowserWindow.getAllWindows().map((w) => w.isFullScreen()),
          urls: webContents.getAllWebContents().map((w) => w.getURL().replace(/\?.*/, '')),
        }))
        res.editorVisible = await ed.evaluate(() => document.visibilityState).catch((e) => String(e))
        res.calls = await mainCalls(app)
      }
      res.before = wc0
    } finally {
      writeJson(`mifolio-risky-${chord.replace(/\W/g, '_')}.json`, res)
      await closeAndSaveVideo(launched, `pa-docs-editing-risky`)
    }
  })
}
