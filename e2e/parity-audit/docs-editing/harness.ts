/**
 * Silent Mifolio Docs harness for the docs-editing parity audit.
 * Records actual behaviour (no assertions on parity).
 */
import { type ElectronApplication, type Page } from '@playwright/test'
import { mkdirSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { launchShell, waitForPageWithUrl, type LaunchedApp } from '../../helpers'

export const OUT = resolve(__dirname, '../results/docs-editing')
export const SAVE_ROOT = 'C:/Users/Administrator/AppData/Local/Temp/parity/docs-editing/saves'

export interface Step {
  k?: string
  t?: string
  tc?: string
  sel?: [number, number]
  dbl?: number
  tri?: number
  ctrlclick?: number
}
export interface Case {
  id: string
  group: string
  desc: string
  paras: string[]
  sel: number | [number, number]
  steps: Step[]
}

const KEY_NAMES: Record<string, string> = {
  '=': 'Equal',
  '-': 'Minus',
  ',': 'Comma',
  '.': 'Period',
  '/': 'Slash',
  ';': 'Semicolon',
  "'": 'Quote',
  '[': 'BracketLeft',
  ']': 'BracketRight',
  '\\': 'Backslash',
  '`': 'Backquote',
  NumPlus: 'NumpadAdd',
  NumMinus: 'NumpadSubtract',
  NumMul: 'NumpadMultiply',
  NumDiv: 'NumpadDivide',
  Num5: 'Numpad5',
  Esc: 'Escape',
  Left: 'ArrowLeft',
  Right: 'ArrowRight',
  Up: 'ArrowUp',
  Down: 'ArrowDown',
}

/** 'Ctrl+Shift+.' -> 'Control+Shift+Period' */
export function pwKey(chord: string): string {
  const parts = chord.endsWith('++') ? [...chord.slice(0, -2).split('+'), '+'] : chord.split('+')
  const key = parts.pop() as string
  const mods = parts.map((m) => (m === 'Ctrl' ? 'Control' : m))
  let name: string
  if (/^[A-Z]$/.test(key)) name = `Key${key}`
  else if (/^[0-9]$/.test(key)) name = `Digit${key}`
  else name = KEY_NAMES[key] ?? key
  return [...mods, name].join('+')
}

export async function launchDocs(label: string): Promise<{ launched: LaunchedApp; app: ElectronApplication; ed: Page }> {
  mkdirSync(OUT, { recursive: true })
  // keep untitled-document saves out of the user's Documents folder
  const saveDir = join(SAVE_ROOT, label)
  mkdirSync(saveDir, { recursive: true })
  const launched = await launchShell({
    onboardingSeen: true,
    settings: { defaultSaveDir: saveDir },
    videoDir: `pa-docs-editing-${label}`,
    env: { MIFOLIO_E2E_SILENT: '1' },
  })
  const { app, page } = launched
  // never let a stray chord pop a native dialog or open a browser
  await app.evaluate(({ dialog, shell }) => {
    const g = globalThis as unknown as { __paCalls: string[] }
    g.__paCalls = []
    const rec = (name: string) => (...args: unknown[]) => {
      g.__paCalls.push(name + ':' + JSON.stringify(args.slice(-1)).slice(0, 120))
    }
    dialog.showOpenDialog = (async (...a: unknown[]) => {
      rec('showOpenDialog')(...a)
      return { canceled: true, filePaths: [] }
    }) as typeof dialog.showOpenDialog
    dialog.showSaveDialog = (async (...a: unknown[]) => {
      rec('showSaveDialog')(...a)
      return { canceled: true, filePath: undefined }
    }) as typeof dialog.showSaveDialog
    dialog.showMessageBox = (async (...a: unknown[]) => {
      rec('showMessageBox')(...a)
      return { response: 1, checkboxChecked: false }
    }) as typeof dialog.showMessageBox
    shell.openExternal = (async (...a: unknown[]) => {
      rec('openExternal')(...a)
    }) as typeof shell.openExternal
  })
  await page.locator('.quick-card').first().click()
  const ed = await waitForPageWithUrl(app, '://docs/')
  await ed.locator('.doc-page[contenteditable="true"]').waitFor({ timeout: 30_000 })
  await ed.locator('.doc-page[contenteditable="true"]').click()
  await ed.waitForTimeout(500)
  return { launched, app, ed }
}

export async function mainCalls(app: ElectronApplication): Promise<string[]> {
  return app.evaluate(() => {
    const g = globalThis as unknown as { __paCalls: string[] }
    const c = g.__paCalls.slice()
    g.__paCalls.length = 0
    return c
  })
}

/** replace the document with plain paragraphs and a fresh undo history */
export async function resetDoc(ed: Page, paras: string[]): Promise<void> {
  await ed.evaluate((paras) => {
    const e = (window as any).__aidocs.editor
    const st = e.state
    const json = {
      type: 'doc',
      content: paras.map((p: string) => ({
        type: 'docParagraph',
        ...(p ? { content: [{ type: 'text', text: p }] } : {}),
      })),
    }
    const doc = e.schema.nodeFromJSON(json)
    const S = st.constructor
    const ns = S.create({ doc, plugins: st.plugins })
    e.view.updateState(ns)
    e.view.focus()
  }, paras)
}

/** Word char offset -> PM position, over the current textblocks */
export async function setSel(ed: Page, a: number, b: number): Promise<void> {
  await ed.evaluate(
    ({ a, b }) => {
      const e = (window as any).__aidocs.editor
      const blocks: { start: number; len: number }[] = []
      e.state.doc.descendants((n: any, pos: number) => {
        if (n.isTextblock) {
          blocks.push({ start: pos + 1, len: n.content.size })
          return false
        }
        return true
      })
      const map = (off: number) => {
        let w = 0
        for (const bl of blocks) {
          if (off <= w + bl.len) return bl.start + (off - w)
          w += bl.len + 1
        }
        const last = blocks[blocks.length - 1]
        return last.start + last.len
      }
      e.commands.focus()
      e.commands.setTextSelection({ from: map(a), to: map(b) })
    },
    { a, b },
  )
}

async function offsetCoords(ed: Page, off: number): Promise<{ x: number; y: number }> {
  return ed.evaluate((off) => {
    const e = (window as any).__aidocs.editor
    const blocks: { start: number; len: number }[] = []
    e.state.doc.descendants((n: any, pos: number) => {
      if (n.isTextblock) {
        blocks.push({ start: pos + 1, len: n.content.size })
        return false
      }
      return true
    })
    let w = 0
    let pos = 1
    for (const bl of blocks) {
      if (off <= w + bl.len) {
        pos = bl.start + (off - w)
        break
      }
      w += bl.len + 1
    }
    const dom = e.view.domAtPos(pos)
    ;(dom.node.nodeType === 1 ? dom.node : dom.node.parentElement)?.scrollIntoView?.({ block: 'center' })
    const c1 = e.view.coordsAtPos(pos, 1)
    const c2 = e.view.coordsAtPos(pos + 1, -1)
    return { x: (c1.left + c2.left) / 2, y: (c1.top + c1.bottom) / 2 }
  }, off)
}

export async function runStep(ed: Page, st: Step): Promise<void> {
  if (st.k !== undefined) {
    await ed.keyboard.press(pwKey(st.k))
    await ed.waitForTimeout(120)
  } else if (st.t !== undefined) {
    await ed.keyboard.type(st.t, { delay: 25 })
    await ed.waitForTimeout(150)
  } else if (st.tc !== undefined) {
    await ed.keyboard.type(st.tc, { delay: 25 })
    await ed.waitForTimeout(150)
  } else if (st.sel) {
    await setSel(ed, st.sel[0], st.sel[1])
  } else if (st.dbl !== undefined) {
    const p = await offsetCoords(ed, st.dbl)
    await ed.mouse.dblclick(p.x, p.y)
    await ed.waitForTimeout(150)
  } else if (st.tri !== undefined) {
    const p = await offsetCoords(ed, st.tri)
    await ed.mouse.click(p.x, p.y, { clickCount: 3 })
    await ed.waitForTimeout(150)
  } else if (st.ctrlclick !== undefined) {
    const p = await offsetCoords(ed, st.ctrlclick)
    await ed.keyboard.down('Control')
    await ed.mouse.click(p.x, p.y)
    await ed.keyboard.up('Control')
    await ed.waitForTimeout(150)
  }
}

/** Word-style marked text + paragraph attrs + runs */
export async function snap(ed: Page): Promise<any> {
  return ed.evaluate(() => {
    const e = (window as any).__aidocs.editor
    const st = e.state
    const { from, to } = st.selection
    let out = ''
    let fromDone = false
    let toDone = false
    const markAt = (pos: number) => {
      if (!fromDone && from <= pos) {
        fromDone = true
        if (from === to) {
          toDone = true
          out += '|'
          return
        }
        out += '['
      }
      if (fromDone && !toDone && to <= pos) {
        toDone = true
        out += ']'
      }
    }
    const NOISE = new Set(['docxIndex', 'docxEpoch', 'aiChanged', 'bidi', 'bidiInherited', 'bidiInferred', 'pageBreakBefore', 'permEditable'])
    const clean = (attrs: Record<string, unknown>) => {
      const o: Record<string, unknown> = {}
      for (const [k, v] of Object.entries(attrs ?? {})) {
        if (v === null || v === false || v === undefined || NOISE.has(k)) continue
        if (Array.isArray(v) && v.length === 0) continue
        o[k] = v
      }
      if (attrs?.pageBreakBefore) o.pageBreakBefore = true
      return o
    }
    const mapChar = (c: string) =>
      c === '\u00a0' ? '\u237d' : c === '\u00ad' ? '\u00ac' : c === '\t' ? '\u2192' : c
    const paras: any[] = []
    const runs: any[] = []
    st.doc.descendants((n: any, pos: number) => {
      if (!n.isTextblock) return true
      paras.push({ type: n.type.name, attrs: clean(n.attrs), text: n.textContent })
      let p = pos + 1
      n.forEach((child: any) => {
        if (child.isText) {
          const text = child.text as string
          const marks = child.marks.map((m: any) => {
            const a = clean(m.attrs)
            return Object.keys(a).length ? `${m.type.name}${JSON.stringify(a)}` : m.type.name
          })
          runs.push({ text, marks: marks.join(' ') })
          for (let i = 0; i < text.length; i++) {
            markAt(p + i)
            out += mapChar(text[i])
          }
          p += text.length
        } else {
          markAt(p)
          const a = clean(child.attrs)
          if (child.type.name === 'hardBreak') {
            const kind = String(a.type ?? a.kind ?? a.breakType ?? '')
            out += kind.includes('page') ? '\u240c' : kind.includes('column') ? '\u205e' : '\u21b5'
            runs.push({ text: '<hardBreak>', marks: JSON.stringify(a) })
          } else {
            out += `{${child.type.name}}`
            runs.push({ text: `<${child.type.name}>`, marks: JSON.stringify(a).slice(0, 200) })
          }
          p += child.nodeSize
        }
      })
      markAt(p)
      out += '\u00b6'
      return false
    })
    markAt(Number.MAX_SAFE_INTEGER)
    const vis = (el: Element) => {
      const r = (el as HTMLElement).getBoundingClientRect()
      return r.width > 0 && r.height > 0
    }
    const ui = [...document.querySelectorAll('[role="dialog"],[role="alertdialog"],[aria-modal="true"],[role="menu"]')]
      .filter(vis)
      .map((el) => `${el.getAttribute('role')}:${(el.getAttribute('aria-label') ?? (el as HTMLElement).className ?? '').toString().slice(0, 60)}`)
    const active = document.activeElement
    return {
      text: out,
      selType: st.selection.constructor?.name ?? '',
      storedMarks: (st.storedMarks ?? []).map((m: any) => m.type.name),
      paras,
      runs,
      ui,
      active: active ? `${active.tagName}.${String((active as HTMLElement).className).slice(0, 40)}` : '',
    }
  })
}

export async function closeStray(ed: Page): Promise<void> {
  const open = await ed
    .evaluate(() =>
      [...document.querySelectorAll('[role="dialog"],[role="alertdialog"],[aria-modal="true"],[role="menu"]')].some((el) => {
        const r = (el as HTMLElement).getBoundingClientRect()
        return r.width > 0 && r.height > 0
      }),
    )
    .catch(() => false)
  await ed.keyboard.press('Escape')
  await ed.waitForTimeout(60)
  if (open) {
    await ed.keyboard.press('Escape')
    await ed.waitForTimeout(150)
    await ed.keyboard.press('Escape')
    await ed.waitForTimeout(150)
  }
}

export async function runCase(ed: Page, c: Case): Promise<any> {
  await closeStray(ed)
  await resetDoc(ed, c.paras)
  const s = Array.isArray(c.sel) ? c.sel : [c.sel, c.sel]
  await setSel(ed, s[0], s[1])
  await ed.waitForTimeout(80)
  const errors: string[] = []
  for (const st of c.steps) {
    try {
      await runStep(ed, st)
    } catch (err) {
      errors.push(String(err).slice(0, 200))
    }
  }
  await ed.waitForTimeout(250)
  const r = await snap(ed)
  if (errors.length) r.errors = errors
  // leave extend mode / painter etc.
  await closeStray(ed)
  return r
}

export function writeJson(name: string, data: unknown): void {
  mkdirSync(OUT, { recursive: true })
  writeFileSync(join(OUT, name), JSON.stringify(data, null, 1))
}
