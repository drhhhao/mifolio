import { test } from '@playwright/test'
import { Recorder, attempt, cell, clickSelect, closeSession, onSheet, openBlankWorkbook, overlays, press, snap, state } from './harness'
import type { Session } from './harness'

/** One fresh workbook per chord group so a leftover panel cannot swallow keys. */
const seed = `
  const rows = [['Name','Qty'],['a',1],['b',2],['c',3]]
  for (let r = 0; r < rows.length; r++) for (let c = 0; c < 2; c++) await sheet.getRange(r, c).setValue(rows[r][c])
  return 1`

const probe = async (k: Session) => ({
  overlays: (await overlays(k)).filter((o) => !o.startsWith('svg') && !o.includes('删除 复制 重命名')).slice(0, 4),
  sheets: await onSheet<string[]>(k, `return wb.getSheets().map((x) => x.getSheetName())`),
  drawings: await onSheet<unknown>(k, `try { return (sheet.getImages?.() ?? []).length } catch (e) { return String(e).slice(0,80) }`),
  charts: await k.sheets.evaluate(() => document.querySelectorAll('[class*="chart"]').length),
  statusLeft: await k.sheets.evaluate(() => (document.querySelector('.status-left') as HTMLElement | null)?.innerText ?? null),
  ribbonHeight: await k.sheets.evaluate(() => (document.querySelector('[data-ribbon-body]') as HTMLElement | null)?.getBoundingClientRect().height ?? null),
  state: await state(k),
})

const GROUPS: { tag: string; keys: [string, string, string?][] }[] = [
  { tag: 'g1', keys: [['A2', 'Shift+F2', 'note editor opens on A2'], ['B5', 'Alt+Equal', 'B5 gets =SUM(B2:B4) in edit mode']] },
  { tag: 'g2', keys: [['A2', 'Control+Backquote', 'show formulas toggles'], ['A2', 'Control+Shift+u', 'formula bar expands']] },
  { tag: 'g3', keys: [['A2', 'F11', 'chart sheet Chart1 from A1:B4'], ['A2', 'Alt+F1', 'embedded chart from A1:B4']] },
  { tag: 'g4', keys: [['A1:B4', 'Control+Shift+F3', 'Create Names from Selection dialog'], ['A2', 'Control+l', 'Create Table dialog']] },
  { tag: 'g5', keys: [['A2', 'Control+F1', 'ribbon collapses'], ['A2', 'Control+Digit8', 'outline symbols toggle (no visible change)'], ['A2', 'Control+Digit6', 'objects hide/show toggle']] },
  { tag: 'g6', keys: [['A2', 'Alt+Shift+F1', 'new worksheet'], ['A2', 'Control+Shift+F2', 'new threaded comment'], ['A2', 'Control+e', 'flash fill (no pattern -> message)']] },
]

test.describe('sheets-input: command chords (isolated)', () => {
  for (const g of GROUPS) {
    test(`chords ${g.tag}`, async () => {
      const rec = new Recorder(`command-keys2-${g.tag}.json`)
      let s: Session | undefined
      try {
        s = await openBlankWorkbook(`cmd-${g.tag}`)
        const k = s
        await onSheet(k, seed)
        for (const [ref, key, excel] of g.keys) {
          await attempt(rec, key, async () => {
            await clickSelect(k, ref)
            const before = await probe(k)
            await press(k, key)
            await k.sheets.waitForTimeout(700)
            const after = await probe(k)
            await snap(k, `cmd-${g.tag}-${key.replace(/[^a-z0-9]+/gi, '_')}`)
            const b5 = await cell(k, 'B5')
            await press(k, 'Escape')
            await k.sheets.waitForTimeout(200)
            return { excel, before: { overlays: before.overlays, sheets: before.sheets, ribbonHeight: before.ribbonHeight, statusLeft: before.statusLeft }, after: { ...after, B5: b5.formula ?? b5.raw } }
          })
        }
        if (g.tag === 'g2') {
          await attempt(rec, 'formula bar height via ribbon-independent selector', async () => {
            const els = await k.sheets.evaluate(() => [...document.querySelectorAll('[data-u-comp^="formula"]')].map((e) => `${(e as HTMLElement).dataset.uComp}:${Math.round(e.getBoundingClientRect().height)}`))
            return { els }
          })
        }
        if (g.tag === 'g5') {
          await attempt(rec, 'Alt H tips listing', async () => {
            await clickSelect(k, 'A2')
            await k.sheets.keyboard.press('Alt')
            await k.sheets.waitForTimeout(300)
            await k.sheets.keyboard.press('h')
            await k.sheets.waitForTimeout(400)
            const tips = await k.sheets.evaluate(() => [...document.querySelectorAll('[class*="keytip"], [class*="key-tip"], [data-keytip]')].filter((e) => (e as HTMLElement).offsetParent !== null).map((e) => (e as HTMLElement).innerText))
            await press(k, 'Escape', 'Escape', 'Escape')
            return { excel: 'Home KeyTips include O (Format) -> I (AutoFit Column Width)', tips }
          })
        }
      } finally {
        await rec.flush()
        await closeSession(s, `cmd-${g.tag}`)
      }
    })
  }
})
