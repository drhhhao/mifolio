/**
 * Sheets Alt KeyTip sequences with precise before/after state (one fresh sheet per sequence).
 * Writes results/suite-chrome/keytips.json -> sheets-seq2
 */
import { test } from '@playwright/test'
import { close, launch, newDoc, record } from './lib'

test.setTimeout(300_000)

const SEQS: Array<[string, string, string[]]> = [
  ['Alt H B A (all borders)', 'A1', ['Alt', 'h', 'b', 'a']],
  ['Alt H M C (merge & center)', 'A1:B1', ['Alt', 'h', 'm', 'c']],
  ['Alt H O I (autofit col width)', 'A1', ['Alt', 'h', 'o', 'i']],
  ['Alt W F F (freeze panes)', 'C3', ['Alt', 'w', 'f', 'f']],
  ['Alt N T (insert table)', 'A1:B3', ['Alt', 'n', 't']],
  ['Alt A T (filter)', 'A1:B3', ['Alt', 'a', 't']],
  ['Alt H 1 (bold)', 'A1', ['Alt', 'h', '1']],
  ['Alt P O L (landscape)', 'A1', ['Alt', 'p', 'o', 'l']],
  ['Alt H F C (font color)', 'A1', ['Alt', 'h', 'f', 'c']],
  ['Alt H H (fill color)', 'A1', ['Alt', 'h', 'h']],
]

test('sheets keytip sequences (precise)', async () => {
  const s = await launch('kt2-sheets')
  const out: any = {}
  try {
    for (const [name, range, keys] of SEQS) {
      const p = await newDoc(s, 'sheets')
      await p.evaluate((r) => {
        const api = (window as any).__mifolioDebug.univerAPI
        const ws = api.getActiveWorkbook().getActiveSheet()
        ws.getRange('A1:B3').setValues([
          ['Header long text value', 'B'],
          ['x', 1],
          ['y', 2],
        ])
        ws.getRange(r).activate()
      }, range)
      await p.waitForTimeout(400)
      const state = () =>
        p.evaluate(() => {
          const api = (window as any).__mifolioDebug.univerAPI
          const wb = api.getActiveWorkbook()
          const ws = wb.getActiveSheet()
          const st = (a: string) => {
            try {
              return ws.getRange(a).getCellStyleData?.() ?? null
            } catch {
              return null
            }
          }
          let filter = null
          try {
            filter = ws.getFilter?.()?.getRange?.()?.getA1Notation?.() ?? null
          } catch {}
          return {
            sel: wb.getActiveRange()?.getA1Notation(),
            a1: ws.getRange('A1').getValue(),
            c3: ws.getRange('C3').getValue(),
            a1Style: st('A1'),
            freeze: ws.getFreeze?.(),
            merges: ws.getMergedRanges?.().map((m: any) => m.getA1Notation()),
            colA: ws.getColumnWidth?.(0),
            filter,
            dialogs: Array.from(document.querySelectorAll<HTMLElement>('[role="dialog"], .modal, [role="menu"], .gs-dd'))
              .filter((e) => e.getBoundingClientRect().width > 0)
              .map((e) => e.innerText.replace(/\s+/g, ' ').slice(0, 120)),
            badges: Array.from(document.querySelectorAll<HTMLElement>('[data-keytip]')).map((b) => b.dataset.keytip),
            editorOpen: !!Array.from(document.querySelectorAll<HTMLElement>('[data-u-comp*="editor"], .univer-editor-container')).find(
              (e) => e.getBoundingClientRect().width > 0 && (e.innerText || '').trim().length > 0,
            ),
          }
        })
      const before = await state()
      const steps: any[] = []
      for (const k of keys) {
        await p.keyboard.press(k)
        await p.waitForTimeout(300)
        const st = await state()
        steps.push({ key: k, badges: st.badges?.length, dialogs: st.dialogs, editorOpen: st.editorOpen })
      }
      const after = await state()
      // commit whatever might have leaked into a cell editor
      await p.keyboard.press('Enter')
      await p.waitForTimeout(300)
      const committed = await state()
      out[name] = { before, steps, after, afterEnter: { a1: committed.a1, c3: committed.c3, sel: committed.sel } }
      await p.keyboard.press('Escape')
    }
  } finally {
    record('keytips', 'sheets-seq2', out)
    await close(s, 'kt2-sheets')
  }
})
