import { test } from '@playwright/test'
import { join } from 'node:path'
import { openWorkbook, closeSession, uv, settle, saveJson, snap, saveWorkbook, TMP } from './lib'

/**
 * Excel -> Mifolio: open excel-complex.xlsx (built by excel-build-complex.ps1),
 * record what Mifolio shows, then make one edit and save so
 * excel-readback-complex.ps1 can check what survived the round trip.
 */
test('open an Excel-built workbook, read it, edit one cell and save', async () => {
  test.setTimeout(240_000)
  const s = await openWorkbook('complex', join(TMP, 'excel-complex.xlsx'))
  const page = s.sheets
  const out: Record<string, unknown> = { file: s.file }
  const step = async (name: string, body: string) => {
    try { out[name] = await uv(page, body) } catch (e) { out[name] = { error: String(e).slice(0, 300) } }
  }
  try {
    await settle(page, 2500)
    await step('sheets', `return wb.getSheets().map((w) => w.getSheetName())`)
    await step('cells', `
      const d = wb.getSheetByName('Data'); const o = {}
      for (const a of ['A1','A2','C2','D2','A22','C22','F2','F3','F4','F5','F6','F7','F8','F10','H1']) { const r = d.getRange(a); o[a] = { f: r.getFormula(), v: r.getRawValue() ?? null, text: r.getDisplayValue() } }
      return o`)
    await step('merges', `return wb.getSheetByName('Data').getMergedRanges().map((r) => r.getA1Notation())`)
    await step('freeze', `const d = wb.getSheetByName('Data'); return { freeze: d.getFreeze(), rows: d.getFrozenRows(), cols: d.getFrozenColumns() }`)
    await step('hidden', `const d = wb.getSheetByName('Data'); return { row25: d.isRowHiddenByUser ? d.isRowHiddenByUser(24) : null, colK: d.isColumnHiddenByUser ? d.isColumnHiddenByUser(10) : null }`)
    await step('cf', `return wb.getSheetByName('Data').getConditionalFormattingRules().map((r) => ({ type: r.rule.type, sub: r.rule.subType ?? null, ranges: r.ranges }))`)
    await step('dv', `return wb.getSheetByName('Data').getDataValidations().map((d) => ({ type: d.getCriteriaType(), f1: d.getCriteriaValues?.() ?? null, ranges: d.getRanges().map((x) => x.getA1Notation()) }))`)
    await step('names', `return wb.getDefinedNames().map((n) => n.getName() + '=' + n.getFormulaOrRefString())`)
    await step('tables', `try { return wb.getTableList().map((t) => ({ name: t.name, range: t.range })) } catch (e) { return String(e) }`)
    await step('notes', `try { const n = wb.getSheetByName('Data').getRange('A1').getNote?.(); return n ?? null } catch (e) { return String(e) }`)
    await step('pivot', `const p = wb.getSheetByName('Pivot'); if (!p) return 'no sheet'; const r = p.getRange('A3:B7'); return { v: r.getRawValues(), d: r.getDisplayValues() }`)
    await snap(s.app, 'excel-complex-data.png')
    try { await uv(page, `wb.setActiveSheet(wb.getSheetByName('Pivot'))`); await page.waitForTimeout(800); await snap(s.app, 'excel-complex-pivot.png'); await uv(page, `wb.setActiveSheet(wb.getSheetByName('Data'))`) } catch {}
    await uv(page, `await wb.getSheetByName('Data').getRange('M1').setValue('edited')`)
    await page.waitForTimeout(500)
    out.saved = await saveWorkbook(s)
    await saveJson('mifolio-open-complex.json', out)
  } finally {
    await saveJson('mifolio-open-complex.json', out)
    await closeSession(s, 'complex')
  }
})
