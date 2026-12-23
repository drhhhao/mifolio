import { test } from '@playwright/test'
import { openWorkbook, closeSession, uv, settle, saveJson, snap, saveWorkbook, focusGrid } from './lib'

/**
 * Mifolio -> Excel: build a workbook with formulas, formats, merge, freeze,
 * hidden row/col, outline group, CF (scale/bar/icons/formula), list DV,
 * defined name and a table (Ctrl+T), save, then excel-readback-features.ps1
 * opens the saved file (path recorded in mifolio-save-features.json).
 */
test('build features in Mifolio and save xlsx', async () => {
  test.setTimeout(240_000)
  const s = await openWorkbook('features')
  const page = s.sheets
  const log: Record<string, unknown> = { file: s.file }
  const step = async (name: string, body: string) => {
    try { log[name] = (await uv(page, body)) ?? 'ok' } catch (e) { log[name] = { error: String(e).slice(0, 300) } }
  }
  try {
    await focusGrid(page)
    await step('data', `
      const S = (v) => ({ v, t: 1 }), N = (v) => ({ v, t: 2 })
      await ws.getRange(0, 0, 6, 4).setValues([
        [S('Item'), S('Qty'), S('Price'), S('Status')],
        [S('Pen'), N(3), N(1.5), S('open')],
        [S('Book'), N(10), N(12.25), S('done')],
        [S('Bag'), N(1), N(45), S('open')],
        [S('Cup'), N(6), N(3.2), S('hold')],
        [S('Ink'), N(4), N(8), S('done')],
      ])
      ws.getRange('C2:C6').setNumberFormat('#,##0.00')
      await ws.getRange('F1').setValue(45306); ws.getRange('F1').setNumberFormat('yyyy-mm-dd')
      await ws.getRange('F2').setValue(0.256); ws.getRange('F2').setNumberFormat('0.0%')
      await ws.getRange('F3').setValue(-1234.5); ws.getRange('F3').setNumberFormat('#,##0.00;[Red](#,##0.00)')
      ws.getRange('A1:D1').setFontWeight('bold'); ws.getRange('A1:D1').setBackground('#FFFF00')`)
    await step('formulas', `
      const f = { G2: '=B2*C2', G3: '=SUM(B2:B6)', G4: '=VLOOKUP("Bag",A2:C6,3,FALSE)', G5: '=IF(B2>2,"many","few")', G6: '=XLOOKUP("Cup",A2:A6,B2:B6)', G7: '=SEQUENCE(2)', G10: '=SUM(Prices)', G11: '=COUNTIF(D2:D6,"open")', G12: '=TEXT(F1,"yyyy年m月d日")', G13: '=LET(a,2,a*3)' }
      wb.insertDefinedName('Prices', 'Sheet1!$C$2:$C$6')
      for (const [a, v] of Object.entries(f)) await ws.getRange(a).setValue(v)`)
    await step('merge', `ws.getRange('I1:J2').merge(); await ws.getRange('I1').setValue({ v: 'merged', t: 1 })`)
    await step('freeze', `ws.setFrozenRows(1); ws.setFrozenColumns(1); return ws.getFreeze()`)
    await step('hide', `ws.hideRows(14, 1); ws.hideColumns(7, 1)`) // row 15, column H
    await step('cf', `
      const E = api.Enum
      ws.addConditionalFormattingRule(ws.newConditionalFormattingRule().setColorScale([{ index: 0, color: '#F8696B', value: { type: 'min' } }, { index: 1, color: '#63BE7B', value: { type: 'max' } }]).setRanges([ws.getRange('B2:B6').getRange()]).build())
      ws.addConditionalFormattingRule(ws.newConditionalFormattingRule().setDataBar({ min: { type: 'min' }, max: { type: 'max' }, positiveColor: '#638EC6', nativeColor: '#FF0000', isShowValue: true }).setRanges([ws.getRange('C2:C6').getRange()]).build())
      ws.addConditionalFormattingRule(ws.newConditionalFormattingRule().setIconSet({ iconConfigs: [
        { iconType: E.ConditionFormatIconSetTypeEnum.threeArrows, iconId: '0', operator: E.ConditionFormatNumberOperatorEnum.greaterThanOrEqual, value: { type: E.ConditionFormatValueTypeEnum.percent, value: 67 } },
        { iconType: E.ConditionFormatIconSetTypeEnum.threeArrows, iconId: '1', operator: E.ConditionFormatNumberOperatorEnum.greaterThanOrEqual, value: { type: E.ConditionFormatValueTypeEnum.percent, value: 33 } },
        { iconType: E.ConditionFormatIconSetTypeEnum.threeArrows, iconId: '2', operator: E.ConditionFormatNumberOperatorEnum.lessThanOrEqual, value: { type: E.ConditionFormatValueTypeEnum.percent, value: 33 } } ], isShowValue: true }).setRanges([ws.getRange('G2:G6').getRange()]).build())
      ws.addConditionalFormattingRule(ws.newConditionalFormattingRule().whenFormulaSatisfied('=$D2="done"').setBackground('#C6EFCE').setRanges([ws.getRange('A2:A6').getRange()]).build())
      return ws.getConditionalFormattingRules().length`)
    await step('dv', `const rule = api.newDataValidation().requireValueInList(['open', 'done', 'hold']).build(); ws.getRange('D2:D6').setDataValidation(rule); return ws.getDataValidations().length`)
    // outline group rows 17-19 with Excel's Alt+Shift+Right
    await uv(page, `for (let r = 16; r < 19; r++) await ws.getRange(r, 0).setValue(r + 1); ws.getRange('A17:A19').activate()`)
    await page.keyboard.press('Shift+Space'); await page.waitForTimeout(200)
    await page.keyboard.press('Alt+Shift+ArrowRight'); await page.waitForTimeout(600)
    log.outlineDialog = await page.evaluate(() => (document.querySelector('[role="dialog"]') as HTMLElement | null)?.innerText.slice(0, 100) ?? null)
    if (log.outlineDialog) { await page.keyboard.press('Enter'); await page.waitForTimeout(400) }
    // table with Ctrl+T on A1:D6
    await uv(page, `ws.getRange('A1:D6').activate()`)
    await page.keyboard.press('Control+t'); await page.waitForTimeout(800)
    log.tableDialog = await page.evaluate(() => (document.querySelector('[role="dialog"]') as HTMLElement | null)?.innerText.slice(0, 160) ?? null)
    if (log.tableDialog) { await page.keyboard.press('Enter'); await page.waitForTimeout(800) }
    await step('tables', `try { return wb.getTableList().map((t) => ({ name: t.name, range: t.range })) } catch (e) { return String(e) }`)
    // structured reference formula after table exists
    await step('structRef', `const t = wb.getTableList()[0]; if (!t) return 'no table'; await ws.getRange('G14').setValue('=SUM(' + t.name + '[Qty])'); return t.name`)
    await settle(page, 2000)
    await step('readback', `const r = ws.getRange('G1:G14'); return { v: r.getRawValues().map((x) => x[0]), f: r.getFormulas().map((x) => x[0]) }`)
    await snap(s.app, 'features-built.png')
    log.saved = await saveWorkbook(s)
    await saveJson('mifolio-save-features.json', log)
  } finally {
    await saveJson('mifolio-save-features.json', log)
    await closeSession(s, 'features')
  }
})

test('freeze panes + hidden + merge only (no LET) saved for Excel', async () => {
  test.setTimeout(120_000)
  const s = await openWorkbook('freeze')
  const page = s.sheets
  const log: Record<string, unknown> = { file: s.file }
  try {
    await uv(page, `for (let r = 0; r < 10; r++) await ws.getRange(r, 0).setValue(r + 1); ws.setFrozenRows(1); ws.setFrozenColumns(1)`)
    log.freeze = await uv(page, `return { f: ws.getFreeze(), r: ws.getFrozenRows(), c: ws.getFrozenColumns() }`)
    log.saved = await saveWorkbook(s)
    await saveJson('mifolio-save-freeze.json', log)
  } finally { await saveJson('mifolio-save-freeze.json', log); await closeSession(s, 'freeze') }
})
