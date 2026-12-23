import { test } from '@playwright/test'
import { Recorder, attempt, clickSelect, closeSession, onSheet, openBlankWorkbook, press, state, typeText } from './harness'
import type { Session } from './harness'

/** Re-check of reverse moves with a mouse-made selection (primary cell set). */
test('reverse moves and grid-edge jumps with a real selection', async () => {
  const rec = new Recorder('nav2.json')
  let s: Session | undefined
  try {
    s = await openBlankWorkbook('nav2')
    const k = s
    const after = async (start: string, ...keys: string[]) => {
      await clickSelect(k, start)
      await press(k, ...keys)
      const st = await state(k)
      return { active: st.active, ranges: st.ranges, nameBox: st.nameBox }
    }
    await attempt(rec, 'Shift+Enter from B2', async () => ({ excel: 'B1', ...(await after('B2', 'Shift+Enter')) }))
    await attempt(rec, 'Shift+Tab from B2', async () => ({ excel: 'A2', ...(await after('B2', 'Shift+Tab')) }))
    await attempt(rec, 'Enter from B2', async () => ({ excel: 'B3', ...(await after('B2', 'Enter')) }))
    await attempt(rec, 'Shift+Enter cycle in B4:C5', async () => {
      await clickSelect(k, 'B4:C5')
      const seq: string[] = []
      for (let i = 0; i < 4; i++) {
        await press(k, 'Shift+Enter')
        const st = await state(k)
        seq.push(`${st.active}|${st.ranges.join(',')}`)
      }
      return { excel: ['C5', 'C4', 'B5', 'B4'], seq }
    })
    await attempt(rec, 'Shift+Tab cycle in B4:C5', async () => {
      await clickSelect(k, 'B4:C5')
      const seq: string[] = []
      for (let i = 0; i < 4; i++) {
        await press(k, 'Shift+Tab')
        const st = await state(k)
        seq.push(`${st.active}|${st.ranges.join(',')}`)
      }
      return { excel: ['C5', 'B5', 'C4', 'B4'], seq }
    })
    await attempt(rec, 'type then Shift+Enter from B8', async () => {
      await clickSelect(k, 'B8')
      await typeText(k, 'q')
      await press(k, 'Shift+Enter')
      const st = await state(k)
      return { excel: 'B7', active: st.active, B8: await onSheet(k, `return sheet.getRange('B8').getValue()`) }
    })
    await attempt(rec, 'Tab Tab Shift+Enter? (no return-column for Shift+Enter)', async () => ({ excel: 'D9', ...(await after('B10', 'Tab', 'Tab', 'Shift+Enter')) }))
    await attempt(rec, 'Tab, ArrowDown, Enter (arrow breaks the return column)', async () => ({ excel: 'C12 (arrow resets the Tab-start column)', ...(await after('B10', 'Tab', 'ArrowDown', 'Enter')) }))
    await attempt(rec, 'Ctrl+Down on blank column, repeated', async () => {
      await clickSelect(k, 'C2')
      const seq: string[] = []
      for (let i = 0; i < 3; i++) {
        await press(k, 'Control+ArrowDown')
        await k.sheets.waitForTimeout(400)
        seq.push(String((await state(k)).active))
      }
      const max = await onSheet(k, `return [sheet.getMaxRows(), sheet.getMaxColumns()]`)
      return { excel: 'C1048576 on first press', seq, gridSize: max }
    })
    await attempt(rec, 'Ctrl+Right on blank row, repeated', async () => {
      await clickSelect(k, 'C2')
      const seq: string[] = []
      for (let i = 0; i < 3; i++) {
        await press(k, 'Control+ArrowRight')
        await k.sheets.waitForTimeout(400)
        seq.push(String((await state(k)).active))
      }
      const max = await onSheet(k, `return [sheet.getMaxRows(), sheet.getMaxColumns()]`)
      return { excel: 'XFD2 on first press', seq, gridSize: max }
    })
    await attempt(rec, 'Ctrl+End on blank sheet after Ctrl+Down', async () => {
      await press(k, 'Control+End')
      return { excel: 'A1 (nothing used) — Excel: last used cell', active: (await state(k)).active }
    })
  } finally {
    await rec.flush()
    await closeSession(s, 'nav2')
  }
})
