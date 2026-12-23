import { test } from '@playwright/test'
import { Recorder, attempt, clickSelect, closeSession, openBlankWorkbook, press, state, typeText } from './harness'
import type { Session } from './harness'

test('Go To dialog: Enter vs button', async () => {
  const rec = new Recorder('goto.json')
  let s: Session | undefined
  try {
    s = await openBlankWorkbook('goto')
    const k = s
    await attempt(rec, 'F5, type D10, Enter', async () => {
      await clickSelect(k, 'A1')
      await press(k, 'F5')
      await k.sheets.waitForTimeout(400)
      const focused = await k.sheets.evaluate(() => `${document.activeElement?.tagName}.${(document.activeElement as HTMLElement | null)?.className ?? ''}`)
      await typeText(k, 'D10')
      await press(k, 'Enter')
      await k.sheets.waitForTimeout(400)
      const st = await state(k)
      return { excel: 'D10 selected', focusedInDialog: focused, active: st.active, ranges: st.ranges }
    })
    await attempt(rec, 'F5, type B3:C4, click Go button', async () => {
      await clickSelect(k, 'A1')
      await press(k, 'F5')
      await k.sheets.waitForTimeout(400)
      await typeText(k, 'B3:C4')
      const btn = k.sheets.locator('.dialog-backdrop button').filter({ hasText: /^定位$|^确定$|^Go/ }).last()
      const label = (await btn.count()) ? await btn.innerText() : null
      if (label) await btn.click()
      await k.sheets.waitForTimeout(400)
      const st = await state(k)
      return { excel: 'B3:C4 selected, active B3', button: label, active: st.active, ranges: st.ranges }
    })
    await attempt(rec, 'Name box C7 via keyboard Enter', async () => {
      const box = k.sheets.locator('[data-u-comp="defined-name"] input')
      await box.click()
      await k.sheets.keyboard.press('Control+a')
      await typeText(k, 'C7')
      await press(k, 'Enter')
      await k.sheets.waitForTimeout(400)
      const st = await state(k)
      return { excel: 'C7 selected', active: st.active, ranges: st.ranges }
    })
  } finally {
    await rec.flush()
    await closeSession(s, 'goto')
  }
})
