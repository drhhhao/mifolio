import { test } from '@playwright/test'
import { Recorder, cell, closeSession, openBlankWorkbook, press, select, snap, state, typeText } from './harness'
import type { Session } from './harness'

/** Same inputs as the Excel COM probe (FormulaLocal under zh-CN). */
const INPUTS = [
  '1/2', '1-2', '2024/3/5', '3/5/2024', '12:30', '1:2:3 PM', '10%', '$1,234.5', '¥100', '￥100',
  '1e3', '1 1/2', '0 1/2', '(100)', '00123', "'00123", 'TRUE', 'true', '=1/0', '123456789012345678',
  '1.23456789012345678', '-', '+5', '-5', '=A', '１２３', '2024年3月5日', '3月5日', '2024-3-5', '5-Mar',
  'Mar-24', '1,234', '1.5.6', '12:30:45', '24:00', '25:00', '2024/2/30', '.5', '5.', '1E+400',
  '  42  ', '12 %', '$-5', '-$5', '1/2/3', '100%%', '3:', 'TRUE ', '#N/A', '=SUM(1,2)', '1.0', '0.1+0.2',
  '+1+2', '-1+2', '@',
]

async function typeInto(s: Session, ref: string, text: string): Promise<void> {
  await select(s, ref)
  await typeText(s, text)
  await press(s, 'Enter')
  await s.sheets.waitForTimeout(150)
}

test('data type recognition (typed entry)', async () => {
  test.setTimeout(300_000)
  const rec = new Recorder('types.json')
  let s: Session | undefined
  try {
    s = await openBlankWorkbook('types')
    await s.sheets.evaluate(() => {
      const api = (window as unknown as { __mifolioDebug: { univerAPI: any } }).__mifolioDebug.univerAPI // eslint-disable-line @typescript-eslint/no-explicit-any
      api.getActiveWorkbook().getActiveSheet().setColumnWidth(0, 160)
    })
    let row = 1
    for (const input of INPUTS) {
      const ref = `A${row}`
      try {
        await typeInto(s, ref, input)
        const st = await state(s)
        // a modal (e.g. formula error) may still hold the editor; record & escape
        const c = await cell(s, ref)
        await select(s, ref)
        const fb = (await state(s)).formulaBar
        rec.add({ id: `type:${input}`, ref, ...c, formulaBarAfter: fb, modeAfterEnter: st.mode, activeAfterEnter: st.active })
        if (st.mode !== '就绪') {
          await press(s, 'Escape')
          rec.add({ id: `type:${input}:stuck-mode`, mode: st.mode, dialog: await s.sheets.evaluate(() => (document.querySelector('[role="dialog"], .dialog-backdrop') as HTMLElement | null)?.innerText?.slice(0, 200) ?? null) })
          await press(s, 'Escape')
        }
      } catch (e) {
        rec.add({ id: `type:${input}`, error: String(e).slice(0, 300) })
      }
      row++
    }
    await snap(s, 'types-wide')

    // narrow (default width) columns: long numbers / dates
    const narrow = ['123456789012', '1234567890123', '12345678901234567890', '0.123456789012', '=1/3', '2024/3/5', '12345.678', '99999999999']
    let col = 2 // C
    for (const input of narrow) {
      const letter = String.fromCharCode(65 + col)
      const before = await s.sheets.evaluate((c) => (window as any).__mifolioDebug.univerAPI.getActiveWorkbook().getActiveSheet().getColumnWidth(c), col) // eslint-disable-line @typescript-eslint/no-explicit-any
      await typeInto(s, `${letter}1`, input)
      const after = await s.sheets.evaluate((c) => (window as any).__mifolioDebug.univerAPI.getActiveWorkbook().getActiveSheet().getColumnWidth(c), col) // eslint-disable-line @typescript-eslint/no-explicit-any
      rec.add({ id: `narrow:${input}`, ref: `${letter}1`, widthBefore: before, widthAfter: after, ...(await cell(s, `${letter}1`)) })
      col++
    }
    await select(s, 'C3')
    await snap(s, 'types-narrow')

    // format carry-over: number typed into a percent / currency / date cell
    await typeInto(s, 'M1', '10%')
    await typeInto(s, 'M1', '3')
    rec.add({ id: 'carry:percent-then-3', ...(await cell(s, 'M1')) })
    await typeInto(s, 'M2', '$5')
    await typeInto(s, 'M2', 'abc')
    await typeInto(s, 'M2', '7')
    rec.add({ id: 'carry:currency-then-text-then-7', ...(await cell(s, 'M2')) })
    await typeInto(s, 'M3', '2024/3/5')
    await typeInto(s, 'M3', '45')
    rec.add({ id: 'carry:date-then-45', ...(await cell(s, 'M3')) })
  } finally {
    await rec.flush()
    await closeSession(s, 'types')
  }
})
