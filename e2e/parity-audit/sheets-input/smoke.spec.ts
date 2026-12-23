import { test } from '@playwright/test'
import { Recorder, cell, closeSession, openBlankWorkbook, press, select, snap, state, typeText } from './harness'
import type { Session } from './harness'

test('smoke: blank workbook, type, read', async () => {
  const rec = new Recorder('smoke.json')
  let s: Session | undefined
  try {
    s = await openBlankWorkbook('smoke')
    rec.add({ id: 'initial', ...(await state(s)) })
    await select(s, 'B2')
    await typeText(s, 'hello')
    rec.add({ id: 'typing', ...(await state(s)) })
    await press(s, 'Enter')
    rec.add({ id: 'after-enter', ...(await state(s)), b2: await cell(s, 'B2') })
    await snap(s, 'smoke')
  } finally {
    await rec.flush()
    await closeSession(s, 'smoke')
  }
})
