/**
 * Parity audit: paragraph/format keys on a Word-authored fixture (keys-fixture.docx,
 * made by Word COM). The same operations ran in Word (keys-word.docx); this spec
 * runs them in Docs, saves, and the saved file is read back with Word COM.
 */
import { test } from '@playwright/test'
import { join } from 'node:path'
import { FIXTURES, blocks, openCopy, place, press, saveTo, selectionInfo, snap, writeJson } from './kit'

test.setTimeout(240_000)

test('keys on fixture', async () => {
  const s = await openCopy(join(FIXTURES, 'keys-fixture.docx'), 'keys.docx', 'zh')
  await s.page.waitForTimeout(2000)
  const log: Record<string, unknown> = {}
  const step = async (id: string, fn: () => Promise<void>) => {
    try {
      await fn()
      log[id] = 'ok'
    } catch (e) {
      log[id] = `ERR ${String(e).slice(0, 200)}`
    }
  }
  const p = s.page
  try {
    log.before = await blocks(p)
    await step('K01', async () => {
      await place(p, 'K01', 'all')
      await press(p, ['Control+]', 'Control+]', 'Control+]'])
    })
    await step('K02', async () => {
      await place(p, 'K02', 'all')
      await press(p, ['Control+['])
    })
    await step('K03', async () => {
      await place(p, 'K03', 'all')
      await press(p, ['Control+Shift+.', 'Control+Shift+.', 'Control+Shift+.'])
    })
    await step('K04', async () => {
      await place(p, 'K04', 'all')
      await press(p, ['Control+Shift+,', 'Control+Shift+,', 'Control+Shift+,'])
    })
    await step('K05', async () => {
      await place(p, 'K05', 'end')
      await press(p, ['Control+KeyM', 'Control+KeyM', 'Control+KeyM'])
    })
    await step('K06', async () => {
      await place(p, 'K06', 'end')
      await press(p, ['Control+KeyM', 'Control+KeyM', 'Control+Shift+KeyM'])
    })
    await step('K07', async () => {
      await place(p, 'K07', 'end')
      await press(p, ['Control+KeyT', 'Control+KeyT'])
    })
    await step('K08', async () => {
      await place(p, 'K08', 'end')
      await press(p, ['Control+KeyT', 'Control+Shift+KeyT'])
    })
    await step('K09', async () => {
      await place(p, 'K09', 'end')
      await press(p, ['Control+Digit2'])
    })
    await step('K10', async () => {
      await place(p, 'K10', 'end')
      await press(p, ['Control+Digit5'])
    })
    await step('K11', async () => {
      await place(p, 'K11', 'end')
      await press(p, ['Control+Digit2', 'Control+Digit1'])
    })
    await step('K12', async () => {
      await place(p, 'K12', 'end')
      await press(p, ['Control+Digit0'])
    })
    await step('K13', async () => {
      await place(p, 'K13', 'end')
      await press(p, ['Control+Digit0', 'Control+Digit0'])
    })
    await step('K14', async () => {
      await place(p, 'K14', 'end')
      await press(p, ['Control+KeyE'])
      log.K14_afterOne = (await blocks(p)).find((b) => b.text.startsWith('K14'))
      await press(p, ['Control+KeyE'])
    })
    await step('K15', async () => {
      await place(p, 'K15', 'end')
      await press(p, ['Control+Shift+KeyJ'])
    })
    await step('K16', async () => {
      await place(p, 'K16', 'all')
      await press(p, ['Control+Space'])
    })
    await step('K17', async () => {
      await place(p, 'K17', 'all')
      await press(p, ['Control+KeyQ'])
    })
    await step('K18', async () => {
      await place(p, 'K18', 'end')
      await press(p, ['Control+Shift+KeyN'])
    })
    await step('K19', async () => {
      await place(p, 'K19', 'end')
      await press(p, ['Control+Alt+Digit1'])
    })
    await step('K20', async () => {
      await place(p, 'K20', 'end')
      await press(p, ['Control+Alt+Digit2'])
    })
    await step('K21', async () => {
      await place(p, 'K21', 'end')
      await press(p, ['Control+Alt+Digit3'])
    })
    await step('K22', async () => {
      await place(p, 'K22', 'end')
      await press(p, ['Control+Shift+KeyL'])
    })
    await step('K23', async () => {
      await place(p, 'K23', 'end')
      await press(p, ['Enter'])
      await p.keyboard.type('after23')
    })
    await step('K24', async () => {
      await place(p, 'K24', { at: 4 })
      await press(p, ['Enter'])
    })
    await step('K25', async () => {
      await place(p, 'K25', 'end')
      await press(p, ['Control+Enter'])
      log.K25_caret = await selectionInfo(p)
      await p.keyboard.type('after25')
    })
    await step('K26', async () => {
      await place(p, 'K26', { at: 8 })
      await press(p, ['Shift+Enter'])
    })
    await step('K27', async () => {
      await place(p, 'K27', 'end')
      await press(p, ['Alt+Shift+ArrowUp'])
    })
    await step('L01', async () => {
      await place(p, 'L01 second', 'start')
      await press(p, ['Tab'])
    })
    log.after = await blocks(p)
    await snap(s, 'keys-after.png')
    log.saved = await saveTo(s, 'keys-mifolio.docx')
  } finally {
    writeJson('keys-mifolio.json', log)
    await s.close()
  }
})
