/** Parity audit: font size step keys pressed slowly, with the keydown events seen by the page. */
import { test } from '@playwright/test'
import { join } from 'node:path'
import { FIXTURES, blocks, command, openCopy, place, writeJson } from './kit'

test.setTimeout(180_000)

test('font step keys slow', async () => {
  const s = await openCopy(join(FIXTURES, 'keys-fixture.docx'), 'keys-diag.docx', 'zh')
  const p = s.page
  const log: Record<string, unknown> = {}
  const size = async (label: string) =>
    (await blocks(p))
      .find((b) => b.text.startsWith(label))
      ?.marks.map((m: string) => /sizeHalfPoints":(\w+)/.exec(m)?.[1])
  try {
    await p.evaluate(() => {
      ;(window as any).__keys = []
      window.addEventListener(
        'keydown',
        (e) => (window as any).__keys.push(`${e.ctrlKey ? 'C+' : ''}${e.shiftKey ? 'S+' : ''}${e.altKey ? 'A+' : ''}${e.code}/${e.key}`),
        true,
      )
    })
    const seq = async (label: string, keys: string[]) => {
      await place(p, label, 'all')
      const out: unknown[] = []
      for (const k of keys) {
        await p.keyboard.press(k)
        await p.waitForTimeout(900)
        out.push(await size(label))
      }
      log[`${label} ${keys.join(',')}`] = out
    }
    await seq('K01', ['Control+]', 'Control+]', 'Control+]'])
    await seq('K02', ['Control+[', 'Control+['])
    await seq('K03', ['Control+Shift+.', 'Control+Shift+.', 'Control+Shift+.'])
    await seq('K04', ['Control+Shift+,', 'Control+Shift+,', 'Control+Shift+,', 'Control+Shift+,'])
    // the same through the command the ribbon runs
    await place(p, 'K05', 'all')
    const viaCmd: unknown[] = []
    for (const id of ['font-grow', 'font-grow', 'font-grow', 'font-shrink', 'font-shrink', 'font-shrink', 'font-shrink', 'font-shrink']) {
      await command(s.app, id)
      await p.waitForTimeout(700)
      viaCmd.push(await size('K05'))
    }
    log.viaCommandK05 = viaCmd
    // bursts: three presses 120ms / 40ms apart, then settle
    for (const [label, gap] of [['K06', 120], ['K07', 40]] as const) {
      await place(p, label, 'all')
      for (let i = 0; i < 3; i++) {
        await p.keyboard.press('Control+]')
        await p.waitForTimeout(gap)
      }
      await p.waitForTimeout(1500)
      log[`burst ${gap}ms x3 Ctrl+] from 11`] = await size(label)
    }
    await place(p, 'K08', 'all')
    for (let i = 0; i < 3; i++) {
      await p.keyboard.press('Control+Shift+.')
      await p.waitForTimeout(120)
    }
    await p.waitForTimeout(1500)
    log['burst 120ms x3 Ctrl+Shift+> from 11'] = await size('K08')
    // place() right after a press (as a script or a fast user moving on)
    await place(p, 'K09', 'all')
    await p.keyboard.press('Control+]')
    await place(p, 'K10', 'all')
    await p.keyboard.press('Control+[')
    await p.waitForTimeout(1500)
    log['press then move: K09 (Ctrl+]) / K10 (Ctrl+[)'] = [await size('K09'), await size('K10')]
    log.keydowns = await p.evaluate(() => (window as any).__keys)
  } finally {
    writeJson('keys-diag.json', log)
    await s.close()
  }
})
