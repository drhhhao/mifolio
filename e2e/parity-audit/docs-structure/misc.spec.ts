/**
 * Parity audit, smaller items: Ctrl+R / Ctrl+J pressed twice, Clear All Formatting on a
 * heading, Enter on an empty list item, Backspace at the start of a list item, merging a
 * whole table row, page colour / watermark / page border written to the file.
 * Word truth: misc-word.json (COM) and Microsoft's documented key behaviour.
 */
import { test } from '@playwright/test'
import JSZip from 'jszip'
import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { FIXTURES, blocks, command, openCopy, place, press, saveTo, writeJson } from './kit'

test.setTimeout(240_000)

test('misc structure behaviours', async () => {
  const s = await openCopy(join(FIXTURES, 'misc-fixture.docx'), 'misc.docx', 'zh')
  await s.page.waitForTimeout(2000)
  const p = s.page
  const log: Record<string, unknown> = {}
  const block = async (label: string) => (await blocks(p)).find((b) => b.text.startsWith(label))
  try {
    await place(p, 'M1', 'end')
    await press(p, ['Control+KeyR'])
    log.M1_once = (await block('M1'))?.attrs
    await press(p, ['Control+KeyR'])
    log.M1_twice = (await block('M1'))?.attrs
    await place(p, 'M2', 'end')
    await press(p, ['Control+KeyJ', 'Control+KeyJ'])
    log.M2_twice = (await block('M2'))?.attrs
    await place(p, 'M3', 'all')
    await command(s.app, 'clear-formatting')
    await p.waitForTimeout(500)
    log.M3_clearAll = await block('M3')
    await place(p, 'M4 item two', 'end')
    await press(p, ['Enter'])
    log.M4_afterEnter = (await blocks(p)).filter((b) => b.text === '' || b.text.startsWith('M4')).map((b) => `${b.type}:${b.text}:${JSON.stringify(b.attrs).slice(0, 120)}`)
    await press(p, ['Enter'])
    log.M4_afterEnterEnter = (await blocks(p)).filter((b) => b.text === '' || b.text.startsWith('M4') || b.text.startsWith('M5 first')).map((b) => `${b.type}:${b.text}:${JSON.stringify(b.attrs).slice(0, 120)}`)
    await place(p, 'M5 second', 'start')
    await press(p, ['Backspace'])
    log.M5_backspaceOnce = (await blocks(p)).filter((b) => b.text.includes('M5')).map((b) => `${b.type}:${b.text}:${JSON.stringify(b.attrs).slice(0, 160)}`)
    await press(p, ['Backspace'])
    log.M5_backspaceTwice = (await blocks(p)).filter((b) => b.text.includes('M5')).map((b) => `${b.type}:${b.text}:${JSON.stringify(b.attrs).slice(0, 160)}`)
    await place(p, 'm6a', 'end')
    await command(s.app, 'table-select-row')
    await p.waitForTimeout(300)
    await command(s.app, 'table-merge-cells')
    await p.waitForTimeout(500)
    await command(s.app, 'page-color', 'FFF2CC')
    await command(s.app, 'watermark', 'DRAFT')
    await command(s.app, 'page-border', 'box')
    await p.waitForTimeout(800)
    const saved = await saveTo(s, 'misc-mifolio.docx')
    log.saved = saved
    const zip = await JSZip.loadAsync(readFileSync(saved))
    const docXml = (await zip.file('word/document.xml')?.async('string')) ?? ''
    const settings = (await zip.file('word/settings.xml')?.async('string')) ?? ''
    const headers = await Promise.all(
      Object.keys(zip.files)
        .filter((n) => /word\/header\d*\.xml/.test(n))
        .map(async (n) => ({ n, watermark: /PowerPlusWaterMarkObject|DRAFT/.test((await zip.file(n)!.async('string')) ?? '') })),
    )
    log.xml = {
      background: /<w:background[^>]*>/.exec(docXml)?.[0] ?? null,
      displayBackgroundShape: /<w:displayBackgroundShape\/>/.test(settings),
      pgBorders: /<w:pgBorders[\s\S]*?<\/w:pgBorders>/.exec(docXml)?.[0]?.slice(0, 300) ?? null,
      headers,
    }
  } finally {
    writeJson('misc-mifolio.json', log)
    await s.close()
  }
})
