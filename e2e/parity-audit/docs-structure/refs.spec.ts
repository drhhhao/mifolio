/**
 * Parity audit: footnote/endnote keys and numbering, Table of Contents insert, bookmark
 * name rules, on a Word-made fixture. Word's truth: refs-word.json (COM).
 */
import { test } from '@playwright/test'
import { join } from 'node:path'
import { FIXTURES, command, openCopy, place, press, saveTo, snap, writeJson } from './kit'

test.setTimeout(240_000)

test('notes, toc, bookmarks', async () => {
  const s = await openCopy(join(FIXTURES, 'refs-fixture.docx'), 'refs.docx', 'zh')
  await s.page.waitForTimeout(2000)
  const p = s.page
  const log: Record<string, unknown> = {}
  const focusInfo = () =>
    p.evaluate(() => {
      const a = document.activeElement as HTMLElement | null
      const sub = (window as any).__aidocs.subEditor?.()
      return {
        active: a ? `${a.tagName}.${a.className}`.slice(0, 120) : null,
        sub: sub ? sub.state.doc.textContent : null,
      }
    })
  const step = async (id: string, fn: () => Promise<void>) => {
    try {
      await fn()
    } catch (e) {
      log[`${id}_err`] = String(e).slice(0, 300)
    }
    await p.waitForTimeout(600)
  }
  try {
    await step('fn1', async () => {
      await place(p, 'R2 body', 'end')
      await press(p, ['Control+Alt+KeyF'])
      log.fn1_focus = await focusInfo()
      await p.keyboard.type('note on two')
      log.fn1_typed = await focusInfo()
      await press(p, ['Control+Enter'])
    })
    await step('fn2', async () => {
      await place(p, 'R1 body', 'end')
      await press(p, ['Control+Alt+KeyF'])
      await p.keyboard.type('note on one')
      log.fn2_typed = await focusInfo()
      await press(p, ['Control+Enter'])
    })
    await step('en1', async () => {
      await place(p, 'R3 body', 'end')
      await press(p, ['Control+Alt+KeyD'])
      await p.keyboard.type('end note')
      log.en1_typed = await focusInfo()
      await press(p, ['Control+Enter'])
    })
    log.noteMarks = await p.evaluate(() =>
      Array.from(document.querySelectorAll('.doc-page sup, .doc-page [data-note-ref], .doc-page .note-ref'))
        .map((e) => e.textContent)
        .slice(0, 10),
    )
    await step('toc', async () => {
      await place(p, 'R0 toc', 'end')
      await command(s.app, 'insert-toc')
      await p.waitForTimeout(1200)
      log.tocText = await p.evaluate(() => {
        const ed = (window as any).__aidocs.editor
        const out: string[] = []
        ed.state.doc.forEach((n: any) => out.push(`${n.type.name}:${n.textContent.slice(0, 60)}`))
        return out.slice(0, 14)
      })
    })
    await step('bookmark', async () => {
      await place(p, 'R4 end', 'all')
      await command(s.app, 'insert-bookmark')
      await p.waitForTimeout(800)
      const input = p.locator('[role="dialog"] input[type="text"], [role="dialog"] input:not([type])').first()
      const res: Record<string, unknown> = {}
      for (const name of ['1bad', 'has space', '_hidden', 'ok_name', 'a234567890123456789012345678901234567890x']) {
        await input.fill(name)
        await p.waitForTimeout(200)
        res[name] = await p.evaluate(() =>
          Array.from(document.querySelectorAll('[role="dialog"] button')).map(
            (b) => `${(b.textContent ?? '').trim()}${(b as HTMLButtonElement).disabled ? '(disabled)' : ''}`,
          ),
        )
        res[`${name}:value`] = await input.inputValue()
      }
      log.bookmark = res
      await input.fill('1bad')
      await p.locator('[role="dialog"] button', { hasText: /^(添加|Add)$/ }).first().click().catch((e) => (res.clickErr = String(e)))
      await p.waitForTimeout(500)
      res.afterAdd1bad = await p.evaluate(() => (document.querySelector('[role="dialog"]')?.textContent ?? '').slice(0, 300))
      await p.keyboard.press('Escape')
    })
    await snap(s, 'refs-after.png')
    log.saved = await saveTo(s, 'refs-mifolio.docx')
  } finally {
    writeJson('refs-mifolio.json', log)
    await s.close()
  }
})
