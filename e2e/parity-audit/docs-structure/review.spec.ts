/**
 * Parity audit: track changes key and revisions, comment key, word count (Ctrl+Shift+G) for
 * mixed CJK/Latin selections. Word truth: review-word-stats.json (Range.ComputeStatistics)
 * and word-truth.json (revisions / comments).
 */
import { test, type Page } from '@playwright/test'
import { join } from 'node:path'
import { FIXTURES, command, openCopy, place, press, saveTo, snap, writeJson } from './kit'

test.setTimeout(300_000)

const dialogText = (p: Page) =>
  p.evaluate(() =>
    Array.from(document.querySelectorAll('[role="dialog"], .modal'))
      .map((d) => (d as HTMLElement).innerText.replace(/\s+/g, ' ').slice(0, 600))
      .join(' || '),
  )

test('word count of selections', async () => {
  const s = await openCopy(join(FIXTURES, 'review-fixture.docx'), 'wc.docx', 'zh')
  await s.page.waitForTimeout(2000)
  const p = s.page
  const log: Record<string, unknown> = {}
  try {
    const samples: Array<[string, string, string?]> = [
      ['p3', 'Mifolio 文档'],
      ['p4', 'second line'],
      ['p5', 'The quick'],
      ['p6', '中文，标点'],
      ['p7', '日本語'],
      ['p8', '2024年'],
      ['p3-4', 'Mifolio 文档', 'second line'],
    ]
    for (const [id, label, toLabel] of samples) {
      if (toLabel) {
        await p.evaluate(
          ([a, b]) => {
            const ed = (window as any).__aidocs.editor
            let from = -1
            let to = -1
            ed.state.doc.descendants((n: any, pos: number) => {
              if (!n.isTextblock) return true
              if (from < 0 && n.textContent.startsWith(a)) from = pos + 1
              if (n.textContent.startsWith(b)) to = pos + 1 + n.content.size
              return false
            })
            ed.view.focus()
            ed.chain().focus().setTextSelection({ from, to }).run()
          },
          [label, toLabel],
        )
      } else await place(p, label, 'all')
      await press(p, ['Control+Shift+KeyG'])
      await p.waitForTimeout(700)
      let text = await dialogText(p)
      if (!text) {
        log[`${id}_keyOpened`] = false
        await command(s.app, 'word-count')
        await p.waitForTimeout(700)
        text = await dialogText(p)
      } else log[`${id}_keyOpened`] = true
      log[id] = text
      await p.keyboard.press('Escape')
      await p.waitForTimeout(300)
    }
    // the whole document: caret only
    await place(p, 'RV Original', 'start')
    await command(s.app, 'word-count')
    await p.waitForTimeout(700)
    log.doc = await dialogText(p)
    log.statusBar = await p.evaluate(() =>
      Array.from(document.querySelectorAll('.status-bar, .statusbar, footer'))
        .map((e) => (e as HTMLElement).innerText.replace(/\s+/g, ' '))
        .join(' | ')
        .slice(0, 300),
    )
    await p.keyboard.press('Escape')
  } finally {
    writeJson('wordcount-mifolio.json', log)
    await s.close()
  }
})

test('track changes and comments', async () => {
  const s = await openCopy(join(FIXTURES, 'review-fixture.docx'), 'review.docx', 'zh')
  await s.page.waitForTimeout(2000)
  const p = s.page
  const log: Record<string, unknown> = {}
  try {
    await place(p, 'RV Original', 'start')
    await press(p, ['Control+Shift+KeyE'])
    log.trackOnAfterKey = await p.evaluate(() => {
      const b = Array.from(document.querySelectorAll('[data-ribbon-body] button, .status-bar *')).find((e) =>
        /修订|Track Changes/.test(e.textContent ?? ''),
      ) as HTMLElement | undefined
      return b ? `${b.textContent} pressed=${b.getAttribute('aria-pressed')} class=${b.className}` : null
    })
    await place(p, 'RV Original', { from: 12, to: 16 })
    await p.keyboard.type('TEXT')
    await place(p, 'RV Original', 'end')
    await p.keyboard.type(' added')
    await press(p, ['Control+Shift+KeyE'])
    // comment on "Comment"
    await place(p, 'Comment target', { from: 0, to: 7 })
    await press(p, ['Control+Alt+KeyM'])
    await p.waitForTimeout(800)
    log.commentFocus = await p.evaluate(() => {
      const a = document.activeElement as HTMLElement | null
      return a ? `${a.tagName}.${a.className}`.slice(0, 120) : null
    })
    log.commentDialog = await dialogText(p)
    await p.keyboard.type('note')
    await p.waitForTimeout(300)
    await press(p, ['Control+Enter'])
    await p.waitForTimeout(500)
    log.commentCards = await p.evaluate(() =>
      Array.from(document.querySelectorAll('.comment-card, [data-comment-id]'))
        .map((e) => (e as HTMLElement).innerText.replace(/\s+/g, ' ').slice(0, 80))
        .slice(0, 5),
    )
    await snap(s, 'review-after.png')
    log.saved = await saveTo(s, 'review-mifolio.docx')
  } finally {
    writeJson('review-mifolio.json', log)
    await s.close()
  }
})
