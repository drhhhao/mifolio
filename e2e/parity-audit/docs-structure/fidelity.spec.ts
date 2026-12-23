/**
 * Parity audit, both directions:
 *  - Word -> Docs: a Word-made document with TOC, styles, lists, merged table with a heading
 *    row, two sections, header/footer page number, footnotes, endnote, tracked changes and a
 *    comment opens silently in Docs; the page count and structures Docs shows are recorded.
 *  - Docs -> Word: Docs saves it (one character typed and removed) and Word COM reads it back.
 */
import { test } from '@playwright/test'
import { join } from 'node:path'
import { FIXTURES, openCopy, place, saveTo, snap, writeJson } from './kit'

test.setTimeout(240_000)

test('word document opens and saves back', async () => {
  const s = await openCopy(join(FIXTURES, 'fidelity-word.docx'), 'fidelity.docx', 'zh')
  const p = s.page
  const log: Record<string, unknown> = {}
  try {
    await p.waitForTimeout(4000)
    log.state = await p.evaluate(() => {
      const ed = (window as any).__aidocs.editor
      const types: Record<string, number> = {}
      const marks: Record<string, number> = {}
      ed.state.doc.descendants((n: any) => {
        types[n.type.name] = (types[n.type.name] ?? 0) + 1
        for (const m of n.marks ?? []) marks[m.type.name] = (marks[m.type.name] ?? 0) + 1
        return true
      })
      const status = Array.from(document.querySelectorAll('.status-bar, .statusbar, footer'))
        .map((e) => (e as HTMLElement).innerText.replace(/\s+/g, ' '))
        .join(' | ')
        .slice(0, 300)
      return {
        types,
        marks,
        status,
        domPages: document.querySelectorAll('.doc-page').length,
        pageGaps: document.querySelectorAll('.page-gap, .page-break-gap, [data-page-gap]').length,
        headerTexts: Array.from(document.querySelectorAll('.page-gap-hf, .hf-header, [data-hf="header"]'))
          .map((e) => (e as HTMLElement).innerText.trim())
          .filter(Boolean)
          .slice(0, 6),
        footnoteTexts: Array.from(document.querySelectorAll('.footnote, .doc-footnote, [data-footnote-id]'))
          .map((e) => (e as HTMLElement).innerText.trim())
          .slice(0, 6),
        commentCards: document.querySelectorAll('.comment-card').length,
        insMarks: document.querySelectorAll('.doc-page ins, .doc-page .track-insert, .doc-page [data-track="insert"]').length,
        delMarks: document.querySelectorAll('.doc-page del, .doc-page .track-delete, .doc-page [data-track="delete"]').length,
        listMarkers: Array.from(document.querySelectorAll('.doc-page .doc-li'))
          .map((e) => (e as HTMLElement).getAttribute('data-marker') ?? getComputedStyle(e, '::before').content)
          .slice(0, 8),
      }
    })
    await snap(s, 'fidelity-word-in-docs.png')
    await place(p, 'Last body', 'end')
    await p.keyboard.type('x')
    await p.keyboard.press('Backspace')
    await p.waitForTimeout(500)
    log.saved = await saveTo(s, 'fidelity-mifolio.docx')
  } finally {
    writeJson('fidelity-mifolio.json', log)
    await s.close()
  }
})
