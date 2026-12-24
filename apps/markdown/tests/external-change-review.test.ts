/** @vitest-environment jsdom */
import { Editor } from '@tiptap/core'
import { describe, expect, it } from 'vitest'
import { buildExtensions } from '../src/renderer/editor/extensions'
import {
  applyExternalChangeReview,
  clearExternalChangeReview,
  externalChangeReviewKey,
  extractPmTextBlocks,
} from '../src/renderer/editor/externalChangeReview'
import { buildPrintHtml } from '../src/renderer/export/printHtml'

function makeEditor(markdown: string) {
  const editor = new Editor({
    extensions: buildExtensions({
      slashController: { onOpen() {}, onUpdate() {}, onKeyDown: () => false, onClose() {} },
      slashItems: () => [],
    }),
    content: '',
  })
  editor.commands.setContent(markdown, { contentType: 'markdown' })
  return editor
}

describe('Markdown ExternalChangeReview', () => {
  it('highlights only externally changed text and shows inline deleted text, leaving native ==highlight== intact', () => {
    const editor = makeEditor(
      '城市绿地被认为是 ==缓解热岛最直接== 的手段。\n\n研究以 6 个气象站作为验证。\n\n将被删除的旧段落。',
    )
    try {
      const baseline = extractPmTextBlocks(editor.state.doc)

      // Simulate external AI reload
      editor
        .chain()
        .setMeta('addToHistory', false)
        .setContent(
          '城市绿地被认为是 ==缓解热岛最直接== 的手段。\n\n研究以 12 个加密气象站作为验证。',
          { contentType: 'markdown' },
        )
        .run()

      const hasChanges = applyExternalChangeReview(editor, baseline)
      expect(hasChanges).toBe(true)

      const state = externalChangeReviewKey.getState(editor.state)
      expect(state?.active).toBe(true)
      expect(state?.ranges.length).toBeGreaterThan(0)
      expect(state?.deletions.some((d) => d.text === '6' && !d.block)).toBe(true)
      expect(state?.deletions.some((d) => d.text.includes('将被删除的旧段落') && d.block)).toBe(
        true,
      )

      // Native ==highlight== mark is untouched in the document serialization
      expect(editor.getMarkdown()).toContain('==缓解热岛最直接==')
      // Deleted old text is view-only and NEVER enters serialized markdown
      expect(editor.getMarkdown()).not.toContain('将被删除的旧段落')

      // Print HTML strips review decorations cleanly
      const html = buildPrintHtml(editor.view.dom as HTMLElement, 'test')
      expect(html).not.toContain('ext-ai-change')
      expect(html).not.toContain('ext-ai-del')
      expect(html).not.toContain('将被删除的旧段落')
      expect(html).toContain('<mark>缓解热岛最直接</mark>')

      // Clicking "Got it" clears all transient highlights and deletion widgets
      clearExternalChangeReview(editor)
      const cleared = externalChangeReviewKey.getState(editor.state)
      expect(cleared?.active).toBe(false)
      expect(cleared?.ranges).toEqual([])
      expect(cleared?.deletions).toEqual([])
      // Native highlight remains
      expect(editor.getMarkdown()).toContain('==缓解热岛最直接==')
    } finally {
      editor.destroy()
    }
  })

  it('does not absorb newly typed user text into AI highlight spans', () => {
    const editor = makeEditor('合同金额为 100 万元。')
    try {
      const baseline = extractPmTextBlocks(editor.state.doc)
      editor
        .chain()
        .setMeta('addToHistory', false)
        .setContent('合同金额为 120 万元。', { contentType: 'markdown' })
        .run()

      applyExternalChangeReview(editor, baseline)
      const before = externalChangeReviewKey.getState(editor.state)!
      expect(before.ranges).toHaveLength(1)
      const aiRange = before.ranges[0]!
      expect(editor.state.doc.textBetween(aiRange.from, aiRange.to)).toBe('120')

      // User inserts "整" right after "120"
      editor.view.dispatch(editor.state.tr.insertText('整', aiRange.to))
      const after = externalChangeReviewKey.getState(editor.state)!
      expect(after.ranges).toHaveLength(1)
      expect(editor.state.doc.textBetween(after.ranges[0]!.from, after.ranges[0]!.to)).toBe('120')
    } finally {
      editor.destroy()
    }
  })
})
