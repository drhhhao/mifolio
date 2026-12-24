/** @vitest-environment jsdom */
import { Editor } from '@tiptap/core'
import { describe, expect, it } from 'vitest'
import { editorExtensions } from '../src/renderer/editor/extensions'
import {
  applyDocsExternalChangeReview,
  clearDocsExternalChangeReview,
  docsExternalChangeReviewKey,
  extractDocsTextBlocks,
} from '../src/renderer/editor/external-change-review'
import { cloneBlockHtml } from '../src/renderer/preview-canvas-snapshot'

function makeDocsEditor(html: string) {
  return new Editor({
    extensions: editorExtensions,
    content: html,
  })
}

describe('Docs ExternalChangeReviewExtension', () => {
  it('highlights only externally changed text, shows deleted text inline, and preserves authored highlights', () => {
    const editor = makeDocsEditor(
      '<p>城市绿地被认为是<span style="mso-highlight: yellow">缓解热岛最直接</span>的手段。</p><p>研究以 6 个气象站作为验证。</p><p>将被删除的旧段落。</p>',
    )
    try {
      const baseline = extractDocsTextBlocks(editor.state.doc)

      // Simulate external AI docx reload replacing the editor content
      editor.commands.setContent(
        '<p>城市绿地被认为是<span style="mso-highlight: yellow">缓解热岛最直接</span>的手段。</p><p>研究以 12 个加密气象站作为验证。</p>',
      )

      const hasChanges = applyDocsExternalChangeReview(editor, baseline)
      expect(hasChanges).toBe(true)

      const state = docsExternalChangeReviewKey.getState(editor.state)
      expect(state?.active).toBe(true)
      expect(state?.ranges.length).toBeGreaterThan(0)
      expect(state?.deletions.some((d) => d.text === '6' && !d.block)).toBe(true)
      expect(state?.deletions.some((d) => d.text.includes('将被删除的旧段落') && d.block)).toBe(
        true,
      )

      // Never touches node.attrs.aiChanged or mutates document content
      editor.state.doc.descendants((node) => {
        if (node.attrs && 'aiChanged' in node.attrs) {
          expect(node.attrs.aiChanged).toBe(false)
        }
      })
      expect(editor.getHTML()).toContain('rgb(255, 255, 0)')
      expect(editor.getText()).not.toContain('将被删除的旧段落')

      // Print-preview snapshot strips transient review elements cleanly
      const domPara = editor.view.dom.querySelectorAll('p')[1] as HTMLElement
      const cloned = cloneBlockHtml(domPara)
      expect(cloned).not.toContain('ext-ai-change')
      expect(cloned).not.toContain('ext-ai-del')
      expect(cloned).toContain('12')

      // Acknowledge ("我知道了") clears all highlights and deletions
      clearDocsExternalChangeReview(editor)
      const cleared = docsExternalChangeReviewKey.getState(editor.state)
      expect(cleared?.active).toBe(false)
      expect(cleared?.ranges).toEqual([])
      expect(cleared?.deletions).toEqual([])
      // Authored highlight remains intact
      expect(editor.getHTML()).toContain('rgb(255, 255, 0)')
    } finally {
      editor.destroy()
    }
  })

  it('does not absorb newly typed user characters into the AI review frame', () => {
    const editor = makeDocsEditor('<p>合同金额为 100 万元。</p>')
    try {
      const baseline = extractDocsTextBlocks(editor.state.doc)
      editor.commands.setContent('<p>合同金额为 120 万元。</p>')
      applyDocsExternalChangeReview(editor, baseline)

      const before = docsExternalChangeReviewKey.getState(editor.state)!
      expect(before.ranges).toHaveLength(1)
      const r = before.ranges[0]!
      expect(editor.state.doc.textBetween(r.from, r.to)).toBe('120')

      editor.view.dispatch(editor.state.tr.insertText('整', r.to))
      const after = docsExternalChangeReviewKey.getState(editor.state)!
      expect(after.ranges).toHaveLength(1)
      expect(editor.state.doc.textBetween(after.ranges[0]!.from, after.ranges[0]!.to)).toBe('120')
    } finally {
      editor.destroy()
    }
  })
})
