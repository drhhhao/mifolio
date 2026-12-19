import { afterEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import { Editor, Mark, Node } from '@tiptap/core'
import {
  applyA11yQuickFix,
  checkDocumentAccessibility,
  contrastRatio,
  isUnclearHyperlinkText,
  normalizeHexColor,
} from '../src/renderer/editor/a11y-checker'
import { AccessibilityCheckerPane } from '../src/renderer/components/AccessibilityCheckerPane'

const mounted: Array<{ root: Root; host: HTMLElement }> = []
const editors: Editor[] = []

afterEach(async () => {
  for (const { root, host } of mounted.splice(0)) {
    await act(async () => root.unmount())
    host.remove()
  }
  for (const ed of editors.splice(0)) {
    ed.destroy()
  }
})

/** Lightweight schema mirroring GenOffice Docs node & mark names for deterministic unit tests. */
function createTestEditor(content: Record<string, unknown>): Editor {
  const Doc = Node.create({ name: 'doc', topNode: true, content: 'block+' })
  const Text = Node.create({ name: 'text', group: 'inline' })
  const DocParagraph = Node.create({
    name: 'docParagraph',
    group: 'block',
    content: 'inline*',
    addAttributes() {
      return { shading: { default: null } }
    },
    renderHTML() {
      return ['p', 0]
    },
  })
  const DocHeading = Node.create({
    name: 'docHeading',
    group: 'block',
    content: 'inline*',
    addAttributes() {
      return { level: { default: 1 } }
    },
    renderHTML({ node }) {
      return [`h${node.attrs.level}`, 0]
    },
  })
  const DocInlineImage = Node.create({
    name: 'docInlineImage',
    inline: true,
    group: 'inline',
    atom: true,
    addAttributes() {
      return { altText: { default: null }, xml: { default: '' } }
    },
    renderHTML() {
      return ['img']
    },
  })
  const DocProtected = Node.create({
    name: 'docProtected',
    group: 'block',
    atom: true,
    addAttributes() {
      return {
        blockType: { default: 'image' },
        imageAlt: { default: null },
        label: { default: '' },
        decorative: { default: false },
        invisibleMarker: { default: false },
        textboxes: { default: null },
      }
    },
    renderHTML() {
      return ['div']
    },
  })
  const DocTable = Node.create({
    name: 'docTable',
    group: 'block',
    content: 'docTableRow+',
    addAttributes() {
      return {
        tblCaption: { default: null },
        tblDescription: { default: null },
        tblAltEdited: { default: false },
        tblFill: { default: null },
      }
    },
    renderHTML() {
      return ['table', ['tbody', 0]]
    },
  })
  const DocTableRow = Node.create({
    name: 'docTableRow',
    content: '(docTableCell | docTableHeader)+',
    addAttributes() {
      return {
        repeatHeader: { default: false },
        repeatHeaderEdited: { default: false },
      }
    },
    renderHTML() {
      return ['tr', 0]
    },
  })
  const DocTableCell = Node.create({
    name: 'docTableCell',
    content: 'docParagraph+',
    addAttributes() {
      return { colspan: { default: 1 }, rowspan: { default: 1 }, mergeGap: { default: false } }
    },
    renderHTML() {
      return ['td', 0]
    },
  })
  const DocTableHeader = Node.create({
    name: 'docTableHeader',
    content: 'docParagraph+',
    addAttributes() {
      return { colspan: { default: 1 }, rowspan: { default: 1 }, mergeGap: { default: false } }
    },
    renderHTML() {
      return ['th', 0]
    },
  })
  const DocTextStyle = Mark.create({
    name: 'docTextStyle',
    addAttributes() {
      return { color: { default: null }, highlight: { default: null }, shading: { default: null } }
    },
    renderHTML() {
      return ['span', 0]
    },
  })
  const Link = Mark.create({
    name: 'link',
    addAttributes() {
      return { href: { default: '' } }
    },
    renderHTML() {
      return ['a', 0]
    },
  })

  const editor = new Editor({
    extensions: [
      Doc,
      Text,
      DocParagraph,
      DocHeading,
      DocInlineImage,
      DocProtected,
      DocTable,
      DocTableRow,
      DocTableCell,
      DocTableHeader,
      DocTextStyle,
      Link,
    ],
    content,
  })
  editors.push(editor)
  return editor
}

describe('a11y-checker helpers', () => {
  it('computes WCAG 2.1 contrast ratios accurately', () => {
    expect(contrastRatio('000000', 'FFFFFF')).toBeCloseTo(21, 1)
    expect(contrastRatio('FFFFFF', 'FFFFFF')).toBeCloseTo(1, 2)
    // Light gray #AAAAAA on white fails WCAG AA (< 4.5:1)
    expect(contrastRatio('AAAAAA', 'FFFFFF')).toBeLessThan(4.5)
    // Dark slate #333333 on white passes WCAG AA (>= 4.5:1)
    expect(contrastRatio('333333', 'FFFFFF')).toBeGreaterThan(10)
    expect(normalizeHexColor('yellow')).toBe('FFFF00')
    expect(normalizeHexColor('#abc')).toBe('AABBCC')
  })

  it('identifies bare URLs and generic hyperlink phrases', () => {
    expect(isUnclearHyperlinkText('https://example.com/docs')).toBe(true)
    expect(isUnclearHyperlinkText('www.example.com')).toBe(true)
    expect(isUnclearHyperlinkText('Click here')).toBe(true)
    expect(isUnclearHyperlinkText('read more.')).toBe(true)
    expect(isUnclearHyperlinkText('Quarterly Accessibility Report')).toBe(false)
  })
})

describe('checkDocumentAccessibility — all 5 audit rules', () => {
  it('flags missing alt text, skipped headings, low contrast, missing table headers & merged cells, and unclear hyperlinks', () => {
    const editor = createTestEditor({
      type: 'doc',
      content: [
        // Rule 2: Heading 1 -> Heading 3 (skipped Heading 2)
        { type: 'docHeading', attrs: { level: 1 }, content: [{ type: 'text', text: 'Overview' }] },
        { type: 'docHeading', attrs: { level: 3 }, content: [{ type: 'text', text: 'Deep Dive' }] },
        // Rule 1: Inline image missing alt text + Rule 3: Low contrast text + Rule 5: Bare URL & "click here"
        {
          type: 'docParagraph',
          content: [
            { type: 'docInlineImage', attrs: { altText: null, xml: '' } },
            {
              type: 'text',
              text: 'Faint gray text ',
              marks: [{ type: 'docTextStyle', attrs: { color: 'CCCCCC' } }],
            },
            {
              type: 'text',
              text: 'https://example.com/report',
              marks: [{ type: 'link', attrs: { href: 'https://example.com/report' } }],
            },
            { type: 'text', text: ' and ' },
            {
              type: 'text',
              text: 'click here',
              marks: [{ type: 'link', attrs: { href: 'https://example.com/details' } }],
            },
          ],
        },
        // Rule 1: Shape missing alt text
        {
          type: 'docProtected',
          attrs: { blockType: 'shape', imageAlt: null, label: 'Callout Box' },
        },
        // Rule 1 + Rule 4: Table missing alt text, missing header row, and containing merged cell
        {
          type: 'docTable',
          attrs: { tblCaption: null, tblDescription: null },
          content: [
            {
              type: 'docTableRow',
              attrs: { repeatHeader: false },
              content: [
                {
                  type: 'docTableCell',
                  attrs: { colspan: 2, rowspan: 1 },
                  content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'Merged' }] }],
                },
              ],
            },
            {
              type: 'docTableRow',
              attrs: { repeatHeader: false },
              content: [
                {
                  type: 'docTableCell',
                  content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'A' }] }],
                },
                {
                  type: 'docTableCell',
                  content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'B' }] }],
                },
              ],
            },
          ],
        },
      ],
    })

    const issues = checkDocumentAccessibility(editor.state.doc)
    const ruleIds = issues.map((i) => i.ruleId)

    expect(ruleIds.filter((r) => r === 'missing-alt-text')).toHaveLength(3) // inline image + shape + table
    expect(ruleIds).toContain('skipped-heading-level')
    expect(ruleIds).toContain('low-contrast')
    expect(ruleIds).toContain('table-missing-header')
    expect(ruleIds).toContain('table-merged-cells')
    expect(ruleIds.filter((r) => r === 'unclear-hyperlink')).toHaveLength(2)
  })

  it('passes an accessible document with zero issues', () => {
    const editor = createTestEditor({
      type: 'doc',
      content: [
        { type: 'docHeading', attrs: { level: 1 }, content: [{ type: 'text', text: 'Title' }] },
        { type: 'docHeading', attrs: { level: 2 }, content: [{ type: 'text', text: 'Section' }] },
        {
          type: 'docParagraph',
          content: [
            { type: 'docInlineImage', attrs: { altText: 'Sales chart for Q4' } },
            {
              type: 'text',
              text: 'High contrast text ',
              marks: [{ type: 'docTextStyle', attrs: { color: '1F2937' } }],
            },
            {
              type: 'text',
              text: 'Download the Q4 accessibility summary',
              marks: [{ type: 'link', attrs: { href: 'https://example.com/q4' } }],
            },
          ],
        },
        {
          type: 'docTable',
          attrs: { tblDescription: 'Quarterly results by region' },
          content: [
            {
              type: 'docTableRow',
              attrs: { repeatHeader: true },
              content: [
                {
                  type: 'docTableHeader',
                  content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'Region' }] }],
                },
              ],
            },
          ],
        },
      ],
    })

    expect(checkDocumentAccessibility(editor.state.doc)).toEqual([])
  })

  it('applies quick fixes cleanly via applyA11yQuickFix', () => {
    const editor = createTestEditor({
      type: 'doc',
      content: [
        { type: 'docHeading', attrs: { level: 1 }, content: [{ type: 'text', text: 'Intro' }] },
        { type: 'docHeading', attrs: { level: 3 }, content: [{ type: 'text', text: 'Skipped' }] },
        {
          type: 'docParagraph',
          content: [
            { type: 'docInlineImage', attrs: { altText: null } },
            {
              type: 'text',
              text: 'Pale',
              marks: [{ type: 'docTextStyle', attrs: { color: 'DDDDDD' } }],
            },
            {
              type: 'text',
              text: 'click here',
              marks: [{ type: 'link', attrs: { href: 'https://example.com' } }],
            },
          ],
        },
        {
          type: 'docTable',
          attrs: { tblDescription: 'Summary' },
          content: [
            {
              type: 'docTableRow',
              attrs: { repeatHeader: false },
              content: [
                {
                  type: 'docTableCell',
                  content: [{ type: 'docParagraph', content: [{ type: 'text', text: 'Col 1' }] }],
                },
              ],
            },
          ],
        },
      ],
    })

    // Fix heading level
    const hIssue = checkDocumentAccessibility(editor.state.doc).find(
      (i) => i.ruleId === 'skipped-heading-level',
    )!
    expect(applyA11yQuickFix(editor, hIssue)).toBe(true)

    // Fix image alt text
    const imgIssue = checkDocumentAccessibility(editor.state.doc).find(
      (i) => i.ruleId === 'missing-alt-text',
    )!
    expect(applyA11yQuickFix(editor, imgIssue, 'Diagram of workflow')).toBe(true)

    // Fix contrast
    const contrastIssue = checkDocumentAccessibility(editor.state.doc).find(
      (i) => i.ruleId === 'low-contrast',
    )!
    expect(applyA11yQuickFix(editor, contrastIssue)).toBe(true)

    // Fix table header row
    const tblIssue = checkDocumentAccessibility(editor.state.doc).find(
      (i) => i.ruleId === 'table-missing-header',
    )!
    expect(applyA11yQuickFix(editor, tblIssue)).toBe(true)

    // Fix unclear hyperlink text
    const linkIssue = checkDocumentAccessibility(editor.state.doc).find(
      (i) => i.ruleId === 'unclear-hyperlink',
    )!
    expect(applyA11yQuickFix(editor, linkIssue, 'Read the full documentation')).toBe(true)

    // Every single issue is now resolved!
    expect(checkDocumentAccessibility(editor.state.doc)).toEqual([])
  })
})

describe('AccessibilityCheckerPane UI', () => {
  it('renders grouped Errors & Warnings, jumps on click, and triggers quick fixes', async () => {
    const editor = createTestEditor({
      type: 'doc',
      content: [
        { type: 'docHeading', attrs: { level: 1 }, content: [{ type: 'text', text: 'Top' }] },
        { type: 'docHeading', attrs: { level: 3 }, content: [{ type: 'text', text: 'Sub' }] },
        {
          type: 'docParagraph',
          content: [{ type: 'docInlineImage', attrs: { altText: null } }],
        },
      ],
    })

    const issues = checkDocumentAccessibility(editor.state.doc)
    const onSelectPos = vi.fn()
    const onQuickFix = vi.fn()
    const onClose = vi.fn()

    const host = document.createElement('div')
    document.body.appendChild(host)
    const root = createRoot(host)
    mounted.push({ root, host })

    await act(async () => {
      root.render(
        createElement(AccessibilityCheckerPane, {
          issues,
          onSelectPos,
          onQuickFix,
          onClose,
        }),
      )
    })

    expect(host.querySelector('[data-a11y-errors="1"]')).not.toBeNull()
    expect(host.querySelector('[data-a11y-warnings="1"]')).not.toBeNull()

    // Clicking an issue card calls onSelectPos with the node's ProseMirror position
    const headingCard = host.querySelector<HTMLElement>('[data-a11y-rule="skipped-heading-level"]')!
    await act(async () => {
      headingCard.click()
    })
    expect(onSelectPos).toHaveBeenCalledTimes(1)
    expect(onSelectPos.mock.calls[0]![0]).toBe(issues[0]!.pos)

    // Clicking a direct quick-fix button fires onQuickFix immediately
    const fixHeadingBtn = headingCard.querySelector<HTMLButtonElement>('.a11y-fix-btn')!
    await act(async () => {
      fixHeadingBtn.click()
    })
    expect(onQuickFix).toHaveBeenCalledWith(issues[0])
  })
})
