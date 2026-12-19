import type { Editor } from '@tiptap/core'
import type { Node as PmNode } from '@tiptap/pm/model'

/**
 * Offline Word-style Accessibility Checker for ProseMirror documents.
 *
 * Audits 5 core WCAG / Office accessibility rules:
 * 1. Missing Alt Text on images, shapes, and tables
 * 2. Skipped heading hierarchy levels (e.g. Heading 1 -> Heading 3)
 * 3. Low text contrast (WCAG AA < 4.5:1 luminance ratio)
 * 4. Tables missing a designated header row (tblHeader) or using merged/split cells
 * 5. Unclear bare-URL or generic hyperlink text ("https://...", "click here")
 */

export type A11ySeverity = 'error' | 'warning'

export type A11yRuleId =
  | 'missing-alt-text'
  | 'skipped-heading-level'
  | 'low-contrast'
  | 'table-missing-header'
  | 'table-merged-cells'
  | 'unclear-hyperlink'

export type A11yQuickFixKind =
  'set-alt-text' | 'fix-heading-level' | 'fix-contrast' | 'set-table-header' | 'edit-link-text'

export interface A11yQuickFix {
  kind: A11yQuickFixKind
  label: string
  /** Target heading level for 'fix-heading-level'. */
  targetLevel?: number
  /** High-contrast 6-digit hex color (without '#') for 'fix-contrast'. */
  suggestedColor?: string
  /** Optional default text suggestion for 'set-alt-text' or 'edit-link-text'. */
  suggestedValue?: string
}

export interface A11yIssue {
  id: string
  ruleId: A11yRuleId
  severity: A11ySeverity
  category: string
  title: string
  detail: string
  /** Document position for 1-click jump-to-node. */
  pos: number
  /** End position of the affected node or text range. */
  endPos: number
  /** ProseMirror node type name that triggered the issue. */
  nodeType: string
  /** Optional short text excerpt or object label. */
  excerpt?: string
  /** Optional one-click or inline-input quick fix. */
  quickFix?: A11yQuickFix
}

export interface A11yCheckOptions {
  /** Page paper background hex without '#' (default: 'FFFFFF'). */
  pageBackgroundHex?: string
  /** Minimum WCAG AA contrast ratio (default: 4.5). */
  minContrastRatio?: number
}

const DEFAULT_PAGE_BG = 'FFFFFF'
const DEFAULT_TEXT_FG = '000000'
const DEFAULT_MIN_CONTRAST = 4.5

/** Word w:highlight named colors mapped to 6-digit uppercase hex (without '#'). */
const WORD_HIGHLIGHT_HEX: Record<string, string> = {
  yellow: 'FFFF00',
  green: '00FF00',
  cyan: '00FFFF',
  magenta: 'FF00FF',
  blue: '0000FF',
  red: 'FF0000',
  darkblue: '00008B',
  darkcyan: '008B8B',
  darkgreen: '006400',
  darkmagenta: '8B008B',
  darkred: '8B0000',
  darkyellow: '808000',
  darkgray: '808080',
  lightgray: 'C0C0C0',
  black: '000000',
  white: 'FFFFFF',
}

const GENERIC_LINK_PHRASES = new Set([
  'click here',
  'here',
  'link',
  'this link',
  'read more',
  'more',
  'more info',
  'more information',
  'learn more',
  'details',
  'website',
  'web site',
  'url',
  'go',
  'see more',
  'tap here',
])

const BARE_URL_RE = /^(?:https?:\/\/|ftp:\/\/|mailto:|www\.)\S+$/i

/** Normalize CSS / Word color strings into 6-digit uppercase hex without '#'. */
export function normalizeHexColor(raw: unknown): string | null {
  if (typeof raw !== 'string') return null
  const trimmed = raw.trim()
  if (!trimmed) return null
  const lower = trimmed.toLowerCase()
  if (lower === 'auto' || lower === 'none' || lower === 'transparent') return null
  if (WORD_HIGHLIGHT_HEX[lower]) return WORD_HIGHLIGHT_HEX[lower]!
  const hex6 = /^#?([0-9a-fA-F]{6})$/.exec(trimmed)
  if (hex6) return hex6[1]!.toUpperCase()
  const hex3 = /^#?([0-9a-fA-F]{3})$/.exec(trimmed)
  if (hex3) {
    const [r, g, b] = hex3[1]!.split('')
    return `${r}${r}${g}${g}${b}${b}`.toUpperCase()
  }
  const rgb = /^rgba?\(\s*(\d+)\s*[,\s]\s*(\d+)\s*[,\s]\s*(\d+)/i.exec(trimmed)
  if (rgb) {
    return [rgb[1], rgb[2], rgb[3]]
      .map((n) =>
        Math.max(0, Math.min(255, Number(n)))
          .toString(16)
          .padStart(2, '0'),
      )
      .join('')
      .toUpperCase()
  }
  return null
}

/** WCAG 2.1 relative luminance for a 6-digit hex color (0 = black, 1 = white). */
export function relativeLuminance(hex: string): number {
  const clean = normalizeHexColor(hex) ?? DEFAULT_TEXT_FG
  const r = parseInt(clean.slice(0, 2), 16) / 255
  const g = parseInt(clean.slice(2, 4), 16) / 255
  const b = parseInt(clean.slice(4, 6), 16) / 255
  const linear = (c: number) => (c <= 0.03928 ? c / 12.92 : ((c + 0.055) / 1.055) ** 2.4)
  return 0.2126 * linear(r) + 0.7152 * linear(g) + 0.0722 * linear(b)
}

/** WCAG 2.1 contrast ratio between two hex colors (range 1..21). */
export function contrastRatio(fgHex: string, bgHex: string): number {
  const l1 = relativeLuminance(fgHex)
  const l2 = relativeLuminance(bgHex)
  const lighter = Math.max(l1, l2)
  const darker = Math.min(l1, l2)
  return (lighter + 0.05) / (darker + 0.05)
}

/** True when hyperlink display text is a bare URL or a non-descriptive generic phrase. */
export function isUnclearHyperlinkText(text: string): boolean {
  const trimmed = text.trim()
  if (!trimmed) return true
  if (BARE_URL_RE.test(trimmed)) return true
  const normalized = trimmed
    .toLowerCase()
    .replace(/[.!?:;]+$/g, '')
    .trim()
  return GENERIC_LINK_PHRASES.has(normalized)
}

function xmlHasAltText(xml: unknown): boolean {
  if (typeof xml !== 'string' || !xml) return false
  const descr = /\bdescr="([^"]+)"/.exec(xml)
  if (descr && descr[1]!.trim().length > 0) return true
  const title = /<wp:docPr\b[^>]*\btitle="([^"]+)"/.exec(xml)
  if (title && title[1]!.trim().length > 0) return true
  return false
}

function trimmedString(v: unknown): string {
  return typeof v === 'string' ? v.trim() : ''
}

function snippet(text: string, maxLen = 60): string {
  const clean = text.replace(/\s+/g, ' ').trim()
  return clean.length > maxLen ? `${clean.slice(0, maxLen - 1)}…` : clean
}

function pickHighContrastColor(bgHex: string): string {
  return contrastRatio('000000', bgHex) >= contrastRatio('FFFFFF', bgHex) ? '000000' : 'FFFFFF'
}

/**
 * Inspect a ProseMirror document and return all accessibility errors and warnings
 * in document order.
 */
export function checkDocumentAccessibility(doc: PmNode, options?: A11yCheckOptions): A11yIssue[] {
  const pageBg = normalizeHexColor(options?.pageBackgroundHex) ?? DEFAULT_PAGE_BG
  const minContrast = options?.minContrastRatio ?? DEFAULT_MIN_CONTRAST
  const issues: A11yIssue[] = []
  let seq = 0
  const nextId = (ruleId: A11yRuleId) => `a11y-${ruleId}-${++seq}`

  let lastHeadingLevel = 0

  const inspectBlockInlineLinksAndContrast = (
    blockNode: PmNode,
    blockPos: number,
    inheritedBg: string,
  ) => {
    const blockShading =
      normalizeHexColor(blockNode.attrs?.shadingDisplay) ??
      normalizeHexColor(blockNode.attrs?.shading) ??
      normalizeHexColor(blockNode.attrs?.fill) ??
      inheritedBg

    // Track contiguous link runs so a styled link across multiple text nodes is checked as one phrase
    let activeLinkHref: string | null = null
    let activeLinkStart = -1
    let activeLinkEnd = -1
    let activeLinkText = ''

    const flushActiveLink = () => {
      if (activeLinkHref !== null && activeLinkStart >= 0) {
        if (isUnclearHyperlinkText(activeLinkText)) {
          const display = snippet(activeLinkText) || activeLinkHref
          issues.push({
            id: nextId('unclear-hyperlink'),
            ruleId: 'unclear-hyperlink',
            severity: 'warning',
            category: 'Unclear Hyperlink Text',
            title: 'Unclear hyperlink text',
            detail: `Replace "${display}" with descriptive text that explains the link destination.`,
            pos: activeLinkStart,
            endPos: activeLinkEnd,
            nodeType: 'link',
            excerpt: display,
            quickFix: {
              kind: 'edit-link-text',
              label: 'Edit Link Text',
            },
          })
        }
      }
      activeLinkHref = null
      activeLinkStart = -1
      activeLinkEnd = -1
      activeLinkText = ''
    }

    let childOffset = 1 // inside block node
    blockNode.forEach((child) => {
      const childPos = blockPos + childOffset
      childOffset += child.nodeSize

      if (!child.isText) {
        flushActiveLink()
        // Inline images inside paragraphs/headings/list items
        if (child.type.name === 'docInlineImage' || child.type.name === 'image') {
          const alt =
            trimmedString(child.attrs?.altText) ||
            trimmedString(child.attrs?.alt) ||
            (xmlHasAltText(child.attrs?.xml) ? 'xml-alt' : '')
          if (!alt) {
            issues.push({
              id: nextId('missing-alt-text'),
              ruleId: 'missing-alt-text',
              severity: 'error',
              category: 'Missing Alternative Text',
              title: 'Image missing alternative text',
              detail: 'Add concise alt text describing the image for screen reader users.',
              pos: childPos,
              endPos: childPos + child.nodeSize,
              nodeType: child.type.name,
              excerpt: 'Inline image',
              quickFix: {
                kind: 'set-alt-text',
                label: 'Add Alt Text',
              },
            })
          }
        }
        return
      }

      const text = child.text ?? ''
      const linkMark = child.marks.find((m) => m.type.name === 'link')
      if (linkMark) {
        const href = String(linkMark.attrs?.href ?? '')
        if (activeLinkHref === href && activeLinkEnd === childPos) {
          activeLinkText += text
          activeLinkEnd = childPos + child.nodeSize
        } else {
          flushActiveLink()
          activeLinkHref = href
          activeLinkStart = childPos
          activeLinkEnd = childPos + child.nodeSize
          activeLinkText = text
        }
      } else {
        flushActiveLink()
      }

      // Check contrast on non-whitespace text runs carrying explicit foreground or background styling
      if (text.trim().length > 0) {
        const styleMark = child.marks.find(
          (m) => m.type.name === 'docTextStyle' || m.type.name === 'textStyle',
        )
        const explicitFg = normalizeHexColor(styleMark?.attrs?.color)
        const highlightBg = normalizeHexColor(styleMark?.attrs?.highlight)
        const runShadingBg =
          normalizeHexColor(styleMark?.attrs?.shadingDisplay) ??
          normalizeHexColor(styleMark?.attrs?.shading)
        const explicitBg = highlightBg ?? runShadingBg
        const effectiveBg = explicitBg ?? blockShading
        const effectiveFg = explicitFg ?? DEFAULT_TEXT_FG

        // Audit whenever explicit text color, highlight/run shading, or non-default block shading is used
        if (explicitFg !== null || explicitBg !== null || blockShading !== pageBg) {
          const ratio = contrastRatio(effectiveFg, effectiveBg)
          if (ratio < minContrast) {
            const rounded = Math.round(ratio * 10) / 10
            issues.push({
              id: nextId('low-contrast'),
              ruleId: 'low-contrast',
              severity: 'error',
              category: 'Hard-to-Read Text Contrast',
              title: `Low text contrast (${rounded}:1)`,
              detail: `Text color #${effectiveFg} on #${effectiveBg} has a ${rounded}:1 contrast ratio (WCAG AA requires at least ${minContrast}:1).`,
              pos: childPos,
              endPos: childPos + child.nodeSize,
              nodeType: 'text',
              excerpt: snippet(text),
              quickFix: {
                kind: 'fix-contrast',
                label: 'Fix Contrast',
                suggestedColor: pickHighContrastColor(effectiveBg),
              },
            })
          }
        }
      }
    })

    flushActiveLink()
  }

  const walk = (node: PmNode, pos: number, inheritedBg: string) => {
    const typeName = node.type.name

    // Rule 2: Heading hierarchy
    if (typeName === 'docHeading' || typeName === 'heading') {
      const level = Math.max(1, Math.min(6, Number(node.attrs?.level) || 1))
      if (
        (lastHeadingLevel > 0 && level > lastHeadingLevel + 1) ||
        (lastHeadingLevel === 0 && level > 2)
      ) {
        const expected = lastHeadingLevel > 0 ? lastHeadingLevel + 1 : 1
        const headingText = snippet(node.textContent)
        issues.push({
          id: nextId('skipped-heading-level'),
          ruleId: 'skipped-heading-level',
          severity: 'warning',
          category: 'Heading Hierarchy',
          title: `Skipped heading level (H${level})`,
          detail:
            lastHeadingLevel > 0
              ? `Heading ${level} follows Heading ${lastHeadingLevel} without Heading ${expected}.`
              : `Document starts with Heading ${level} instead of Heading 1.`,
          pos,
          endPos: pos + node.nodeSize,
          nodeType: typeName,
          excerpt: headingText || `Heading ${level}`,
          quickFix: {
            kind: 'fix-heading-level',
            label: `Change to Heading ${expected}`,
            targetLevel: expected,
          },
        })
      }
      lastHeadingLevel = level
      inspectBlockInlineLinksAndContrast(node, pos, inheritedBg)
      return
    }

    // Paragraphs & list items
    if (typeName === 'docParagraph' || typeName === 'paragraph' || typeName === 'docListItem') {
      inspectBlockInlineLinksAndContrast(node, pos, inheritedBg)
      return
    }

    // Rule 1: Protected blocks (images, shapes, textboxes, charts, diagrams)
    if (typeName === 'docProtected') {
      if (node.attrs?.invisibleMarker === true || node.attrs?.decorative === true) return
      const blockType = String(node.attrs?.blockType ?? 'passthrough')
      const hasTextboxes = Array.isArray(node.attrs?.textboxes) && node.attrs.textboxes.length > 0
      const isImage = blockType === 'image'
      const isShapeOrObject =
        blockType === 'shape' ||
        blockType === 'textbox' ||
        blockType === 'chart' ||
        blockType === 'diagram' ||
        hasTextboxes

      if (isImage || isShapeOrObject) {
        const directAlt = trimmedString(node.attrs?.imageAlt) || trimmedString(node.attrs?.altText)
        const textboxAlt = hasTextboxes
          ? (node.attrs.textboxes as Array<{ altText?: string; descr?: string }>).some(
              (tb) => trimmedString(tb?.altText).length > 0 || trimmedString(tb?.descr).length > 0,
            )
          : false
        if (!directAlt && !textboxAlt) {
          const kindLabel = isImage ? 'Image' : blockType === 'chart' ? 'Chart' : 'Shape'
          issues.push({
            id: nextId('missing-alt-text'),
            ruleId: 'missing-alt-text',
            severity: 'error',
            category: 'Missing Alternative Text',
            title: `${kindLabel} missing alternative text`,
            detail: `Add alternative text describing this ${kindLabel.toLowerCase()} for assistive technologies.`,
            pos,
            endPos: pos + node.nodeSize,
            nodeType: typeName,
            excerpt: trimmedString(node.attrs?.label) || kindLabel,
            quickFix: {
              kind: 'set-alt-text',
              label: 'Add Alt Text',
            },
          })
        }
      }
      return
    }

    // Rules 1 & 4: Tables (alt text, header row, merged/split cells, plus cell inner content)
    if (typeName === 'docTable' || typeName === 'table') {
      const tableAlt =
        trimmedString(node.attrs?.tblDescription) ||
        trimmedString(node.attrs?.tblCaption) ||
        trimmedString(node.attrs?.altText)

      if (!tableAlt) {
        issues.push({
          id: nextId('missing-alt-text'),
          ruleId: 'missing-alt-text',
          severity: 'error',
          category: 'Missing Alternative Text',
          title: 'Table missing alternative text',
          detail: 'Add a table caption or description so screen readers can summarize the table.',
          pos,
          endPos: pos + node.nodeSize,
          nodeType: typeName,
          excerpt: `Table (${node.childCount} rows)`,
          quickFix: {
            kind: 'set-alt-text',
            label: 'Add Table Description',
          },
        })
      }

      // Check header row (repeatHeader / tblHeader / docTableHeader cells)
      const firstRow = node.firstChild
      let hasHeaderRow = false
      if (firstRow) {
        if (firstRow.attrs?.repeatHeader === true || firstRow.attrs?.tblHeader === true) {
          hasHeaderRow = true
        } else {
          firstRow.forEach((cell) => {
            if (cell.type.name === 'docTableHeader' || cell.type.name === 'tableHeader') {
              hasHeaderRow = true
            }
          })
        }
      }
      if (!hasHeaderRow && node.childCount > 0) {
        issues.push({
          id: nextId('table-missing-header'),
          ruleId: 'table-missing-header',
          severity: 'error',
          category: 'Table Structure',
          title: 'Table missing header row',
          detail:
            'Designate the first row as a repeating header row (tblHeader) so column headers are announced.',
          pos,
          endPos: pos + node.nodeSize,
          nodeType: typeName,
          excerpt: `Table (${node.childCount} rows)`,
          quickFix: {
            kind: 'set-table-header',
            label: 'Set Header Row',
          },
        })
      }

      // Check merged/split cells and descend into cell contents
      let hasMergedOrSplit = false
      const tblBg = normalizeHexColor(node.attrs?.tblFill) ?? inheritedBg
      let rowOffset = 1
      node.forEach((row) => {
        const rowPos = pos + rowOffset
        rowOffset += row.nodeSize
        let cellOffset = 1
        row.forEach((cell) => {
          const cellPos = rowPos + cellOffset
          cellOffset += cell.nodeSize
          const colspan = Number(cell.attrs?.colspan) || 1
          const rowspan = Number(cell.attrs?.rowspan) || 1
          if (colspan > 1 || rowspan > 1 || cell.attrs?.mergeGap === true) {
            hasMergedOrSplit = true
          }
          const cellBg =
            normalizeHexColor(cell.attrs?.shading) ?? normalizeHexColor(cell.attrs?.fill) ?? tblBg
          let innerOffset = 1
          cell.forEach((child) => {
            walk(child, cellPos + innerOffset, cellBg)
            innerOffset += child.nodeSize
          })
        })
      })

      if (hasMergedOrSplit) {
        issues.push({
          id: nextId('table-merged-cells'),
          ruleId: 'table-merged-cells',
          severity: 'warning',
          category: 'Table Structure',
          title: 'Table uses merged or split cells',
          detail:
            'Use a simple rectangular grid without merged or split cells so screen readers navigate predictably.',
          pos,
          endPos: pos + node.nodeSize,
          nodeType: typeName,
          excerpt: `Table (${node.childCount} rows)`,
        })
      }
      return
    }

    // Generic container descent
    let childOffset = 1
    node.forEach((child) => {
      walk(child, pos + childOffset, inheritedBg)
      childOffset += child.nodeSize
    })
  }

  let topOffset = 0
  doc.forEach((child) => {
    walk(child, topOffset, pageBg)
    topOffset += child.nodeSize
  })

  return issues
}

/**
 * Execute an offline quick-fix transaction against a Tiptap / ProseMirror Editor
 * for a given A11yIssue. Returns true when a document change was dispatched.
 */
export function applyA11yQuickFix(
  editor: Editor | null,
  issue: A11yIssue,
  customValue?: string,
): boolean {
  if (!editor || editor.isDestroyed || !editor.isEditable || !issue.quickFix) return false
  const { state, view } = editor
  const docSize = state.doc.content.size
  if (issue.pos < 0 || issue.pos > docSize) return false

  const tr = state.tr
  const fix = issue.quickFix

  switch (fix.kind) {
    case 'set-alt-text': {
      const value = (customValue ?? fix.suggestedValue ?? '').trim()
      if (!value) return false
      const node = state.doc.nodeAt(issue.pos)
      if (!node) return false
      if (node.type.name === 'docInlineImage') {
        tr.setNodeMarkup(issue.pos, undefined, { ...node.attrs, altText: value })
      } else if (node.type.name === 'image') {
        tr.setNodeMarkup(issue.pos, undefined, { ...node.attrs, alt: value })
      } else if (node.type.name === 'docProtected') {
        tr.setNodeMarkup(issue.pos, undefined, { ...node.attrs, imageAlt: value })
      } else if (node.type.name === 'docTable') {
        tr.setNodeMarkup(issue.pos, undefined, {
          ...node.attrs,
          tblDescription: value,
          tblAltEdited: true,
        })
      } else if (node.type.name === 'table') {
        tr.setNodeMarkup(issue.pos, undefined, { ...node.attrs, altText: value })
      } else {
        return false
      }
      view.dispatch(tr)
      return true
    }

    case 'fix-heading-level': {
      const level = fix.targetLevel
      if (!level) return false
      const node = state.doc.nodeAt(issue.pos)
      if (!node || (node.type.name !== 'docHeading' && node.type.name !== 'heading')) return false
      tr.setNodeMarkup(issue.pos, undefined, { ...node.attrs, level })
      view.dispatch(tr)
      return true
    }

    case 'fix-contrast': {
      const color = normalizeHexColor(customValue ?? fix.suggestedColor)
      if (!color) return false
      const styleMarkType = state.schema.marks.docTextStyle ?? state.schema.marks.textStyle
      if (!styleMarkType) return false
      const from = Math.max(0, issue.pos)
      const to = Math.min(docSize, issue.endPos)
      if (to <= from) return false
      const existingNode = state.doc.nodeAt(from)
      const existingMark = existingNode?.marks.find((m) => m.type === styleMarkType)
      const nextAttrs = { ...(existingMark?.attrs ?? {}), color }
      tr.addMark(from, to, styleMarkType.create(nextAttrs))
      view.dispatch(tr)
      return true
    }

    case 'set-table-header': {
      const tableNode = state.doc.nodeAt(issue.pos)
      if (!tableNode || (tableNode.type.name !== 'docTable' && tableNode.type.name !== 'table')) {
        return false
      }
      const firstRowPos = issue.pos + 1
      const firstRow = state.doc.nodeAt(firstRowPos)
      if (!firstRow) return false
      tr.setNodeMarkup(firstRowPos, undefined, {
        ...firstRow.attrs,
        repeatHeader: true,
        repeatHeaderEdited: true,
      })
      view.dispatch(tr)
      return true
    }

    case 'edit-link-text': {
      const nextText = (customValue ?? fix.suggestedValue ?? '').trim()
      if (!nextText) return false
      const from = Math.max(0, issue.pos)
      const to = Math.min(docSize, issue.endPos)
      if (to <= from) return false
      const startNode = state.doc.nodeAt(from)
      const marks = startNode?.marks ?? []
      tr.replaceWith(from, to, state.schema.text(nextText, marks))
      view.dispatch(tr)
      return true
    }
  }
}
