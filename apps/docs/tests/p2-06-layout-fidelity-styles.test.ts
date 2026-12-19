/**
 * P2-06 verification suite:
 * - True horizontal character scaling (w:w scaleX + inline advance + multi-line fallback)
 * - Even-page inside/outside floating table horizontal parity
 * - Section-start float clearing across section breaks
 * - Character-relative horizontal anchor (relativeFrom="character")
 * - Full Word-parity StyleDialog (linked/table types, next, autoRedefine, Format sub-sections)
 * - 4-layer Style Inspector & RevealFormattingDialog with clear actions and quick edit links
 * - Off-screen content-visibility virtualization in large-document.ts
 */
import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { act, createElement } from 'react'
import { createRoot, type Root } from 'react-dom/client'
import type { StyleInfo } from '@genoffice/docx-engine'
import { t } from '../src/renderer/i18n/locale'
import {
  canUseScaleXBox,
  charScaleSpec,
  charScaleTokenSegments,
  scaledAdvanceDeltaEm,
} from '../src/renderer/text-layout/char-scale'
import {
  CHAR_SCALE_CLASS,
  inlineRunsOf,
  inlineSegments,
} from '../src/renderer/text-layout/inline-segments'
import {
  computeSectionedSlicesF2,
  pinnedFloatPage,
  resolveCharacterAnchorX,
  resolveFloatHOrigin,
  resolveFloatHSpec,
  resolveFloatTablePageX,
} from '../src/renderer/pagination-slices'
import {
  applyGapLedger,
  buildPageCuts,
  pageLeadsOf,
  resolveCutFloatHorizontal,
} from '../src/renderer/pagination-cuts'
import {
  measureCharacterAnchorOffsetPx,
  measureCharacterAnchorX,
} from '../src/renderer/pagination-measure'
import type {
  BlockBox,
  PageSlice,
  SectionGeom,
  SliceOutputs,
} from '../src/renderer/pagination-types'
import {
  StyleDialog,
  formValuesOf,
  upsertFromForm,
  type StyleDialogUpsert,
  type StyleFormValues,
} from '../src/renderer/components/StyleDialog'
import {
  RevealFormattingDialog,
  layeredFormatting,
} from '../src/renderer/components/RevealFormattingDialog'
import {
  EMPTY_FORMAT_STATE,
  type RibbonFormatState,
} from '../src/renderer/components/ribbon-format-state'
import {
  VIRTUALIZE_DOC_WEIGHT,
  applyContentVisibilityVirtualization,
  clearContentVisibilityVirtualization,
  shouldVirtualizeDocument,
} from '../src/renderer/large-document'

// ── 1. True horizontal character scaling (w:w) ───────────────────────────────

describe('true horizontal character scaling (w:w)', () => {
  it('emits display:inline-block + transform:scaleX with matching negative/positive advance delta', () => {
    const condensed = charScaleSpec('Hello', 50)!
    expect(condensed.mode).toBe('scaleX')
    expect(condensed.scale).toBe(0.5)
    expect(condensed.advanceDeltaEm).toBeLessThan(0)
    expect(condensed.advanceDeltaEm).toBe(scaledAdvanceDeltaEm('Hello', 50))
    expect(condensed.cssDecls).toContain('display:inline-block')
    expect(condensed.cssDecls).toContain('transform:scaleX(0.5)')
    expect(condensed.cssDecls).toContain(`margin-right:${condensed.advanceDeltaEm}em`)

    const expanded = charScaleSpec('Wide', 150)!
    expect(expanded.mode).toBe('scaleX')
    expect(expanded.scale).toBe(1.5)
    expect(expanded.advanceDeltaEm).toBeGreaterThan(0)
    expect(expanded.cssDecls).toContain('display:inline-block')
    expect(expanded.cssDecls).toContain('transform:scaleX(1.5)')
    expect(expanded.cssDecls).toContain(`margin-right:${expanded.advanceDeltaEm}em`)

    expect(charScaleSpec('Normal', 100)).toBeNull()
  })

  it('splits multi-word runs into per-word scaleX tokens and safely falls back for multi-line spans', () => {
    const tokens = charScaleTokenSegments('Alpha Beta Gamma', 80)
    expect(tokens).toHaveLength(3)
    expect(tokens.map((t) => 'Alpha Beta Gamma'.slice(t.from, t.to))).toEqual([
      'Alpha',
      'Beta',
      'Gamma',
    ])
    for (const tok of tokens) {
      expect(tok.spec.mode).toBe('scaleX')
      expect(tok.spec.cssDecls).toContain('transform:scaleX(0.8)')
    }

    // Explicit multi-line span or embedded newline falls back cleanly to letter-spacing
    expect(canUseScaleXBox('Line1\nLine2')).toBe(false)
    const multiline = charScaleTokenSegments('Line1\nLine2', 120)
    expect(multiline).toHaveLength(1)
    expect(multiline[0].spec.mode).toBe('letterSpacing')
    expect(multiline[0].spec.cssDecls[0]).toMatch(/^letter-spacing:/)

    // Long CJK run chunks into breakable scaleX boxes instead of one unbreakable slab
    const cjk = '中文水平字符缩放测试样例段落'
    const cjkSegs = charScaleTokenSegments(cjk, 75, { maxCjkChars: 4 })
    expect(cjkSegs.length).toBeGreaterThan(2)
    expect(cjkSegs.every((s) => s.spec.mode === 'scaleX')).toBe(true)
  })

  it('wires charScalePct through inlineRunsOf and inlineSegments', () => {
    const { runs } = inlineRunsOf([
      { text: 'Plain ', charScalePct: 100 },
      { text: 'Scaled Text', charScalePct: 140 },
    ])
    const res = inlineSegments({
      runs,
      autospace: null,
      inheritedAscii: null,
      inheritedEa: null,
      wordWrap: false,
      balancedSpaces: false,
      justified: false,
      simsunGapLineHeight: null,
    })
    const scaleSegs = res.segments.filter((s) => s.cls === CHAR_SCALE_CLASS)
    expect(scaleSegs).toHaveLength(2)
    expect(scaleSegs[0].style).toContain('display:inline-block')
    expect(scaleSegs[0].style).toContain('transform:scaleX(1.4)')
  })
})

// ── 2. Even-page inside/outside floating table horizontal parity ─────────────

describe('even-page inside/outside floating table horizontal parity', () => {
  it('mirrors inside/outside and insideMargin/outsideMargin on even pages', () => {
    // Odd page: inside = left, outside = right
    expect(resolveFloatHSpec('inside', 1)).toBe('left')
    expect(resolveFloatHSpec('outside', 1)).toBe('right')
    expect(resolveFloatHOrigin('insideMargin', 1)).toBe('leftMargin')
    expect(resolveFloatHOrigin('outsideMargin', 1)).toBe('rightMargin')

    // Even page: inside = right, outside = left
    expect(resolveFloatHSpec('inside', 2)).toBe('right')
    expect(resolveFloatHSpec('outside', 2)).toBe('left')
    expect(resolveFloatHOrigin('insideMargin', 2)).toBe('rightMargin')
    expect(resolveFloatHOrigin('outsideMargin', 2)).toBe('leftMargin')

    // Non-mirrored keywords remain unchanged on odd and even pages
    expect(resolveFloatHSpec('left', 2)).toBe('left')
    expect(resolveFloatHSpec('center', 2)).toBe('center')
    expect(resolveFloatHSpec('right', 2)).toBe('right')
  })

  it('positions margin-inside floating table on left edge on odd page 1 and right edge on even page 2', () => {
    const common = {
      xSpec: 'inside',
      horzAnchor: 'margin',
      widthPx: 200,
      pageWidthPx: 816,
      marginLeftPx: 96,
      marginRightPx: 96,
    }
    const odd = resolveFloatTablePageX({ ...common, pageNo: 1 })
    const even = resolveFloatTablePageX({ ...common, pageNo: 2 })
    // Margin band is [96, 720] (width 624): odd inside = 96, even inside = 720 - 200 = 520
    expect(odd.align).toBe('left')
    expect(odd.pageX).toBe(96)
    expect(odd.evenPage).toBe(false)

    expect(even.align).toBe('right')
    expect(even.pageX).toBe(520)
    expect(even.evenPage).toBe(true)

    // Cut helper delegates pageNo directly from PageCut
    const viaCut = resolveCutFloatHorizontal({ pageNo: 2 }, { ...common, xSpec: 'outside' })
    expect(viaCut.align).toBe('left')
    expect(viaCut.pageX).toBe(96)
  })
})

// ── 3. Section-start float clearing ──────────────────────────────────────────

describe('section-start float clearing', () => {
  const block = (top: number, height: number, extra?: Partial<BlockBox>): BlockBox => ({
    top,
    height,
    ...extra,
  })

  it('keeps section 0 floats pinned strictly to section 0 pages even at the section seam', () => {
    const slices: PageSlice[] = [
      { start: 0, end: 200, section: 0 },
      { start: 200, end: 600, section: 1 },
    ]
    // Float at the seam boundary (anchorTop = 200) in section 0 must stay on page 0
    expect(pinnedFloatPage(slices, 200, 0)).toBe(0)
    expect(pinnedFloatPage(slices, 200, 1)).toBe(1)

    const el0 = document.createElement('table')
    const el1 = document.createElement('p')
    const blocks: BlockBox[] = [
      block(200, 80, { el: el0, section: 0, floatTable: true, floated: true }),
      block(200, 40, { el: el1, section: 1 }),
    ]
    const geoms: SectionGeom[] = [
      { contentHeight: 600, forceBreak: false },
      { contentHeight: 600, forceBreak: true, startType: 'nextPage' },
    ]
    const cuts = buildPageCuts(blocks, slices, geoms, [
      { headerPx: 0, footerPx: 0 },
      { headerPx: 0, footerPx: 0 },
    ])
    expect(cuts[0].floats).toEqual([0])
    expect(cuts[1].floats).toEqual([])
  })

  it('clears hanging side-floats and pending float carries across a section break', () => {
    const geoms: SectionGeom[] = [
      { contentHeight: 400, forceBreak: false },
      { contentHeight: 400, forceBreak: true, startType: 'nextPage' },
    ]
    const out: SliceOutputs = { floatCarries: [], floatPullUps: [] }
    const blocks: BlockBox[] = [
      // Section 0 ends with a side-float hanging past block 0's text bottom
      block(0, 120, { section: 0, sideFloatBottom: 380 }),
      // Section 1 opens on a new page: must NOT inherit a carry spacer from section 0
      block(120, 60, { section: 1 }),
    ]
    const slices = computeSectionedSlicesF2(blocks, geoms, 400, out)
    expect(slices).toHaveLength(2)
    expect(slices[0].section).toBe(0)
    expect(slices[1].section).toBe(1)
    expect(out.floatCarries).toEqual([])
    expect(slices[1].start).toBe(120)
  })

  it('includes section-start block leads in pageLeadsOf so wrap obstacles clear at section boundaries', () => {
    const el0 = document.createElement('div')
    const el1 = document.createElement('p')
    const blocks: BlockBox[] = [
      block(0, 100, { el: el0, section: 0 }),
      block(100, 40, { el: el1, section: 1 }),
    ]
    const slices: PageSlice[] = [
      { start: 0, end: 100, section: 0 },
      { start: 100, end: 140, section: 1 },
    ]
    const geoms: SectionGeom[] = [
      { contentHeight: 500, forceBreak: false },
      { contentHeight: 500, forceBreak: true, startType: 'nextPage' },
    ]
    const cuts = buildPageCuts(blocks, slices, geoms, [
      { headerPx: 0, footerPx: 0 },
      { headerPx: 0, footerPx: 0 },
    ])
    applyGapLedger(cuts, [
      {
        page: 1,
        kind: 'cut',
        heightPx: 0,
        marginBottomPx: 48,
        marginTopPx: 48,
        marginLeftPx: 72,
        pullUpPx: 0,
        repeatHeaderPx: 0,
      },
    ])
    const leads = pageLeadsOf(cuts, blocks)
    expect(leads.get(el1)).toBe(1)
  })
})

// ── 4. Character-relative horizontal anchor (relativeFrom="character") ────────

describe('character-relative horizontal anchor (relativeFrom="character")', () => {
  it('resolves against the anchor run X offset instead of blindly falling back to column edge', () => {
    // 72pt (= 96px) posOffset after a 27-char run ending at 162px in a column starting at 96px
    const resolved = resolveCharacterAnchorX({
      anchorRunOffsetPx: 162,
      columnLeftPx: 96,
      posOffsetPx: 96,
    })
    expect(resolved.usedAnchorRun).toBe(true)
    expect(resolved.originColumnX).toBe(162)
    expect(resolved.columnX).toBe(258)
    expect(resolved.pageX).toBe(354)

    // Alignment keyword relative to anchor character (right aligns object right edge to anchor X)
    const rightAligned = resolveCharacterAnchorX({
      anchorRunOffsetPx: 200,
      columnLeftPx: 96,
      xSpec: 'right',
      widthPx: 80,
    })
    expect(rightAligned.columnX).toBe(120)
    expect(rightAligned.pageX).toBe(216)

    // Without anchor run measurement, falls back cleanly to paragraph indent / column edge
    const fallback = resolveCharacterAnchorX({
      anchorRunOffsetPx: null,
      columnLeftPx: 96,
      fallbackIndentPx: 36,
      posOffsetPx: 96,
    })
    expect(fallback.usedAnchorRun).toBe(false)
    expect(fallback.columnX).toBe(132)
    expect(fallback.pageX).toBe(228)
  })

  it('measures DOM character anchor offset via explicit dataset or element geometry', () => {
    const p = document.createElement('p')
    const anchor = document.createElement('span')
    anchor.dataset.anchorCharX = '148.5'
    p.appendChild(anchor)

    expect(measureCharacterAnchorOffsetPx(anchor, p, 1)).toBe(148.5)
    const res = measureCharacterAnchorX(anchor, p, { columnLeftPx: 72, posOffsetPx: 96 })
    expect(res.usedAnchorRun).toBe(true)
    expect(res.columnX).toBe(244.5)
    expect(res.pageX).toBe(316.5)

    // Geometry fallback via getBoundingClientRect when dataset attribute is absent
    delete anchor.dataset.anchorCharX
    p.getBoundingClientRect = () => new DOMRect(100, 0, 500, 20)
    anchor.getBoundingClientRect = () => new DOMRect(240, 0, 0, 20)
    expect(measureCharacterAnchorOffsetPx(anchor, p, 1)).toBe(140)
  })
})

// ── 5. Upgraded StyleDialog ──────────────────────────────────────────────────

describe('upgraded StyleDialog (full Word parity)', () => {
  const styles = new Map<string, StyleInfo>([
    [
      'Normal',
      {
        styleId: 'Normal',
        name: 'Normal',
        type: 'paragraph',
        isDefault: true,
        display: { fontAscii: 'Calibri', sizeHalfPoints: 22 },
      },
    ],
    [
      'Heading1',
      {
        styleId: 'Heading1',
        name: 'heading 1',
        type: 'paragraph',
        basedOn: 'Normal',
        display: {
          fontAscii: 'Calibri Light',
          sizeHalfPoints: 32,
          bold: true,
          underline: true,
          caps: 'all',
          indentLeftTwips: 240,
          indentFirstLineTwips: -120,
          keepNext: true,
          keepLines: true,
          widowControl: false,
          tabStops: [{ pos: 720, val: 'right', leader: 'dot' }],
          shadingFill: 'EAEAEA',
        },
        numPr: { numId: '3', ilvl: 1 },
      },
    ],
    [
      'TableGrid',
      {
        styleId: 'TableGrid',
        name: 'Table Grid',
        type: 'table',
      },
    ],
  ])

  let root: Root
  let container: HTMLElement

  beforeEach(() => {
    ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
  })

  afterEach(() => {
    act(() => root.unmount())
    container.remove()
  })

  it('formValuesOf and upsertFromForm round-trip next, autoRedefine, linked, caps and paragraph sub-fields', () => {
    const initial = formValuesOf(styles.get('Heading1')!)
    expect(initial.underline).toBe(true)
    expect(initial.allCaps).toBe(true)
    expect(initial.indentLeftPt).toBe(12)
    expect(initial.indentSpecial).toBe('hanging')
    expect(initial.indentSpecialPt).toBe(6)
    expect(initial.keepNext).toBe(true)
    expect(initial.keepLines).toBe(true)
    expect(initial.widowControl).toBe(false)
    expect(initial.tabStops).toEqual([{ pos: 720, val: 'right', leader: 'dot' }])
    expect(initial.numId).toBe('3')
    expect(initial.numLevel).toBe(1)

    const values: StyleFormValues = {
      ...initial,
      name: 'Callout Linked',
      type: 'linked',
      next: 'Normal',
      autoRedefine: true,
      strike: true,
      smallCaps: true,
      allCaps: false,
      indentRightPt: 18,
      indentSpecial: 'firstLine',
      indentSpecialPt: 24,
      borderStyle: 'box',
      borderColor: '1F4E79',
      shadingFill: 'F2F5FA',
    }
    const up = upsertFromForm('CalloutLinked', values, 'all', true)
    expect(up.type).toBe('paragraph')
    expect(up.linked).toBe(true)
    expect(up.next).toBe('Normal')
    expect(up.autoRedefine).toBe(true)
    expect(up.rPr).toMatchObject({
      underline: true,
      strike: true,
      caps: false,
      smallCaps: true,
    })
    expect(up.pPr).toMatchObject({
      indentLeftTwips: 240,
      indentRightTwips: 360,
      firstLineTwips: 480,
      keepNext: true,
      keepLines: true,
      widowControl: false,
      tabStops: [{ pos: 720, val: 'right', leader: 'dot' }],
      numPr: { numId: '3', ilvl: 1 },
    })
    expect(up.bordersShading).toEqual({
      borderStyle: 'box',
      borderColor: '1F4E79',
      shadingFill: 'F2F5FA',
    })
  })

  it('renders linked/table types, next, autoRedefine and expandable Format sub-sections interactively', () => {
    const submitted: StyleDialogUpsert[] = []
    const baseInitial: StyleFormValues = {
      name: 'Custom Note',
      type: 'paragraph',
      basedOn: 'Normal',
      font: 'Calibri',
      eastAsiaFont: '',
      sizePt: 11,
      bold: false,
      italic: false,
      color: '',
      align: 'left',
      spaceBeforePt: 0,
      spaceAfterPt: 6,
      lineSpacing: 1.15,
    }

    act(() => {
      root.render(
        createElement(StyleDialog, {
          target: null,
          initial: baseInitial,
          styles,
          pending: {},
          onSubmit: (up) => submitted.push(up),
          onClose: () => {},
        }),
      )
    })

    // Style type dropdown exposes all 4 Word types
    const typeSelect = container.querySelector<HTMLSelectElement>(
      `select[aria-label="${t('ribbonStyleDialogType')}"]`,
    )!
    expect([...typeSelect.options].map((o) => o.value)).toEqual([
      'paragraph',
      'character',
      'linked',
      'table',
    ])

    // Switch to Linked style, set following paragraph to Normal, check Automatically update
    act(() => {
      typeSelect.value = 'linked'
      typeSelect.dispatchEvent(new Event('change', { bubbles: true }))
    })
    const nextSelect = container.querySelector<HTMLSelectElement>(
      'select[aria-label="Style for following paragraph"]',
    )!
    act(() => {
      nextSelect.value = 'Normal'
      nextSelect.dispatchEvent(new Event('change', { bubbles: true }))
    })
    const autoUpdateCheckbox = [...container.querySelectorAll<HTMLLabelElement>('label')]
      .find((l) => l.textContent?.includes('Automatically update'))!
      .querySelector<HTMLInputElement>('input[type="checkbox"]')!
    act(() => {
      autoUpdateCheckbox.click()
    })

    // Expand Format ▾ menu and open Paragraph sub-section
    const formatBtn = container.querySelector<HTMLButtonElement>('.style-dialog-format-btn')!
    act(() => {
      formatBtn.click()
    })
    const formatTabs = [
      ...container.querySelectorAll<HTMLButtonElement>('.style-dialog-format-tab'),
    ]
    expect(formatTabs.map((b) => b.textContent)).toEqual([
      t('appParagraph'),
      'Tabs',
      'Borders & Shading',
      'Numbering',
    ])

    act(() => {
      formatTabs[0].click()
    })
    const paraPanel = container.querySelector('[data-format-panel="paragraph"]')!
    expect(paraPanel).not.toBeNull()
    const keepNextBox = [...paraPanel.querySelectorAll<HTMLLabelElement>('label')]
      .find((l) => l.textContent?.includes(t('appParaKeepWithNext')))!
      .querySelector<HTMLInputElement>('input[type="checkbox"]')!
    act(() => {
      keepNextBox.click()
    })

    // Submit and verify emitted StyleDialogUpsert
    const okBtn = container.querySelector<HTMLButtonElement>('.btn-primary')!
    act(() => {
      okBtn.click()
    })
    expect(submitted).toHaveLength(1)
    expect(submitted[0]).toMatchObject({
      styleId: 'CustomNote',
      type: 'paragraph',
      linked: true,
      next: 'Normal',
      autoRedefine: true,
      pPr: expect.objectContaining({ keepNext: true }),
    })
  })
})

// ── 6. 4-layer RevealFormattingDialog ────────────────────────────────────────

describe('4-layer Style Inspector & RevealFormattingDialog', () => {
  const styles = new Map<string, StyleInfo>([
    [
      'Normal',
      {
        styleId: 'Normal',
        name: 'Normal',
        type: 'paragraph',
        isDefault: true,
        display: {
          fontAscii: 'Calibri',
          sizeHalfPoints: 22,
          align: 'left',
          spaceAfterTwips: 160,
        },
      },
    ],
    [
      'Emphasis',
      {
        styleId: 'Emphasis',
        name: 'Emphasis',
        type: 'character',
        display: { italic: true, color: '2F5496' },
      },
    ],
  ])

  const format: RibbonFormatState = {
    ...EMPTY_FORMAT_STATE,
    paraStyleId: 'Normal',
    charStyleId: 'Emphasis',
    fontFamily: 'Georgia',
    fontSizePt: 14,
    bold: true,
    italic: true,
    underline: true,
    textColor: 'C00000',
    align: 'justify',
    indentLeft: 720,
    spaceBefore: 120,
    spaceAfter: 160,
  }

  let root: Root
  let container: HTMLElement

  beforeEach(() => {
    ;(globalThis as Record<string, unknown>).IS_REACT_ACT_ENVIRONMENT = true
    container = document.createElement('div')
    document.body.appendChild(container)
    root = createRoot(container)
  })

  afterEach(() => {
    act(() => root.unmount())
    container.remove()
  })

  it('separates paragraph style, direct paragraph, character style and direct text formatting', () => {
    const layers = layeredFormatting(format, 'Normal', (twips) => `${twips / 20} pt`, { styles })

    expect(layers.paragraphStyle.name).toBe('Normal')
    expect(layers.paragraphStyle.props.map((p) => p.key)).toContain('font')

    expect(layers.directParagraph.hasDirect).toBe(true)
    expect(layers.directParagraph.props.map((p) => p.key)).toEqual(
      expect.arrayContaining(['align', 'indentLeft', 'spaceBefore']),
    )
    // spaceAfter matches Normal (160 twips), so it is not flagged as a direct override
    expect(layers.directParagraph.props.map((p) => p.key)).not.toContain('spaceAfter')

    expect(layers.characterStyle.name).toBe('Emphasis')
    expect(layers.characterStyle.props.map((p) => p.key)).toEqual(
      expect.arrayContaining(['italic', 'color']),
    )

    expect(layers.directText.hasDirect).toBe(true)
    expect(layers.directText.props.map((p) => p.key)).toEqual(
      expect.arrayContaining(['font', 'size', 'bold', 'underline', 'color']),
    )
    // italic comes from Emphasis character style, so it is not duplicated in direct text
    expect(layers.directText.props.map((p) => p.key)).not.toContain('italic')
  })

  it('renders all 4 layers with Ctrl+Q / Ctrl+Space clear actions and quick edit links', () => {
    const onClearPara = vi.fn()
    const onClearChar = vi.fn()
    const onEditFont = vi.fn()
    const onEditParagraph = vi.fn()
    const onModifyStyle = vi.fn()

    act(() => {
      root.render(
        createElement(RevealFormattingDialog, {
          format,
          styleName: 'Normal',
          styles,
          onClearDirectParagraph: onClearPara,
          onClearDirectCharacter: onClearChar,
          onEditFont,
          onEditParagraph,
          onModifyStyle,
          onClose: () => {},
        }),
      )
    })

    expect(container.querySelector('[data-layer="paragraph-style"]')).not.toBeNull()
    expect(container.querySelector('[data-layer="direct-paragraph"]')).not.toBeNull()
    expect(container.querySelector('[data-layer="character-style"]')).not.toBeNull()
    expect(container.querySelector('[data-layer="direct-text"]')).not.toBeNull()

    const clearParaBtn = container.querySelector<HTMLButtonElement>(
      '[data-layer="direct-paragraph"] .reveal-clear-btn',
    )!
    expect(clearParaBtn.textContent).toContain('Ctrl+Q')
    expect(clearParaBtn.disabled).toBe(false)
    act(() => clearParaBtn.click())
    expect(onClearPara).toHaveBeenCalledTimes(1)

    const clearCharBtn = container.querySelector<HTMLButtonElement>(
      '[data-layer="direct-text"] .reveal-clear-btn',
    )!
    expect(clearCharBtn.textContent).toContain('Ctrl+Space')
    expect(clearCharBtn.disabled).toBe(false)
    act(() => clearCharBtn.click())
    expect(onClearChar).toHaveBeenCalledTimes(1)

    const quickLinks = [...container.querySelectorAll<HTMLButtonElement>('.reveal-quick-link')]
    expect(quickLinks.map((b) => b.textContent)).toEqual(['Font…', 'Paragraph…', 'Modify Style…'])
    act(() => {
      quickLinks[0].click()
      quickLinks[1].click()
      quickLinks[2].click()
    })
    expect(onEditFont).toHaveBeenCalledTimes(1)
    expect(onEditParagraph).toHaveBeenCalledTimes(1)
    expect(onModifyStyle).toHaveBeenCalledWith('Normal')
  })
})

// ── 7. Large-document off-screen virtualization ──────────────────────────────

describe('large-document off-screen content-visibility virtualization', () => {
  it('virtualizes off-viewport blocks while keeping active-window and floated blocks visible', () => {
    expect(shouldVirtualizeDocument(VIRTUALIZE_DOC_WEIGHT - 1)).toBe(false)
    expect(shouldVirtualizeDocument(VIRTUALIZE_DOC_WEIGHT)).toBe(true)

    const makeEl = () => document.createElement('p')
    const blocks = [
      { el: makeEl(), top: 0, height: 48 }, // off-screen above active window
      { el: makeEl(), top: 2000, height: 60 }, // inside active window
      { el: makeEl(), top: 2200, height: 80, floated: true }, // floated: skipped
      { el: makeEl(), top: 5000, height: 120 }, // off-screen below active window
    ]

    const stats = applyContentVisibilityVirtualization(blocks, {
      startY: 1800,
      endY: 2600,
      overscanPx: 400,
    })
    expect(stats).toEqual({ total: 4, virtualized: 2, visible: 1, skipped: 1 })
    expect(blocks[0].el.style.getPropertyValue('content-visibility')).toBe('auto')
    expect(blocks[0].el.style.getPropertyValue('contain-intrinsic-size')).toBe('auto 48px')
    expect(blocks[1].el.style.getPropertyValue('content-visibility')).toBe('')
    expect(blocks[2].el.style.getPropertyValue('content-visibility')).toBe('')
    expect(blocks[3].el.style.getPropertyValue('content-visibility')).toBe('auto')
    expect(blocks[3].el.style.getPropertyValue('contain-intrinsic-size')).toBe('auto 120px')

    clearContentVisibilityVirtualization(blocks)
    expect(blocks[0].el.style.getPropertyValue('content-visibility')).toBe('')
    expect(blocks[3].el.style.getPropertyValue('contain-intrinsic-size')).toBe('')
  })
})
