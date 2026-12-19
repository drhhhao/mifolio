/**
 * Built-in starter presentation templates for Slides (File > New from Template).
 *
 * Each template generates a complete, valid 16:9 OOXML `.pptx` package with a full
 * 12-slot color scheme, Latin + CJK font scheme, standard slide layouts (Title Slide,
 * Title and Content, Section Header, Two Content, Title Only, Blank), and starter slides.
 */
import {
  addElement,
  applyCustomThemeColors,
  applyThemeFonts,
  createBlankPptx,
  deleteSlide,
  ensureBuiltinLayout,
  insertSlideWithLayout,
  openPptx,
  savePptx,
  setSlideBackground,
  type Paragraph,
  type Slide,
  type ThemeColorSlot,
  type ThemeFontSpec,
} from '@genoffice/pptx-engine'

export type BuiltinSlideTemplateId =
  'blank' | 'executive-pitch' | 'minimal-light' | 'dark-tech' | 'project-review'

export interface BuiltinSlideTemplateInfo {
  id: BuiltinSlideTemplateId
  name: string
  description: string
  category: 'general' | 'business' | 'minimal' | 'tech' | 'project'
  accentHex: string
  backgroundHex: string
  textHex: string
  majorFont: string
  minorFont: string
  slideCount: number
}

interface TemplateSlideDef {
  layoutKey: 'titleSlide' | 'titleContent' | 'sectionHeader' | 'twoContent' | 'titleOnly' | 'blank'
  title?: string
  subtitle?: string
  bodyBullets?: string[]
  rightColumnTitle?: string
  rightBullets?: string[]
  accentBar?: boolean
}

interface BuiltinTemplateSpec extends BuiltinSlideTemplateInfo {
  colors: Record<ThemeColorSlot, string>
  fonts: ThemeFontSpec
  slides: TemplateSlideDef[]
}

const TEMPLATE_SPECS: readonly BuiltinTemplateSpec[] = [
  {
    id: 'blank',
    name: 'Blank',
    description: 'Clean 16:9 presentation with standard Office theme and layouts',
    category: 'general',
    accentHex: '4472C4',
    backgroundHex: 'FFFFFF',
    textHex: '000000',
    majorFont: 'Calibri Light',
    minorFont: 'Calibri',
    slideCount: 1,
    colors: {
      dk1: '000000',
      lt1: 'FFFFFF',
      dk2: '44546A',
      lt2: 'E7E6E6',
      accent1: '4472C4',
      accent2: 'ED7D31',
      accent3: 'A5A5A5',
      accent4: 'FFC000',
      accent5: '5B9BD5',
      accent6: '70AD47',
      hlink: '0563C1',
      folHlink: '954F72',
    },
    fonts: {
      majorLatin: 'Calibri Light',
      minorLatin: 'Calibri',
      majorEa: 'DengXian Light',
      minorEa: 'DengXian',
    },
    slides: [{ layoutKey: 'blank' }],
  },
  {
    id: 'executive-pitch',
    name: 'Executive Pitch',
    description: 'Navy & amber boardroom pitch deck with agenda and two-column framing',
    category: 'business',
    accentHex: '2E4FA3',
    backgroundHex: 'FFFFFF',
    textHex: '1F2A44',
    majorFont: 'Segoe UI',
    minorFont: 'Segoe UI',
    slideCount: 3,
    colors: {
      dk1: '1F2A44',
      lt1: 'FFFFFF',
      dk2: '3B4C77',
      lt2: 'E8ECF6',
      accent1: '2E4FA3',
      accent2: 'E97132',
      accent3: '5B79C7',
      accent4: 'F2B705',
      accent5: '31A5A0',
      accent6: '7030A0',
      hlink: '2E4FA3',
      folHlink: '7030A0',
    },
    fonts: {
      majorLatin: 'Segoe UI',
      minorLatin: 'Segoe UI',
      majorEa: 'Microsoft YaHei',
      minorEa: 'Microsoft YaHei',
    },
    slides: [
      {
        layoutKey: 'titleSlide',
        title: 'Executive Pitch',
        subtitle: 'Quarterly Strategy & Growth Proposal',
        accentBar: true,
      },
      {
        layoutKey: 'titleContent',
        title: 'Executive Summary',
        bodyBullets: [
          'Market opportunity and customer momentum',
          'Core product differentiators and moat',
          'Key financial milestones and capital plan',
        ],
      },
      {
        layoutKey: 'twoContent',
        title: 'Strategic Priorities',
        bodyBullets: ['Expand enterprise adoption', 'Accelerate platform velocity'],
        rightColumnTitle: 'Expected Outcomes',
        rightBullets: ['2x recurring revenue growth', '98% net dollar retention'],
      },
    ],
  },
  {
    id: 'minimal-light',
    name: 'Minimal Light',
    description: 'Warm editorial light canvas with classic serif typography',
    category: 'minimal',
    accentHex: '8A6D3B',
    backgroundHex: 'FBF6EC',
    textHex: '3B3226',
    majorFont: 'Georgia',
    minorFont: 'Georgia',
    slideCount: 3,
    colors: {
      dk1: '3B3226',
      lt1: 'FBF6EC',
      dk2: '6E5F49',
      lt2: 'F0E7D5',
      accent1: '8A6D3B',
      accent2: 'C0A062',
      accent3: 'B65C33',
      accent4: '6E8B5E',
      accent5: '4E7CA1',
      accent6: '9E5D74',
      hlink: '8A6D3B',
      folHlink: '6E5F49',
    },
    fonts: {
      majorLatin: 'Georgia',
      minorLatin: 'Georgia',
      majorEa: 'Songti SC',
      minorEa: 'Songti SC',
    },
    slides: [
      {
        layoutKey: 'titleSlide',
        title: 'Minimal Presentation',
        subtitle: 'Clarity through restraint and typography',
        accentBar: true,
      },
      {
        layoutKey: 'sectionHeader',
        title: '01  Context & Vision',
        subtitle: 'Establishing the narrative arc',
      },
      {
        layoutKey: 'titleContent',
        title: 'Key Takeaways',
        bodyBullets: [
          'Lead with one clear thesis per slide',
          'Keep visual hierarchy calm and deliberate',
          'Support every claim with concrete evidence',
        ],
      },
    ],
  },
  {
    id: 'dark-tech',
    name: 'Dark Tech',
    description: 'Deep midnight canvas with electric cyan accents for technical talks',
    category: 'tech',
    accentHex: '4A9EDE',
    backgroundHex: '0F1C2E',
    textHex: 'EAF2FF',
    majorFont: 'Segoe UI',
    minorFont: 'Segoe UI',
    slideCount: 3,
    colors: {
      dk1: 'EAF2FF',
      lt1: '0F1C2E',
      dk2: 'BCD0EC',
      lt2: '1E3350',
      accent1: '4A9EDE',
      accent2: '63C7B2',
      accent3: 'F2C14E',
      accent4: 'E4718D',
      accent5: '9B8CDE',
      accent6: '7FB069',
      hlink: '6FB3EC',
      folHlink: '9B8CDE',
    },
    fonts: {
      majorLatin: 'Segoe UI',
      minorLatin: 'Segoe UI',
      majorEa: 'PingFang SC',
      minorEa: 'PingFang SC',
    },
    slides: [
      {
        layoutKey: 'titleSlide',
        title: 'System Architecture',
        subtitle: 'Next-Generation Platform Engineering',
        accentBar: true,
      },
      {
        layoutKey: 'titleContent',
        title: 'Core Capabilities',
        bodyBullets: [
          'Sub-millisecond edge routing and deterministic state sync',
          'Zero-downtime rolling upgrades across regions',
          'End-to-end observability with structured telemetry',
        ],
      },
      {
        layoutKey: 'twoContent',
        title: 'Architecture Comparison',
        bodyBullets: ['Current single-region pipeline', 'Batch sync every 15 minutes'],
        rightColumnTitle: 'Target State',
        rightBullets: ['Active-active multi-region mesh', 'Real-time streaming replication'],
      },
    ],
  },
  {
    id: 'project-review',
    name: 'Project Review',
    description: 'Forest green status review deck for milestones, risks, and next steps',
    category: 'project',
    accentHex: '217346',
    backgroundHex: 'FFFFFF',
    textHex: '1E2B20',
    majorFont: 'Candara',
    minorFont: 'Calibri',
    slideCount: 3,
    colors: {
      dk1: '1E2B20',
      lt1: 'FFFFFF',
      dk2: '375E43',
      lt2: 'E9F2EB',
      accent1: '217346',
      accent2: '4EA72E',
      accent3: '3E8E8B',
      accent4: 'FFC000',
      accent5: '70AD47',
      accent6: '92D050',
      hlink: '217346',
      folHlink: '375E43',
    },
    fonts: {
      majorLatin: 'Candara',
      minorLatin: 'Calibri',
      majorEa: 'Microsoft YaHei',
      minorEa: 'Microsoft YaHei',
    },
    slides: [
      {
        layoutKey: 'titleSlide',
        title: 'Project Review',
        subtitle: 'Milestone Status, Risks & Next Steps',
        accentBar: true,
      },
      {
        layoutKey: 'titleContent',
        title: 'Milestone Progress',
        bodyBullets: [
          'Phase 1 Discovery & Architecture — Completed',
          'Phase 2 Core Implementation — On Track (85%)',
          'Phase 3 Rollout & Verification — Scheduled',
        ],
      },
      {
        layoutKey: 'twoContent',
        title: 'Risks & Mitigations',
        bodyBullets: ['Dependency timeline compression', 'Cross-team integration scope'],
        rightColumnTitle: 'Action Plan',
        rightBullets: ['Weekly milestone checkpoints', 'Automated regression gates'],
      },
    ],
  },
]

export const BUILTIN_SLIDE_TEMPLATES: readonly BuiltinSlideTemplateInfo[] = TEMPLATE_SPECS.map(
  ({ colors: _c, fonts: _f, slides: _s, ...info }) => info,
)

export function listBuiltinSlideTemplates(): BuiltinSlideTemplateInfo[] {
  return BUILTIN_SLIDE_TEMPLATES.map((t) => ({ ...t }))
}

function makeParagraphs(
  lines: string[],
  opts: { fontFamily: string; fontSize: number; bold?: boolean; color: string; bullet?: boolean },
): Paragraph[] {
  return lines.map((text) => ({
    runs: [
      {
        text,
        fontFamily: opts.fontFamily,
        fontSize: opts.fontSize,
        bold: opts.bold,
        color: `#${opts.color}`,
      },
    ],
    ...(opts.bullet ? { bullet: { type: 'char' as const, char: '•' } } : {}),
  }))
}

function populateTemplateSlide(
  slide: Slide,
  def: TemplateSlideDef,
  spec: BuiltinTemplateSpec,
): void {
  if (def.accentBar) {
    addElement(slide, {
      kind: 'rect',
      offset: { x: 0, y: 0, cx: 12192000, cy: 228600 },
      fillColor: `#${spec.accentHex}`,
    })
  }

  if (def.layoutKey === 'titleSlide') {
    if (def.title) {
      addElement(slide, {
        kind: 'textbox',
        offset: { x: 914400, y: 2057400, cx: 10363200, cy: 1371600 },
        paragraphs: makeParagraphs([def.title], {
          fontFamily: spec.majorFont,
          fontSize: 44,
          bold: true,
          color: spec.textHex,
        }),
      })
    }
    if (def.subtitle) {
      addElement(slide, {
        kind: 'textbox',
        offset: { x: 914400, y: 3566160, cx: 10363200, cy: 914400 },
        paragraphs: makeParagraphs([def.subtitle], {
          fontFamily: spec.minorFont,
          fontSize: 22,
          color: spec.colors.dk2,
        }),
      })
    }
    return
  }

  if (def.layoutKey === 'sectionHeader') {
    addElement(slide, {
      kind: 'rect',
      offset: { x: 914400, y: 2743200, cx: 1200000, cy: 76200 },
      fillColor: `#${spec.accentHex}`,
    })
    if (def.title) {
      addElement(slide, {
        kind: 'textbox',
        offset: { x: 914400, y: 3017520, cx: 10363200, cy: 1143000 },
        paragraphs: makeParagraphs([def.title], {
          fontFamily: spec.majorFont,
          fontSize: 36,
          bold: true,
          color: spec.textHex,
        }),
      })
    }
    if (def.subtitle) {
      addElement(slide, {
        kind: 'textbox',
        offset: { x: 914400, y: 4206240, cx: 10363200, cy: 762000 },
        paragraphs: makeParagraphs([def.subtitle], {
          fontFamily: spec.minorFont,
          fontSize: 18,
          color: spec.colors.dk2,
        }),
      })
    }
    return
  }

  if (def.title) {
    addElement(slide, {
      kind: 'textbox',
      offset: { x: 838200, y: 457200, cx: 10515600, cy: 914400 },
      paragraphs: makeParagraphs([def.title], {
        fontFamily: spec.majorFont,
        fontSize: 32,
        bold: true,
        color: spec.textHex,
      }),
    })
  }

  if (def.layoutKey === 'twoContent') {
    if (def.bodyBullets?.length) {
      addElement(slide, {
        kind: 'textbox',
        offset: { x: 838200, y: 1752600, cx: 5029200, cy: 4267200 },
        paragraphs: makeParagraphs(def.bodyBullets, {
          fontFamily: spec.minorFont,
          fontSize: 20,
          color: spec.textHex,
          bullet: true,
        }),
      })
    }
    if (def.rightBullets?.length) {
      const rightLines = def.rightColumnTitle
        ? [def.rightColumnTitle, ...def.rightBullets]
        : def.rightBullets
      addElement(slide, {
        kind: 'textbox',
        offset: { x: 6248400, y: 1752600, cx: 5029200, cy: 4267200 },
        paragraphs: rightLines.map((line, idx) =>
          idx === 0 && def.rightColumnTitle
            ? {
                runs: [
                  {
                    text: line,
                    fontFamily: spec.majorFont,
                    fontSize: 22,
                    bold: true,
                    color: `#${spec.accentHex}`,
                  },
                ],
              }
            : {
                runs: [
                  {
                    text: line,
                    fontFamily: spec.minorFont,
                    fontSize: 20,
                    color: `#${spec.textHex}`,
                  },
                ],
                bullet: { type: 'char' as const, char: '•' },
              },
        ),
      })
    }
    return
  }

  if (def.bodyBullets?.length) {
    addElement(slide, {
      kind: 'textbox',
      offset: { x: 838200, y: 1752600, cx: 10515600, cy: 4267200 },
      paragraphs: makeParagraphs(def.bodyBullets, {
        fontFamily: spec.minorFont,
        fontSize: 22,
        color: spec.textHex,
        bullet: true,
      }),
    })
  }
}

/**
 * Generate a ready-to-open `.pptx` binary for one of the 5 built-in slide templates.
 * Throws if `templateId` is unknown.
 */
export async function createBuiltinTemplatePptx(
  templateId: BuiltinSlideTemplateId,
): Promise<Uint8Array> {
  const spec = TEMPLATE_SPECS.find((t) => t.id === templateId)
  if (!spec) {
    throw new Error(`Unknown built-in slide template: ${String(templateId)}`)
  }

  const opened = await openPptx(await createBlankPptx())
  applyCustomThemeColors(opened, spec.name, spec.colors)
  applyThemeFonts(opened, spec.name, spec.fonts)

  // Materialize all standard Office layouts in the template package
  const layoutPaths = new Map<string, string>()
  for (const key of [
    'titleSlide',
    'titleContent',
    'sectionHeader',
    'twoContent',
    'titleOnly',
    'blank',
  ] as const) {
    const p = ensureBuiltinLayout(opened.archive, opened.deck.size, key)
    if (p) layoutPaths.set(key, p)
  }

  if (spec.id === 'blank') {
    return savePptx(opened)
  }

  // Build starter slides using the materialized layouts, then remove the initial blank slide
  for (const slideDef of spec.slides) {
    const layoutPath = layoutPaths.get(slideDef.layoutKey) ?? layoutPaths.get('blank')
    if (!layoutPath) continue
    const lastIdx = opened.deck.slides.length - 1
    const slide = insertSlideWithLayout(opened, lastIdx, layoutPath)
    if (!slide) continue
    // Remove empty placeholder boxes since we populate explicit styled content boxes
    slide.elements = []
    slide.structureDirty = true
    if (spec.backgroundHex.toUpperCase() !== 'FFFFFF') {
      setSlideBackground(opened, slide, `#${spec.backgroundHex}`)
    }
    populateTemplateSlide(slide, slideDef, spec)
  }

  if (opened.deck.slides.length > spec.slides.length) {
    deleteSlide(opened, 0)
  }

  return savePptx(opened)
}
