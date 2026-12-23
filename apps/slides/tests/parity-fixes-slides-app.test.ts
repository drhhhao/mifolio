// @vitest-environment jsdom
/**
 * Regression tests for Office <-> Mifolio Slides parity fixes (apps/slides).
 */
import { describe, expect, it } from 'vitest'
import {
  createBlankPptx,
  editMasterTextStyle,
  listMasterParts,
  materializeSlide,
  openPptx,
} from '@mifolio/pptx-engine'
import { buildRenderSlide, type ShapeRenderNode } from '@mifolio/pptx-render'
import { extractParagraphs, insertSoftBreak } from '../src/renderer/TextEditOverlay'
import { computeBrushApply, extractBrushFormat } from '../src/renderer/format-brush'
import { displayFontFamily } from '../src/renderer/konva-adapter'
import { animDefaultDur } from '../src/renderer/animation-actions'

describe('Slides parity fixes (apps/slides)', () => {
  it('E-H5: Shift+Enter soft break stays in place between runs instead of moving to paragraph end', () => {
    const root = document.createElement('div')
    const p = document.createElement('div')
    const before = document.createTextNode('Ab')
    p.appendChild(before)
    root.appendChild(p)

    const range = document.createRange()
    range.setStart(before, 2)
    range.collapse(true)
    insertSoftBreak(root, range)
    // Simulate typing "cd" at the caret left after insertSoftBreak
    const after = document.createTextNode('cd')
    range.insertNode(after)

    const paras = extractParagraphs(root, 1)
    expect(paras).toHaveLength(1)
    const text = paras[0]!.runs.map((r) => r.text).join('')
    expect(text).toBe('Ab\ncd')
  })

  it('E-L3: format painter copies No Outline (stroke: null) onto a bordered target', () => {
    const borderless = {
      type: 'text',
      sourceId: 't1',
      fill: { kind: 'none' },
    } as unknown as ShapeRenderNode
    const bordered = {
      type: 'shape',
      sourceId: 's1',
      fill: { kind: 'solid', color: '#156082' },
      stroke: { color: '#000000', widthPt: 1.5, widthPx: 2 },
    } as unknown as ShapeRenderNode

    const fmt = extractBrushFormat(borderless)!
    expect(fmt.stroke).toBeNull()
    const plan = computeBrushApply(fmt, bordered)
    expect(plan.stroke).toBeNull()
  })

  it('D-M9: DengXian and DengXian Light map to DengXian display stacks instead of bare fallback', () => {
    expect(displayFontFamily('等线')).toMatch(/^DengXian,/)
    expect(displayFontFamily('等线 Light')).toMatch(/^'等线 Light', 'DengXian Light', DengXian,/)
    expect(displayFontFamily('DengXian Light')).toMatch(/^'DengXian Light', '等线 Light', DengXian,/)
  })

  it('D-M10: editMasterTextStyle followed by materializeSlide updates slide title render immediately', async () => {
    const opened = await openPptx(await createBlankPptx({ lang: 'en-US', firstSlide: 'title' }))
    const slide = opened.deck.slides[0]!
    const title = slide.elements[0]! as { text?: { paragraphs: Array<{ runs: Array<{ text: string }> }> }; dirty?: boolean }
    title.text!.paragraphs = [{ runs: [{ text: 'Hello' }] }]
    title.dirty = true
    materializeSlide(opened, 0)

    const masterPath = listMasterParts(opened.archive)[0]!.partPath
    expect(
      editMasterTextStyle(opened, masterPath, 'titleStyle', 1, {
        fontFamily: 'Arial',
        color: '#FF0000',
      }),
    ).toBe(true)
    opened.deck.slides.forEach((_, i) => materializeSlide(opened, i))

    const rendered = buildRenderSlide(opened.deck.slides[0]!, opened.deck.size, { fitWidthPx: 960 })
    const titleNode = rendered.nodes.find(
      (n): n is ShapeRenderNode => (n.type === 'shape' || n.type === 'text') && n.placeholder === 'ctrTitle',
    )!
    const run = titleNode.text!.lines[0]!.runs[0]!
    expect(run.fontFamily).toBe('Arial')
    expect(run.color).toBe('#FF0000')
  })

  it('D-L9: pulse default duration is 500ms', () => {
    expect(animDefaultDur('pulse')).toBe(500)
  })
})
