import { describe, expect, it } from 'vitest'

import {
  applyBorderPreset,
  buildExtendedFormatCommands,
  clampRotationAngle,
  createExtendedFormatDraft,
  CUSTOM_NUMFMT_TEMPLATES,
  decodeRotationAngle,
  FILL_PATTERN_STYLES,
  SPECIAL_NUMFMT_PATTERNS,
  toggleBorderEdge,
} from '../src/renderer/FormatCellsDialog'
import type { SelectionFormat } from '../src/renderer/selection-format'

const BASE_SELECTION: SelectionFormat = {
  fontFamily: 'Calibri',
  fontSize: 11,
  bold: false,
  italic: false,
  underline: false,
  doubleUnderline: false,
  strike: false,
  vertAlign: null,
  wrap: false,
  horizontalAlignment: 'left',
  verticalAlignment: 'bottom',
  textRotation: null,
  indent: 0,
  fontColor: '#000000',
  fillColor: null,
  numberFormat: 'General',
  link: null,
}

describe('FormatCellsDialog upgraded models & command builders', () => {
  it('provides Special format patterns and curated Custom format templates', () => {
    expect(SPECIAL_NUMFMT_PATTERNS.map((p) => p.id)).toEqual(['zip', 'zip4', 'phone', 'ssn'])
    expect(CUSTOM_NUMFMT_TEMPLATES).toContain('#,##0.00')
    expect(CUSTOM_NUMFMT_TEMPLATES).toContain('yyyy-mm-dd')
    expect(CUSTOM_NUMFMT_TEMPLATES).toContain('#,##0;(#,##0);"-"')
    expect(FILL_PATTERN_STYLES.length).toBeGreaterThanOrEqual(10)
  })

  it('decodes and clamps arbitrary rotation angles (-90..+90 and vertical)', () => {
    expect(decodeRotationAngle(30)).toBe('30')
    expect(decodeRotationAngle(120)).toBe('-30')
    expect(decodeRotationAngle(255)).toBe('vertical')
    expect(clampRotationAngle(120)).toBe(90)
    expect(clampRotationAngle(-150)).toBe(-90)
    expect(clampRotationAngle(27.4)).toBe(27)
  })

  it('toggles independent per-edge borders including diagonals and presets', () => {
    let edges = toggleBorderEdge({}, 'top', 'thick', '#1f5aa8')
    edges = toggleBorderEdge(edges, 'bottom', 'double', '#c00000')
    edges = toggleBorderEdge(edges, 'diagonalUp', 'dashed', '#333333')
    edges = toggleBorderEdge(edges, 'diagonalDown', 'dotted', '#008000')

    expect(edges.top).toEqual({ style: 'thick', color: '#1f5aa8' })
    expect(edges.bottom).toEqual({ style: 'double', color: '#c00000' })
    expect(edges.diagonalUp).toEqual({ style: 'dashed', color: '#333333' })
    expect(edges.diagonalDown).toEqual({ style: 'dotted', color: '#008000' })

    // Re-clicking same edge with same style & color toggles it off
    edges = toggleBorderEdge(edges, 'top', 'thick', '#1f5aa8')
    expect(edges.top).toBeUndefined()

    // Re-clicking with different style updates it instead of toggling off
    edges = toggleBorderEdge(edges, 'bottom', 'thin', '#000000')
    expect(edges.bottom).toEqual({ style: 'thin', color: '#000000' })

    // Presets
    const outlined = applyBorderPreset({}, 'outline', 'medium', '#222222')
    expect(Object.keys(outlined).sort()).toEqual(['bottom', 'left', 'right', 'top'])
    const withInside = applyBorderPreset(outlined, 'inside', 'hair', '#888888')
    expect(withInside.insideH).toEqual({ style: 'hair', color: '#888888' })
    expect(withInside.insideV).toEqual({ style: 'hair', color: '#888888' })
    expect(applyBorderPreset(withInside, 'none', 'thin', '#000000')).toEqual({})
  })

  it('emits commands for Center Across Selection, Shrink to fit, Merge, Text direction, arbitrary angles, accounting underline, super/subscript, per-edge borders, and fills', () => {
    const initial = createExtendedFormatDraft(BASE_SELECTION)
    expect(buildExtendedFormatCommands(initial, initial)).toEqual([])

    const edited = {
      ...initial,
      base: {
        ...initial.base,
        hAlign: 'centerContinuous',
        rotation: '37',
        fill: '#eaf7ef',
      },
      shrinkToFit: 'on' as const,
      mergeCells: 'on' as const,
      textDirection: 'rtl' as const,
      underlineStyle: 'doubleAccounting' as const,
      superscript: true,
      bordersTouched: true,
      borderEdges: {
        top: { style: 'thick', color: '#112233' },
        diagonalDown: { style: 'dashed', color: '#445566' },
      },
      fillMode: 'solid' as const,
      patternStyle: 'darkUp',
      patternColor: '#107c41',
    }

    const commands = buildExtendedFormatCommands(initial, edited)
    expect(commands).toContain('align:centerContinuous')
    expect(commands).toContain('rotate:37')
    expect(commands).toContain('shrink:on')
    expect(commands).toContain('merge:on')
    expect(commands).toContain('text-dir:rtl')
    expect(commands).toContain('underline:doubleAccounting')
    expect(commands).toContain('superscript:on')
    expect(commands).toContain('border:top:#112233:thick')
    expect(commands).toContain('border:diagonalDown:#445566:dashed')
    expect(commands).toContain('fill:#eaf7ef')
    expect(commands).toContain('fill-pattern:darkUp:#107c41')

    // Gradient mode emits fill-gradient command
    const gradientEdited = {
      ...initial,
      fillMode: 'gradient' as const,
      gradientDirection: 'diagonalUp' as const,
      gradientColor1: '#ffffff',
      gradientColor2: '#4fa16b',
      gradientTouched: true,
    }
    expect(buildExtendedFormatCommands(initial, gradientEdited)).toContain(
      'fill-gradient:diagonalUp:#ffffff:#4fa16b',
    )
  })
})
