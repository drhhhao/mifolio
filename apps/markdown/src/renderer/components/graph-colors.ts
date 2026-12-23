/**
 * Canvas-drawn color table for the link graph, keyed by the active UI theme.
 * Palette hues are chosen so they never collide with the red (outbound),
 * blue (inbound), and purple (mutual) link direction strokes.
 */
export interface GraphPalette {
  readonly bg: string
  readonly text: string
  readonly text2: string
  readonly text3: string
  readonly ring: string
  readonly edge: string
  readonly stroke: string
  readonly pill: string
  readonly pillSolid: string
  readonly pillActive: string
  readonly pillLine: string
  readonly pillShadow: string
  readonly pillHighlight: string
  readonly pal: readonly string[]
  /** index 0 unused; 1 = outbound, 2 = inbound, 3 = mutual */
  readonly arw: readonly [string, string, string, string]
}

export const GRAPH_COLORS: Readonly<{ light: GraphPalette; dark: GraphPalette }> = {
  light: {
    bg: '#faf8f3',
    text: '#171513',
    text2: '#57534c',
    text3: '#847f76',
    ring: '#171513',
    edge: '#8c857a',
    stroke: '#ffffff',
    pill: 'rgba(255,255,255,0.96)',
    pillSolid: '#ffffff',
    pillActive: '#ffffff',
    pillLine: 'rgba(42,34,24,0.165)',
    pillShadow: 'rgba(42,34,24,0.12)',
    pillHighlight: 'rgba(255,255,255,0.94)',
    pal: ['#22988a', '#e0832a', '#5c9c37', '#cc5f95', '#c39b19', '#6f7ca3'],
    arw: ['', '#d6494a', '#3d73d6', '#8b5cc7'],
  },
  dark: {
    bg: '#101216',
    text: '#f4f5f6',
    text2: '#a1a7b4',
    text3: '#727a8a',
    ring: '#f4f5f6',
    edge: '#8a93a6',
    stroke: '#101216',
    pill: 'rgba(28,32,40,0.95)',
    pillSolid: '#1b1e25',
    pillActive: '#242a36',
    pillLine: 'rgba(255,255,255,0.19)',
    pillShadow: 'rgba(0,0,0,0.52)',
    pillHighlight: 'rgba(255,255,255,0.12)',
    pal: ['#3cc0ae', '#f29a48', '#7cc152', '#e483b3', '#d9b43c', '#8f9bc2'],
    arw: ['', '#f07171', '#6c9df3', '#b48ceb'],
  },
}

export const LUT_LEVELS = 64

function parseHexRgb(hex: string): [number, number, number] {
  return [
    parseInt(hex.slice(1, 3), 16),
    parseInt(hex.slice(3, 5), 16),
    parseInt(hex.slice(5, 7), 16),
  ]
}

export function rgbaFromHex(hex: string, alpha: number): string {
  const [r, g, b] = parseHexRgb(hex)
  return `rgba(${r},${g},${b},${alpha})`
}

export interface CompiledGraphTheme {
  readonly dark: boolean
  readonly palette: GraphPalette
  /** pre-mixed rgb() strings: index = colorSlot * LUT_LEVELS + level */
  readonly lut: readonly string[]
  /** group heading ink per palette slot */
  readonly groupText: readonly string[]
}

/** Precompute the 64-level background-to-hue lookup table once per theme switch. */
export function compileGraphTheme(dark: boolean): CompiledGraphTheme {
  const palette = dark ? GRAPH_COLORS.dark : GRAPH_COLORS.light
  const bg = parseHexRgb(palette.bg)
  const text = parseHexRgb(palette.text)
  const lut: string[] = []
  const groupText: string[] = []
  const textMix = dark ? 0 : 0.18

  for (const hue of palette.pal) {
    const c = parseHexRgb(hue)
    for (let level = 0; level < LUT_LEVELS; level++) {
      const t = level / (LUT_LEVELS - 1)
      const r = Math.round(bg[0] + (c[0] - bg[0]) * t)
      const g = Math.round(bg[1] + (c[1] - bg[1]) * t)
      const b = Math.round(bg[2] + (c[2] - bg[2]) * t)
      lut.push(`rgb(${r},${g},${b})`)
    }
    const gr = Math.round(c[0] + (text[0] - c[0]) * textMix)
    const gg = Math.round(c[1] + (text[1] - c[1]) * textMix)
    const gb = Math.round(c[2] + (text[2] - c[2]) * textMix)
    groupText.push(`rgb(${gr},${gg},${gb})`)
  }

  return { dark, palette, lut, groupText }
}

export function fillFromTheme(theme: CompiledGraphTheme, commIndex: number, depth: number): string {
  const slot = commIndex % theme.palette.pal.length
  const level = Math.max(0, Math.min(LUT_LEVELS - 1, Math.round(depth * (LUT_LEVELS - 1))))
  return theme.lut[slot * LUT_LEVELS + level]!
}

/** Detect whether the document is currently rendering in dark mode. */
export function isDocumentDark(): boolean {
  const attr = document.documentElement.getAttribute('data-theme')
  if (attr === 'dark') return true
  if (attr === 'light') return false
  return (
    typeof window.matchMedia === 'function' &&
    window.matchMedia('(prefers-color-scheme: dark)').matches
  )
}
