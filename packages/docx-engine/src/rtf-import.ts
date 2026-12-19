import { buildBlankDocx } from './blank'
import { docxWithBody } from './unlink-fields'
import { escapeXmlAttr, escapeXmlText } from './xml-utils'

/**
 * Pure-TypeScript RTF -> DOCX converter.
 *
 * Parses RTF groups, character and paragraph formatting control words,
 * font/color tables, Unicode (\uN) and codepage hex (\'hh) escapes,
 * ignorable destinations (\*\...), and basic tables (\trowd...\row),
 * then emits a standards-compliant OOXML .docx buffer via docx-engine.
 */

export interface RtfRunFormat {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  font?: string
  sizeHalfPoints?: number
  color?: string
  shading?: string
  vertAlign?: 'superscript' | 'subscript'
}

export interface RtfRun {
  kind: 'text' | 'tab' | 'break' | 'pageBreak'
  text?: string
  format: RtfRunFormat
}

export type RtfAlign = 'left' | 'center' | 'right' | 'both'

export interface RtfParagraph {
  kind: 'paragraph'
  align?: RtfAlign
  indentLeft?: number
  indentRight?: number
  indentFirstLine?: number
  spaceBefore?: number
  spaceAfter?: number
  runs: RtfRun[]
}

export interface RtfTableCell {
  widthTwips?: number
  paragraphs: RtfParagraph[]
}

export interface RtfTableRow {
  cells: RtfTableCell[]
}

export interface RtfTable {
  kind: 'table'
  rows: RtfTableRow[]
}

export type RtfBlock = RtfParagraph | RtfTable

export interface ParsedRtfDocument {
  blocks: RtfBlock[]
  fonts: Map<number, string>
  colors: Array<string | null>
  codePage: number
}

type Destination = 'body' | 'fonttbl' | 'colortbl' | 'skip'

interface GroupState {
  bold: boolean
  italic: boolean
  underline: boolean
  strike: boolean
  fontIndex: number | null
  sizeHalfPoints: number | null
  colorIndex: number | null
  highlightIndex: number | null
  vertAlign: 'superscript' | 'subscript' | null
  uc: number
  destination: Destination
  /** active font entry index inside \fonttbl */
  fontTblEntryIndex: number | null
  fontTblBuffer: string
}

interface ParagraphState {
  align: RtfAlign | null
  indentLeft: number | null
  indentRight: number | null
  indentFirstLine: number | null
  spaceBefore: number | null
  spaceAfter: number | null
  inTable: boolean
}

const SKIP_DESTINATIONS = new Set([
  'info',
  'stylesheet',
  'listtable',
  'listoverridetable',
  'revtbl',
  'rsidtbl',
  'mmathPr',
  'header',
  'headerl',
  'headerr',
  'headerf',
  'footer',
  'footerl',
  'footerr',
  'footerf',
  'pict',
  'object',
  'objdata',
  'fldinst',
  'xe',
  'tc',
  'rxe',
  'bkmkstart',
  'bkmkend',
  'annotation',
  'atnid',
  'atnauthor',
  'latentstyles',
  'datastore',
  'themedata',
  'colorschememapping',
  'xmlnstbl',
  'pgdsctbl',
  'generator',
  'falt',
  'panose',
  'fontemb',
  'filetbl',
  'pnseclvl',
  'pndec',
  'pntxtb',
  'pntxta',
])

const CODEPAGE_LABELS: Record<number, string> = {
  437: 'ibm866',
  874: 'windows-874',
  932: 'shift_jis',
  936: 'gbk',
  949: 'euc-kr',
  950: 'big5',
  1250: 'windows-1250',
  1251: 'windows-1251',
  1252: 'windows-1252',
  1253: 'windows-1253',
  1254: 'windows-1254',
  1255: 'windows-1255',
  1256: 'windows-1256',
  1257: 'windows-1257',
  1258: 'windows-1258',
  65001: 'utf-8',
}

/** Fallback CP1252 mapping for 0x80..0x9F when TextDecoder cannot resolve a codepage. */
const CP1252_HIGH: Record<number, string> = {
  0x80: '\u20AC',
  0x82: '\u201A',
  0x83: '\u0192',
  0x84: '\u201E',
  0x85: '\u2026',
  0x86: '\u2020',
  0x87: '\u2021',
  0x88: '\u02C6',
  0x89: '\u2030',
  0x8a: '\u0160',
  0x8b: '\u2039',
  0x8c: '\u0152',
  0x8e: '\u017D',
  0x91: '\u2018',
  0x92: '\u2019',
  0x93: '\u201C',
  0x94: '\u201D',
  0x95: '\u2022',
  0x96: '\u2013',
  0x97: '\u2014',
  0x98: '\u02DC',
  0x99: '\u2122',
  0x9a: '\u0161',
  0x9b: '\u203A',
  0x9c: '\u0153',
  0x9e: '\u017E',
  0x9f: '\u0178',
}

function decodeHexBytes(bytes: number[], codePage: number): string {
  if (bytes.length === 0) return ''
  const label = CODEPAGE_LABELS[codePage] ?? 'windows-1252'
  try {
    return new TextDecoder(label, { fatal: false }).decode(new Uint8Array(bytes))
  } catch {
    return bytes
      .map((b) =>
        b >= 0x80 && b <= 0x9f
          ? (CP1252_HIGH[b] ?? String.fromCharCode(b))
          : String.fromCharCode(b),
      )
      .join('')
  }
}

function defaultGroupState(): GroupState {
  return {
    bold: false,
    italic: false,
    underline: false,
    strike: false,
    fontIndex: null,
    sizeHalfPoints: null,
    colorIndex: null,
    highlightIndex: null,
    vertAlign: null,
    uc: 1,
    destination: 'body',
    fontTblEntryIndex: null,
    fontTblBuffer: '',
  }
}

function cloneGroupState(state: GroupState): GroupState {
  return {
    ...state,
    fontTblEntryIndex: state.destination === 'fonttbl' ? null : state.fontTblEntryIndex,
    fontTblBuffer: '',
  }
}

function defaultParagraphState(): ParagraphState {
  return {
    align: null,
    indentLeft: null,
    indentRight: null,
    indentFirstLine: null,
    spaceBefore: null,
    spaceAfter: null,
    inTable: false,
  }
}

function resetCharFormatting(state: GroupState): void {
  state.bold = false
  state.italic = false
  state.underline = false
  state.strike = false
  state.fontIndex = null
  state.sizeHalfPoints = null
  state.colorIndex = null
  state.highlightIndex = null
  state.vertAlign = null
}

function formatKey(f: RtfRunFormat): string {
  return [
    f.bold ? '1' : '0',
    f.italic ? '1' : '0',
    f.underline ? '1' : '0',
    f.strike ? '1' : '0',
    f.font ?? '',
    f.sizeHalfPoints ?? '',
    f.color ?? '',
    f.shading ?? '',
    f.vertAlign ?? '',
  ].join('|')
}

function toHexByte(n: number): string {
  return Math.max(0, Math.min(255, Math.round(n)))
    .toString(16)
    .padStart(2, '0')
    .toUpperCase()
}

function decodeRawRtfInput(input: Uint8Array | string): string {
  if (typeof input === 'string') return input
  // RTF syntax itself is 7-bit ASCII; preserve raw byte values 1:1 via latin1.
  let out = ''
  const chunkSize = 0x8000
  for (let i = 0; i < input.length; i += chunkSize) {
    const slice = input.subarray(i, i + chunkSize)
    out += String.fromCharCode(...slice)
  }
  return out
}

/**
 * Parse an RTF document string or byte buffer into structured paragraphs and tables.
 */
export function parseRtf(input: Uint8Array | string): ParsedRtfDocument {
  const src = decodeRawRtfInput(input)
  const trimmedStart = src.trimStart()
  if (!trimmedStart.startsWith('{\\rtf')) {
    throw new Error('Invalid RTF header: expected {\\rtf')
  }

  const fonts = new Map<number, string>()
  const colors: Array<string | null> = []
  let codePage = 1252
  let defaultFontIndex: number | null = null

  const blocks: RtfBlock[] = []
  const stack: GroupState[] = []
  let state = defaultGroupState()
  let para = defaultParagraphState()
  let currentRuns: RtfRun[] = []
  let hasContentInCurrentPara = false

  // Table assembly state
  let currentRowCellRights: number[] = []
  let currentCellParas: RtfParagraph[] = []
  let currentRowCells: RtfTableCell[] = []
  let pendingTableRows: RtfTableRow[] = []

  // Color table assembly state
  let colorR: number | null = null
  let colorG: number | null = null
  let colorB: number | null = null

  // Unicode fallback skip counter and hex byte accumulator
  let skipAnsiCount = 0
  let pendingHexBytes: number[] = []

  const snapshotFormat = (): RtfRunFormat => {
    const fmt: RtfRunFormat = {}
    if (state.bold) fmt.bold = true
    if (state.italic) fmt.italic = true
    if (state.underline) fmt.underline = true
    if (state.strike) fmt.strike = true
    const fontIdx = state.fontIndex ?? defaultFontIndex
    if (fontIdx !== null) {
      const fontName = fonts.get(fontIdx)
      if (fontName) fmt.font = fontName
    }
    if (state.sizeHalfPoints !== null && state.sizeHalfPoints > 0) {
      fmt.sizeHalfPoints = state.sizeHalfPoints
    }
    if (state.colorIndex !== null && state.colorIndex >= 0 && state.colorIndex < colors.length) {
      const hex = colors[state.colorIndex]
      if (hex) fmt.color = hex
    }
    if (
      state.highlightIndex !== null &&
      state.highlightIndex >= 0 &&
      state.highlightIndex < colors.length
    ) {
      const bg = colors[state.highlightIndex]
      if (bg) fmt.shading = bg
    }
    if (state.vertAlign) fmt.vertAlign = state.vertAlign
    return fmt
  }

  const flushHexBytes = (): void => {
    if (pendingHexBytes.length === 0) return
    const decoded = decodeHexBytes(pendingHexBytes, codePage)
    pendingHexBytes = []
    if (decoded) emitText(decoded)
  }

  const emitText = (text: string): void => {
    if (!text) return
    if (state.destination === 'fonttbl') {
      state.fontTblBuffer += text
      if (text.includes(';')) {
        commitFontTableBuffer()
      }
      return
    }
    if (state.destination !== 'body') return
    hasContentInCurrentPara = true
    const fmt = snapshotFormat()
    const prev = currentRuns[currentRuns.length - 1]
    if (prev && prev.kind === 'text' && formatKey(prev.format) === formatKey(fmt)) {
      prev.text = (prev.text ?? '') + text
    } else {
      currentRuns.push({ kind: 'text', text, format: fmt })
    }
  }

  const emitSpecialRun = (kind: 'tab' | 'break' | 'pageBreak'): void => {
    flushHexBytes()
    if (state.destination !== 'body') return
    hasContentInCurrentPara = true
    currentRuns.push({ kind, format: snapshotFormat() })
  }

  const commitFontTableBuffer = (): void => {
    const raw = state.fontTblBuffer
    const semiIdx = raw.indexOf(';')
    if (semiIdx < 0) return
    const name = raw.slice(0, semiIdx).trim()
    state.fontTblBuffer = raw.slice(semiIdx + 1)
    if (state.fontTblEntryIndex !== null && name) {
      fonts.set(state.fontTblEntryIndex, name)
      state.fontTblEntryIndex = null
    }
  }

  const buildCurrentParagraph = (): RtfParagraph => {
    const p: RtfParagraph = {
      kind: 'paragraph',
      runs: currentRuns,
    }
    if (para.align) p.align = para.align
    if (para.indentLeft !== null) p.indentLeft = para.indentLeft
    if (para.indentRight !== null) p.indentRight = para.indentRight
    if (para.indentFirstLine !== null) p.indentFirstLine = para.indentFirstLine
    if (para.spaceBefore !== null) p.spaceBefore = para.spaceBefore
    if (para.spaceAfter !== null) p.spaceAfter = para.spaceAfter
    currentRuns = []
    hasContentInCurrentPara = false
    return p
  }

  const flushPendingTable = (): void => {
    if (pendingTableRows.length === 0) return
    blocks.push({ kind: 'table', rows: pendingTableRows })
    pendingTableRows = []
  }

  const finishParagraph = (): void => {
    flushHexBytes()
    if (state.destination !== 'body') return
    const p = buildCurrentParagraph()
    if (para.inTable) {
      currentCellParas.push(p)
    } else {
      flushPendingTable()
      blocks.push(p)
    }
  }

  const finishCell = (): void => {
    flushHexBytes()
    if (state.destination !== 'body') return
    if (hasContentInCurrentPara || currentCellParas.length === 0) {
      currentCellParas.push(buildCurrentParagraph())
    }
    const cellIdx = currentRowCells.length
    let widthTwips: number | undefined
    if (cellIdx < currentRowCellRights.length) {
      const right = currentRowCellRights[cellIdx]!
      const prevRight = cellIdx > 0 ? currentRowCellRights[cellIdx - 1]! : 0
      const delta = right - prevRight
      if (delta > 0) widthTwips = delta
    }
    currentRowCells.push({
      widthTwips,
      paragraphs: currentCellParas,
    })
    currentCellParas = []
    currentRuns = []
    hasContentInCurrentPara = false
  }

  const finishRow = (): void => {
    flushHexBytes()
    if (state.destination !== 'body') return
    if (currentCellParas.length > 0 || hasContentInCurrentPara) {
      finishCell()
    }
    if (currentRowCells.length > 0) {
      pendingTableRows.push({ cells: currentRowCells })
      currentRowCells = []
    }
    currentCellParas = []
    currentRuns = []
    hasContentInCurrentPara = false
  }

  const len = src.length
  let i = 0
  let pendingIgnorable = false

  while (i < len) {
    const ch = src[i]!

    if (ch === '{') {
      flushHexBytes()
      stack.push(state)
      state = cloneGroupState(state)
      pendingIgnorable = false
      i++
      continue
    }

    if (ch === '}') {
      flushHexBytes()
      if (state.destination === 'fonttbl' && state.fontTblEntryIndex !== null) {
        const cleaned = state.fontTblBuffer.replace(/;.*$/, '').trim()
        if (cleaned) fonts.set(state.fontTblEntryIndex, cleaned)
      }
      state = stack.pop() ?? defaultGroupState()
      pendingIgnorable = false
      i++
      continue
    }

    if (ch === '\r' || ch === '\n') {
      i++
      continue
    }

    if (ch === '\\') {
      i++
      if (i >= len) break
      const next = src[i]!

      // Ignorable destination marker: \*
      if (next === '*') {
        flushHexBytes()
        pendingIgnorable = true
        state.destination = 'skip'
        i++
        continue
      }

      // Escaped hex byte: \'hh
      if (next === "'") {
        i++
        const hex = src.slice(i, i + 2)
        if (/^[0-9a-fA-F]{2}$/.test(hex)) {
          i += 2
          if (skipAnsiCount > 0) {
            skipAnsiCount--
          } else if (state.destination === 'body' || state.destination === 'fonttbl') {
            pendingHexBytes.push(parseInt(hex, 16))
          }
        }
        continue
      }

      // Control symbols (non-alphabetic single character after backslash)
      if (!/[a-zA-Z]/.test(next)) {
        flushHexBytes()
        i++
        if (next === '\\' || next === '{' || next === '}') {
          if (skipAnsiCount > 0) skipAnsiCount--
          else emitText(next)
        } else if (next === '~') {
          emitText('\u00A0')
        } else if (next === '_') {
          emitText('\u2011')
        } else if (next === '-') {
          emitText('\u00AD')
        } else if (next === '\r' || next === '\n') {
          // Escaped newline in RTF is equivalent to \par
          finishParagraph()
        }
        continue
      }

      // Alphabetic control word + optional signed numeric parameter
      const wordStart = i
      while (i < len && /[a-zA-Z]/.test(src[i]!)) i++
      const word = src.slice(wordStart, i)

      let param: number | null = null
      if (i < len && (src[i] === '-' || /[0-9]/.test(src[i]!))) {
        const numStart = i
        if (src[i] === '-') i++
        while (i < len && /[0-9]/.test(src[i]!)) i++
        const parsed = parseInt(src.slice(numStart, i), 10)
        if (Number.isFinite(parsed)) param = parsed
      }

      // Single optional space delimiter after control word is consumed
      if (i < len && src[i] === ' ') i++

      // Flush pending hex bytes before non-hex control words (except \u which flushes itself)
      flushHexBytes()

      // Handle destination switches first
      if (word === 'fonttbl') {
        if (!pendingIgnorable && state.destination !== 'skip') {
          state.destination = 'fonttbl'
        }
        pendingIgnorable = false
        continue
      }
      if (word === 'colortbl') {
        if (!pendingIgnorable && state.destination !== 'skip') {
          state.destination = 'colortbl'
          colorR = null
          colorG = null
          colorB = null
        }
        pendingIgnorable = false
        continue
      }
      if (SKIP_DESTINATIONS.has(word)) {
        state.destination = 'skip'
        pendingIgnorable = false
        continue
      }
      if (pendingIgnorable) {
        // Any unknown \*\<dest> remains skipped for the rest of this group
        pendingIgnorable = false
        state.destination = 'skip'
        continue
      }

      if (state.destination === 'skip') continue

      // Color table commands
      if (state.destination === 'colortbl') {
        if (word === 'red') colorR = param ?? 0
        else if (word === 'green') colorG = param ?? 0
        else if (word === 'blue') colorB = param ?? 0
        continue
      }

      // Font table commands
      if (state.destination === 'fonttbl') {
        if (word === 'f' && param !== null) {
          state.fontTblEntryIndex = param
          state.fontTblBuffer = ''
        }
        continue
      }

      // Document header / encoding commands
      if (word === 'ansicpg' && param !== null) {
        codePage = param
        continue
      }
      if (word === 'deff' && param !== null) {
        defaultFontIndex = param
        continue
      }
      if (word === 'uc' && param !== null) {
        state.uc = Math.max(0, param)
        continue
      }

      // Unicode escape: \uN
      if (word === 'u' && param !== null) {
        const codeUnit = param < 0 ? param + 65536 : param
        emitText(String.fromCharCode(codeUnit))
        skipAnsiCount = state.uc
        continue
      }

      // Special character control words
      if (word === 'tab') {
        emitSpecialRun('tab')
        continue
      }
      if (word === 'line') {
        emitSpecialRun('break')
        continue
      }
      if (word === 'page') {
        emitSpecialRun('pageBreak')
        continue
      }
      if (word === 'emdash') {
        emitText('\u2014')
        continue
      }
      if (word === 'endash') {
        emitText('\u2013')
        continue
      }
      if (word === 'lquote') {
        emitText('\u2018')
        continue
      }
      if (word === 'rquote') {
        emitText('\u2019')
        continue
      }
      if (word === 'ldblquote') {
        emitText('\u201C')
        continue
      }
      if (word === 'rdblquote') {
        emitText('\u201D')
        continue
      }
      if (word === 'bullet') {
        emitText('\u2022')
        continue
      }

      // Paragraph and table structure control words
      if (word === 'pard') {
        para = defaultParagraphState()
        continue
      }
      if (word === 'par') {
        finishParagraph()
        continue
      }
      if (word === 'ql') {
        para.align = 'left'
        continue
      }
      if (word === 'qc') {
        para.align = 'center'
        continue
      }
      if (word === 'qr') {
        para.align = 'right'
        continue
      }
      if (word === 'qj') {
        para.align = 'both'
        continue
      }
      if (word === 'li' && param !== null) {
        para.indentLeft = Math.max(0, param)
        continue
      }
      if (word === 'ri' && param !== null) {
        para.indentRight = Math.max(0, param)
        continue
      }
      if (word === 'fi' && param !== null) {
        para.indentFirstLine = param
        continue
      }
      if (word === 'sb' && param !== null) {
        para.spaceBefore = Math.max(0, param)
        continue
      }
      if (word === 'sa' && param !== null) {
        para.spaceAfter = Math.max(0, param)
        continue
      }
      if (word === 'trowd') {
        currentRowCellRights = []
        continue
      }
      if (word === 'cellx' && param !== null) {
        currentRowCellRights.push(param)
        continue
      }
      if (word === 'intbl') {
        para.inTable = true
        continue
      }
      if (word === 'cell') {
        finishCell()
        continue
      }
      if (word === 'row') {
        finishRow()
        continue
      }

      // Character formatting control words
      if (word === 'plain') {
        resetCharFormatting(state)
        continue
      }
      if (word === 'b') {
        state.bold = param !== 0
        continue
      }
      if (word === 'i') {
        state.italic = param !== 0
        continue
      }
      if (word === 'ul' || word === 'uld' || word === 'uldb' || word === 'ulw') {
        state.underline = param !== 0
        continue
      }
      if (word === 'ulnone') {
        state.underline = false
        continue
      }
      if (word === 'strike' || word === 'striked') {
        state.strike = param !== 0
        continue
      }
      if (word === 'super') {
        state.vertAlign = 'superscript'
        continue
      }
      if (word === 'sub') {
        state.vertAlign = 'subscript'
        continue
      }
      if (word === 'nosupersub') {
        state.vertAlign = null
        continue
      }
      if (word === 'fs' && param !== null) {
        state.sizeHalfPoints = param
        continue
      }
      if (word === 'f' && param !== null) {
        state.fontIndex = param
        continue
      }
      if (word === 'cf' && param !== null) {
        state.colorIndex = param
        continue
      }
      if ((word === 'cb' || word === 'chcbpat' || word === 'highlight') && param !== null) {
        state.highlightIndex = param
        continue
      }

      continue
    }

    // Plain character
    flushHexBytes()
    i++

    if (state.destination === 'skip') continue

    if (state.destination === 'colortbl') {
      if (ch === ';') {
        if (colorR === null && colorG === null && colorB === null) {
          colors.push(null)
        } else {
          colors.push(`${toHexByte(colorR ?? 0)}${toHexByte(colorG ?? 0)}${toHexByte(colorB ?? 0)}`)
        }
        colorR = null
        colorG = null
        colorB = null
      }
      continue
    }

    if (skipAnsiCount > 0) {
      skipAnsiCount--
      continue
    }

    emitText(ch)
  }

  flushHexBytes()
  if (currentRowCells.length > 0 || currentCellParas.length > 0) {
    finishRow()
  }
  flushPendingTable()
  if (hasContentInCurrentPara) {
    blocks.push(buildCurrentParagraph())
  }

  if (blocks.length === 0) {
    blocks.push({ kind: 'paragraph', runs: [] })
  }

  return { blocks, fonts, colors, codePage }
}

function buildRunPrXml(fmt: RtfRunFormat): string {
  const parts: string[] = []
  if (fmt.font) {
    const f = escapeXmlAttr(fmt.font)
    parts.push(`<w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:eastAsia="${f}" w:cs="${f}"/>`)
  }
  if (fmt.bold) parts.push('<w:b/><w:bCs/>')
  if (fmt.italic) parts.push('<w:i/><w:iCs/>')
  if (fmt.strike) parts.push('<w:strike/>')
  if (fmt.color) parts.push(`<w:color w:val="${escapeXmlAttr(fmt.color)}"/>`)
  if (fmt.sizeHalfPoints !== undefined) {
    const sz = Math.max(2, Math.round(fmt.sizeHalfPoints))
    parts.push(`<w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/>`)
  }
  if (fmt.underline) parts.push('<w:u w:val="single"/>')
  if (fmt.shading) {
    parts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${escapeXmlAttr(fmt.shading)}"/>`)
  }
  if (fmt.vertAlign) parts.push(`<w:vertAlign w:val="${fmt.vertAlign}"/>`)
  return parts.length > 0 ? `<w:rPr>${parts.join('')}</w:rPr>` : ''
}

function buildRunXml(run: RtfRun): string {
  const rPr = buildRunPrXml(run.format)
  if (run.kind === 'tab') return `<w:r>${rPr}<w:tab/></w:r>`
  if (run.kind === 'break') return `<w:r>${rPr}<w:br/></w:r>`
  if (run.kind === 'pageBreak') return `<w:r>${rPr}<w:br w:type="page"/></w:r>`
  const text = run.text ?? ''
  if (!text) return ''
  const preserve = /^\s|\s$|\s{2}/.test(text) ? ' xml:space="preserve"' : ''
  return `<w:r>${rPr}<w:t${preserve}>${escapeXmlText(text)}</w:t></w:r>`
}

function buildParagraphXml(p: RtfParagraph): string {
  const pPrParts: string[] = []
  if (p.spaceBefore !== undefined || p.spaceAfter !== undefined) {
    const attrs: string[] = []
    if (p.spaceBefore !== undefined) attrs.push(`w:before="${Math.round(p.spaceBefore)}"`)
    if (p.spaceAfter !== undefined) attrs.push(`w:after="${Math.round(p.spaceAfter)}"`)
    pPrParts.push(`<w:spacing ${attrs.join(' ')}/>`)
  }
  if (
    p.indentLeft !== undefined ||
    p.indentRight !== undefined ||
    p.indentFirstLine !== undefined
  ) {
    const attrs: string[] = []
    if (p.indentLeft !== undefined) attrs.push(`w:left="${Math.round(p.indentLeft)}"`)
    if (p.indentRight !== undefined) attrs.push(`w:right="${Math.round(p.indentRight)}"`)
    if (p.indentFirstLine !== undefined) {
      if (p.indentFirstLine < 0) {
        attrs.push(`w:hanging="${Math.round(-p.indentFirstLine)}"`)
      } else {
        attrs.push(`w:firstLine="${Math.round(p.indentFirstLine)}"`)
      }
    }
    pPrParts.push(`<w:ind ${attrs.join(' ')}/>`)
  }
  if (p.align) {
    pPrParts.push(`<w:jc w:val="${p.align}"/>`)
  }
  const pPr = pPrParts.length > 0 ? `<w:pPr>${pPrParts.join('')}</w:pPr>` : ''
  const runsXml = p.runs.map(buildRunXml).join('')
  return `<w:p>${pPr}${runsXml}</w:p>`
}

function buildTableXml(table: RtfTable): string {
  const maxCols = table.rows.reduce((max, row) => Math.max(max, row.cells.length), 0)
  if (maxCols === 0) return ''

  // Compute grid column widths from the first row that declares them, falling back to equal columns
  const defaultColW = Math.max(1200, Math.floor(9026 / maxCols))
  const colWidths: number[] = Array.from({ length: maxCols }, (_, colIdx) => {
    for (const row of table.rows) {
      const w = row.cells[colIdx]?.widthTwips
      if (w && w > 0) return Math.round(w)
    }
    return defaultColW
  })

  const tblPr =
    '<w:tblPr>' +
    '<w:tblStyle w:val="TableNormal"/>' +
    '<w:tblW w:w="0" w:type="auto"/>' +
    '<w:tblBorders>' +
    '<w:top w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>' +
    '<w:left w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>' +
    '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>' +
    '<w:right w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>' +
    '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>' +
    '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>' +
    '</w:tblBorders>' +
    '</w:tblPr>'

  const tblGrid = `<w:tblGrid>${colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>`

  const rowsXml = table.rows
    .map((row) => {
      const cellsXml = row.cells
        .map((cell, idx) => {
          const w = cell.widthTwips ? Math.round(cell.widthTwips) : (colWidths[idx] ?? defaultColW)
          const tcPr = `<w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>`
          const cellParas =
            cell.paragraphs.length > 0 ? cell.paragraphs.map(buildParagraphXml).join('') : '<w:p/>'
          return `<w:tc>${tcPr}${cellParas}</w:tc>`
        })
        .join('')
      return `<w:tr>${cellsXml}</w:tr>`
    })
    .join('')

  return `<w:tbl>${tblPr}${tblGrid}${rowsXml}</w:tbl>`
}

/**
 * Convert raw RTF bytes (or string) into a valid OOXML `.docx` byte buffer.
 */
export async function rtfToDocxBuffer(rtfBytes: Uint8Array | string): Promise<Uint8Array> {
  const parsed = parseRtf(rtfBytes)
  const bodyXml = parsed.blocks
    .map((block) => (block.kind === 'table' ? buildTableXml(block) : buildParagraphXml(block)))
    .join('')
  const blank = await buildBlankDocx({ wordDefaults: true })
  const out = await docxWithBody(blank, bodyXml || '<w:p/>')
  if (!out) throw new Error('Failed to assemble DOCX package from RTF')
  return out
}
