/**
 * External clipboard table parser: detects HTML <table> markup (Excel, GenOffice Sheets,
 * Word, browsers) and multi-row/multi-column TSV text and converts them into a normalized
 * table grid ready to insert as a native PPTX table.
 */

export const MAX_PASTE_TABLE_ROWS = 50
export const MAX_PASTE_TABLE_COLS = 25

export interface ParsedTableCell {
  text: string
  bold?: boolean
  fillColor?: string
  header?: boolean
}

export interface ParsedTableGrid {
  rows: ParsedTableCell[][]
  rowCount: number
  colCount: number
  hasHeaderRow: boolean
  source: 'html' | 'tsv'
}

/** Normalize a CSS/HTML color string (hex or rgb/rgba) into #RRGGBB; transparent/white returns undefined. */
function parseCellColor(raw: string | null | undefined): string | undefined {
  if (!raw) return undefined
  const s = raw.trim().toLowerCase()
  if (!s || s === 'transparent' || s === 'none' || s === 'inherit' || s === 'initial') {
    return undefined
  }
  const hex6 = /^#?([0-9a-f]{6})$/.exec(s)
  if (hex6) return `#${hex6[1]!.toUpperCase()}`
  const hex3 = /^#?([0-9a-f])([0-9a-f])([0-9a-f])$/.exec(s)
  if (hex3) {
    return `#${hex3[1]}${hex3[1]}${hex3[2]}${hex3[2]}${hex3[3]}${hex3[3]}`.toUpperCase()
  }
  const rgb = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)(?:\s*,\s*([0-9.]+))?\s*\)$/.exec(s)
  if (rgb) {
    const a = rgb[4] !== undefined ? parseFloat(rgb[4]) : 1
    if (a <= 0.01) return undefined
    const h = (n: number) => Math.max(0, Math.min(255, n)).toString(16).padStart(2, '0')
    return `#${h(parseInt(rgb[1]!, 10))}${h(parseInt(rgb[2]!, 10))}${h(parseInt(rgb[3]!, 10))}`.toUpperCase()
  }
  return undefined
}

/** Extract clean text from an HTML table cell, preserving <br> and block line breaks. */
function extractHtmlCellText(cell: Element): string {
  const parts: string[] = []
  const walk = (node: Node) => {
    if (node.nodeType === 3) {
      parts.push(node.nodeValue ?? '')
      return
    }
    if (node.nodeType !== 1) return
    const tag = (node as Element).tagName.toUpperCase()
    if (tag === 'BR') {
      parts.push('\n')
      return
    }
    if (tag === 'STYLE' || tag === 'SCRIPT') return
    const isBlock = tag === 'P' || tag === 'DIV' || tag === 'LI'
    if (isBlock && parts.length > 0 && !parts[parts.length - 1]!.endsWith('\n')) {
      parts.push('\n')
    }
    for (const child of Array.from(node.childNodes)) walk(child)
    if (isBlock && parts.length > 0 && !parts[parts.length - 1]!.endsWith('\n')) {
      parts.push('\n')
    }
  }
  walk(cell)
  return parts
    .join('')
    .replace(/\u00a0/g, ' ')
    .replace(/[ \t]+\n/g, '\n')
    .replace(/\n[ \t]+/g, '\n')
    .trim()
}

function isBoldCell(cell: Element): boolean {
  if (cell.tagName.toUpperCase() === 'TH') return true
  const style = (cell.getAttribute('style') ?? '').toLowerCase()
  if (/font-weight\s*:\s*(bold|[6-9]00)/.test(style)) return true
  const firstEl = cell.firstElementChild
  if (
    firstEl &&
    (firstEl.tagName.toUpperCase() === 'B' || firstEl.tagName.toUpperCase() === 'STRONG') &&
    (firstEl.textContent ?? '').trim() === (cell.textContent ?? '').trim()
  ) {
    return true
  }
  return false
}

function extractColorToken(value: string): string | undefined {
  const token = /(rgba?\([^)]+\)|#[0-9a-fA-F]{3,8}\b)/.exec(value)
  return parseCellColor(token ? token[1] : value)
}

function extractCellFill(cell: Element): string | undefined {
  const style = cell.getAttribute('style') ?? ''
  const bgMatch = /background(?:-color)?\s*:\s*([^;]+)/i.exec(style)
  if (bgMatch) {
    const color = extractColorToken(bgMatch[1]!)
    if (color) return color
  }
  const bgAttr = cell.getAttribute('bgcolor')
  if (bgAttr) return parseCellColor(bgAttr)
  const tr = cell.parentElement
  if (tr && tr.tagName.toUpperCase() === 'TR') {
    const trStyle = tr.getAttribute('style') ?? ''
    const trBg = /background(?:-color)?\s*:\s*([^;]+)/i.exec(trStyle)
    if (trBg) {
      const color = extractColorToken(trBg[1]!)
      if (color) return color
    }
    const trAttr = tr.getAttribute('bgcolor')
    if (trAttr) return parseCellColor(trAttr)
  }
  return undefined
}

/** Parse an HTML string containing a <table> into a normalized grid. */
export function parseHtmlTable(html: string | null | undefined): ParsedTableGrid | null {
  if (!html || !/<table[\s>]/i.test(html)) return null
  if (typeof DOMParser === 'undefined') return null
  const doc = new DOMParser().parseFromString(html, 'text/html')
  const table = doc.querySelector('table')
  if (!table) return null

  const trList = Array.from(table.querySelectorAll('tr')).filter(
    (tr) => tr.closest('table') === table,
  )
  if (!trList.length) return null

  const grid: Array<Array<ParsedTableCell | undefined>> = []
  let maxCols = 0
  let firstRowIsHeader = false

  for (let r = 0; r < Math.min(trList.length, MAX_PASTE_TABLE_ROWS); r++) {
    const tr = trList[r]!
    if (!grid[r]) grid[r] = []
    const rowCells = Array.from(tr.children).filter((el) => {
      const tag = el.tagName.toUpperCase()
      return tag === 'TD' || tag === 'TH'
    })
    if (
      r === 0 &&
      rowCells.length > 0 &&
      (tr.parentElement?.tagName.toUpperCase() === 'THEAD' ||
        rowCells.every((c) => c.tagName.toUpperCase() === 'TH'))
    ) {
      firstRowIsHeader = true
    }

    let colIdx = 0
    for (const el of rowCells) {
      while (grid[r]![colIdx] !== undefined) colIdx++
      if (colIdx >= MAX_PASTE_TABLE_COLS) break
      const colspan = Math.max(
        1,
        Math.min(
          MAX_PASTE_TABLE_COLS - colIdx,
          parseInt(el.getAttribute('colspan') ?? '1', 10) || 1,
        ),
      )
      const rowspan = Math.max(
        1,
        Math.min(MAX_PASTE_TABLE_ROWS - r, parseInt(el.getAttribute('rowspan') ?? '1', 10) || 1),
      )
      const header = el.tagName.toUpperCase() === 'TH'
      const bold = isBoldCell(el)
      const fillColor = extractCellFill(el)
      const cell: ParsedTableCell = {
        text: extractHtmlCellText(el),
        ...(bold ? { bold: true } : {}),
        ...(fillColor ? { fillColor } : {}),
        ...(header ? { header: true } : {}),
      }
      for (let dr = 0; dr < rowspan; dr++) {
        if (!grid[r + dr]) grid[r + dr] = []
        for (let dc = 0; dc < colspan; dc++) {
          grid[r + dr]![colIdx + dc] =
            dr === 0 && dc === 0 ? cell : { text: '', ...(fillColor ? { fillColor } : {}) }
        }
      }
      colIdx += colspan
      if (colIdx > maxCols) maxCols = colIdx
    }
  }

  const rowCount = grid.length
  const colCount = Math.min(maxCols, MAX_PASTE_TABLE_COLS)
  if (rowCount === 0 || colCount === 0 || rowCount * colCount < 2) return null

  const normalized: ParsedTableCell[][] = grid.map((row) =>
    Array.from({ length: colCount }, (_, c) => row[c] ?? { text: '' }),
  )

  // Also detect header row when every non-empty cell in row 0 is bold or shaded
  if (!firstRowIsHeader && rowCount >= 2) {
    const r0 = normalized[0]!.filter((c) => c.text.length > 0)
    if (r0.length > 0 && (r0.every((c) => c.bold) || r0.every((c) => !!c.fillColor))) {
      firstRowIsHeader = true
    }
  }

  return {
    rows: normalized,
    rowCount,
    colCount,
    hasHeaderRow: firstRowIsHeader,
    source: 'html',
  }
}

/** Parse RFC-4180 style TSV rows (supports quoted cells with embedded tabs/newlines). */
function parseTsvRawRows(text: string): string[][] {
  const rows: string[][] = []
  let row: string[] = []
  let field = ''
  let inQuotes = false
  let i = 0
  const n = text.length

  while (i < n) {
    const ch = text[i]!
    if (inQuotes) {
      if (ch === '"') {
        if (i + 1 < n && text[i + 1] === '"') {
          field += '"'
          i += 2
        } else {
          inQuotes = false
          i++
        }
      } else {
        field += ch
        i++
      }
      continue
    }
    if (ch === '"' && field.length === 0) {
      inQuotes = true
      i++
    } else if (ch === '\t') {
      row.push(field)
      field = ''
      i++
    } else if (ch === '\r' || ch === '\n') {
      if (ch === '\r' && i + 1 < n && text[i + 1] === '\n') i++
      row.push(field)
      rows.push(row)
      row = []
      field = ''
      i++
      if (rows.length >= MAX_PASTE_TABLE_ROWS) break
    } else {
      field += ch
      i++
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field)
    rows.push(row)
  }
  // Drop trailing blank lines added by spreadsheet copy
  while (rows.length > 0 && rows[rows.length - 1]!.every((c) => c === '')) {
    rows.pop()
  }
  return rows
}

/**
 * Parse multi-row, multi-column tab-separated text (Excel / GenOffice Sheets / CSV-TSV)
 * into a table grid. Requires at least 2 rows and 2 columns with consistent tab delimiters.
 */
export function parseTsvTable(text: string | null | undefined): ParsedTableGrid | null {
  if (!text || !text.includes('\t')) return null
  const rawRows = parseTsvRawRows(text)
  if (rawRows.length < 2) return null

  const multiColRows = rawRows.filter((r) => r.length >= 2)
  if (multiColRows.length < 2) return null

  const colCount = Math.min(MAX_PASTE_TABLE_COLS, Math.max(...rawRows.map((r) => r.length)))
  if (colCount < 2) return null

  const rows: ParsedTableCell[][] = rawRows.slice(0, MAX_PASTE_TABLE_ROWS).map((r) =>
    Array.from({ length: colCount }, (_, c) => ({
      text: (r[c] ?? '').replace(/\r\n/g, '\n').trim(),
    })),
  )

  return {
    rows,
    rowCount: rows.length,
    colCount,
    hasHeaderRow: true,
    source: 'tsv',
  }
}

/** Detect and parse a clipboard table from HTML (preferred) or multi-row/multi-col TSV text. */
export function parseClipboardTable(input: {
  html?: string | null
  text?: string | null
}): ParsedTableGrid | null {
  return parseHtmlTable(input.html) ?? parseTsvTable(input.text)
}
