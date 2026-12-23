export interface DefaultWorkbookStyle {
  readonly fontName: string
  readonly fontSize: number
  readonly defaultRowHeightPt: number
  readonly charset?: number | undefined
  readonly family?: number | undefined
}

/// Excel's default Normal font and standard row height per UI language so a
/// newly created workbook looks identical on screen and when opened in Excel.
export function defaultWorkbookStyleForLocale(lang?: string): DefaultWorkbookStyle {
  const normalized = (lang ?? '').toLowerCase().replace(/_/g, '-')
  if (normalized === 'zh-tw' || normalized === 'zh-hk' || normalized === 'zh-hant') {
    return { fontName: '新細明體', fontSize: 12, defaultRowHeightPt: 16.5, charset: 136, family: 1 }
  }
  if (normalized === 'zh' || normalized.startsWith('zh-')) {
    return { fontName: '等线', fontSize: 11, defaultRowHeightPt: 14, charset: 134, family: 2 }
  }
  if (normalized === 'ja' || normalized.startsWith('ja-')) {
    return { fontName: '游ゴシック', fontSize: 11, defaultRowHeightPt: 18.75, charset: 128, family: 2 }
  }
  if (normalized === 'ko' || normalized.startsWith('ko-')) {
    return { fontName: '맑은 고딕', fontSize: 11, defaultRowHeightPt: 16.5, charset: 129, family: 2 }
  }
  return { fontName: 'Calibri', fontSize: 11, defaultRowHeightPt: 15 }
}

function escapeXmlAttr(value: string): string {
  return value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;').replaceAll('"', '&quot;')
}

export function minimalStylesheetXml(style?: DefaultWorkbookStyle): string {
  const fontName = style?.fontName ?? 'Calibri'
  const fontSize = style?.fontSize ?? 11
  const familyXml = style?.family !== undefined ? `<family val="${style.family}"/>` : ''
  const charsetXml = style?.charset !== undefined ? `<charset val="${style.charset}"/>` : ''
  return (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
    `<fonts count="1"><font><sz val="${fontSize}"/><name val="${escapeXmlAttr(fontName)}"/>${familyXml}${charsetXml}</font></fonts>` +
    '<fills count="2"><fill><patternFill patternType="none"/></fill>' +
    '<fill><patternFill patternType="gray125"/></fill></fills>' +
    '<borders count="1"><border/></borders>' +
    '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
    '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>' +
    '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
    '</styleSheet>'
  )
}

/// Minimal workbook stylesheet for workbooks the gateway creates from scratch.
///
/// A workbook without `xl/styles.xml` is tolerated by Excel, which falls back to
/// its own defaults — but not by the Rust sidecar's formula engine (ironcalc),
/// which fails the whole import with `specified file not found in archive`. A
/// blank workbook plus a formula write therefore produced a file the app could
/// read and the CLI could not: every cell-level result was unreachable from
/// `mifolio sheet read` and from any headless recalc.
///
/// The shape mirrors what `StylesheetEditor` expects to exist so a later style
/// edit extends this table instead of replacing it.
export const MINIMAL_STYLESHEET_XML = minimalStylesheetXml()
