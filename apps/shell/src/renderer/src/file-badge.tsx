import type { ReactElement } from 'react'
import './file-badge.css'

export type DocFamily = 'docx' | 'xlsx' | 'pptx' | 'pdf' | 'md' | 'html' | 'whiteboard'

interface DocVisual {
  family: DocFamily
  pill: string
  /** High-contrast brand ink for the centered glyph on the white inner sheet. */
  accent: string
}

const DOC_VISUALS: Record<DocFamily, DocVisual> = {
  docx: { family: 'docx', pill: 'DOCX', accent: '#2563EB' },
  xlsx: { family: 'xlsx', pill: 'XLSX', accent: '#059669' },
  pptx: { family: 'pptx', pill: 'PPTX', accent: '#EA580C' },
  pdf: { family: 'pdf', pill: 'PDF', accent: '#E11D48' },
  md: { family: 'md', pill: 'MD', accent: '#7C3AED' },
  html: { family: 'html', pill: 'HTML', accent: '#0D9488' },
  whiteboard: { family: 'whiteboard', pill: 'BOARD', accent: '#D97706' },
}

const EXT_TO_FAMILY: Record<string, DocFamily> = {
  docx: 'docx',
  doc: 'docx',
  dot: 'docx',
  odt: 'docx',
  ott: 'docx',
  hwp: 'docx',
  hwpx: 'docx',
  xlsx: 'xlsx',
  xlsm: 'xlsx',
  xls: 'xlsx',
  csv: 'xlsx',
  tsv: 'xlsx',
  ods: 'xlsx',
  ots: 'xlsx',
  pptx: 'pptx',
  ppt: 'pptx',
  odp: 'pptx',
  otp: 'pptx',
  pdf: 'pdf',
  md: 'md',
  markdown: 'md',
  html: 'html',
  htm: 'html',
  whiteboard: 'whiteboard',
  vsdx: 'whiteboard',
  vsdm: 'whiteboard',
}

function resolveDocFamily(ext: string): DocFamily | null {
  return EXT_TO_FAMILY[ext.toLowerCase()] ?? null
}

/**
 * Bold centered document mark inside the original 38x34 inner white sheet.
 * Every size — from 20px tab/sidebar icons to 56px Home cards — renders this
 * exact same Scheme-2 folder so the suite looks 100% unified everywhere.
 */
function renderSheetContent(family: DocFamily, accent: string): ReactElement {
  switch (family) {
    case 'docx':
      return (
        <svg width="38" height="33" viewBox="0 0 38 33" fill="none" aria-hidden="true">
          <path
            d="M7.6 3.4L11.2 17.0H14.5L17.2 8.8L19.0 3.8L20.8 8.8L23.5 17.0H26.8L30.4 3.4H26.9L24.9 12.3L22.0 3.4H16.0L13.1 12.3L11.1 3.4H7.6Z"
            fill={accent}
          />
        </svg>
      )
    case 'xlsx':
      return (
        <svg width="38" height="33" viewBox="0 0 38 33" fill="none" aria-hidden="true">
          <path
            d="M10.0 3.4L16.2 10.2L9.7 17.0H13.9L19.0 11.6L24.1 17.0H28.3L21.8 10.2L28.0 3.4H23.8L19.0 8.7L14.2 3.4H10.0Z"
            fill={accent}
          />
        </svg>
      )
    case 'pptx':
      return (
        <svg width="38" height="33" viewBox="0 0 38 33" fill="none" aria-hidden="true">
          <path
            d="M11.4 3.2H20.3C24.4 3.2 27.0 5.2 27.0 8.5C27.0 11.8 24.4 13.8 20.3 13.8H15.6V17.2H11.4V3.2ZM15.6 6.4V10.6H19.8C21.7 10.6 22.8 9.8 22.8 8.5C22.8 7.2 21.7 6.4 19.8 6.4H15.6Z"
            fill={accent}
          />
        </svg>
      )
    case 'pdf':
      return (
        <svg width="38" height="33" viewBox="0 0 38 33" fill="none" aria-hidden="true">
          <path
            d="M18.2 3.8C18.8 2.2 20.9 2.6 20.6 4.6C20.2 7.2 18.5 10.7 16.6 13.2C19.2 12.3 22.9 11.6 25.4 12.4C27.1 13.0 26.7 15.3 24.6 15.3C22.3 15.3 19.7 13.7 18.1 12.2C15.8 14.1 12.8 17.1 11.1 17.1C9.7 17.1 9.8 15.3 11.4 14.1C13.2 12.7 15.2 11.7 16.1 10.8C17.0 8.5 17.6 5.6 18.2 3.8Z"
            stroke={accent}
            strokeWidth="2.15"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </svg>
      )
    case 'md':
      return (
        <svg width="38" height="33" viewBox="0 0 38 33" fill="none" aria-hidden="true">
          <path
            d="M5.6 16.6V3.8H9.2L12.9 9.7L16.6 3.8H20.2V16.6H17.0V8.8L13.5 14.1H12.3L8.8 8.8V16.6H5.6Z"
            fill={accent}
          />
          <path
            d="M27.6 3.8V15.2M27.6 15.2L23.4 11.1M27.6 15.2L31.8 11.1"
            stroke={accent}
            strokeWidth="2.7"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
        </svg>
      )
    case 'html':
      return (
        <svg width="38" height="33" viewBox="0 0 38 33" fill="none" aria-hidden="true">
          <path
            d="M12.9 4.5L6.8 10.2L12.9 15.9M25.1 4.5L31.2 10.2L25.1 15.9"
            stroke={accent}
            strokeWidth="2.75"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
          <path
            d="M20.8 3.6L17.2 16.8"
            stroke={accent}
            strokeWidth="2.35"
            strokeLinecap="round"
            opacity="0.78"
          />
        </svg>
      )
    case 'whiteboard':
      return (
        <svg width="38" height="33" viewBox="0 0 38 33" fill="none" aria-hidden="true">
          <rect
            x="5.8"
            y="4.6"
            width="10.4"
            height="10.4"
            rx="2.3"
            fill="#FDE68A"
            stroke={accent}
            strokeWidth="2.1"
          />
          <path d="M16.9 9.8H23.1" stroke={accent} strokeWidth="2.1" strokeLinecap="round" />
          <path
            d="M21.0 7.4L23.7 9.8L21.0 12.2"
            stroke={accent}
            strokeWidth="2.1"
            strokeLinecap="round"
            strokeLinejoin="round"
          />
          <circle
            cx="28.8"
            cy="9.8"
            r="4.5"
            fill={accent}
            opacity="0.22"
            stroke={accent}
            strokeWidth="2.1"
          />
        </svg>
      )
  }
}

function FolderCardIcon({ visual, size }: { visual: DocVisual; size: number }): ReactElement {
  const scale = size / 64
  const compact = size < 32
  const stageWidth = Math.round(64 * scale)
  const stageHeight = Math.round((compact ? 54 : 58) * scale)

  return (
    <span
      className="doc-folder-stage"
      style={{ width: stageWidth, height: stageHeight }}
      aria-hidden="true"
    >
      <span
        className={`doc-folder doc-folder--${visual.family}${compact ? ' doc-folder--compact' : ''}`}
        style={{ transform: `scale(${scale})` }}
      >
        <span className="doc-folder-back" />
        <span className="doc-folder-sheets">
          <span className="doc-folder-sheet doc-folder-sheet-l" />
          <span className="doc-folder-sheet doc-folder-sheet-r" />
          <span className="doc-folder-sheet doc-folder-sheet-c">
            {renderSheetContent(visual.family, visual.accent)}
          </span>
        </span>
        <span className="doc-folder-front-wrap">
          <span className="doc-folder-front-flap" />
          <svg className="doc-folder-front-line" viewBox="0 0 64 31" fill="none" aria-hidden="true">
            <path
              d="M 0.5 7.5 C 0.5 3.6 3.6 0.5 7.5 0.5 L 22.5 0.5 C 25.4 0.5 26.9 2.0 28.5 3.6 C 29.9 5.0 31.3 6.0 34.4 6.0 L 56.5 6.0 C 60.4 6.0 63.5 9.1 63.5 13"
              stroke="currentColor"
              strokeWidth="1"
              strokeLinecap="round"
            />
          </svg>
          {!compact && <span className="doc-folder-pill">{visual.pill}</span>}
        </span>
      </span>
    </span>
  )
}

export function FileBadge({
  ext,
  size,
}: {
  ext: string
  size: number
  /** Accepted for backwards compatibility; all sizes now render the unified folder. */
  variant?: 'auto' | 'folder'
}): ReactElement {
  const family = resolveDocFamily(ext)
  if (family) {
    return <FolderCardIcon visual={DOC_VISUALS[family]} size={size} />
  }
  const label = ext ? ext[0].toUpperCase() : '?'
  return (
    <svg
      className="file-badge-svg"
      width={size}
      height={size}
      viewBox="0 0 32 32"
      aria-hidden="true"
    >
      <rect width="32" height="32" rx="7.5" fill="#98a2b3" />
      <text
        x="16"
        y="16.5"
        textAnchor="middle"
        dominantBaseline="central"
        fill="#fff"
        fontSize={17}
        fontWeight="700"
        fontFamily="system-ui, -apple-system, 'Segoe UI', sans-serif"
      >
        {label}
      </text>
    </svg>
  )
}
