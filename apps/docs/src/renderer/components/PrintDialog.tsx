/**
 * Print dialog modeled on Word's Backstage print view and Mifolio Sheets:
 * printer/copies/duplex and range options on the left, live page preview on the
 * right (a scaled clone of the pagination-preview page that will actually print).
 * A chosen printer prints silently; "System print dialog" defers to the OS.
 * "Print" hides the unselected .pv-page sheets via pv-print-skip and hands the
 * preview pages to the print target.
 *
 * The pagination preview must be mounted (the App opens it, visually hidden,
 * when the dialog opens): its .pv-page boxes are both the print source and the
 * preview source, so what the dialog shows is exactly what prints.
 */
import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { Editor } from '@tiptap/core'
import type { PrintDuplex, PrintPaper, PrinterInfo } from '../../shared/ipc'
import { useI18n } from '../i18n/locale'
import { blockIdAtSelection, initialPrintPageIndex, pageBlockIds } from '../print-page-of-selection'
import { parsePrintRange } from '../print-range'
import { clearPrintZoom, setPrintZoom } from '../print-zoom'
import './PrintDialogExtra.css'

export type RangeMode = 'all' | 'current' | 'selection' | 'custom'
export type PrintOrientation = 'portrait' | 'landscape'
export type PrintPaperPreset = 'auto' | 'a4' | 'letter' | 'legal' | 'a3'
export type PrintMarginPreset = 'normal' | 'narrow' | 'moderate' | 'wide'
export type PagesPerSheet = 1 | 2 | 4 | 6
export type PageSubset = 'all' | 'odd' | 'even'

/** Standard paper dimensions in twips (1440 twips = 1 inch), portrait orientation. */
export const PRINT_PAPER_TWIPS: Record<
  Exclude<PrintPaperPreset, 'auto'>,
  { widthTwips: number; heightTwips: number; label: string }
> = {
  a4: { widthTwips: 11906, heightTwips: 16838, label: 'A4 (210 × 297 mm)' },
  letter: { widthTwips: 12240, heightTwips: 15840, label: 'Letter (8.5 × 11 in)' },
  legal: { widthTwips: 12240, heightTwips: 20160, label: 'Legal (8.5 × 14 in)' },
  a3: { widthTwips: 16838, heightTwips: 23811, label: 'A3 (297 × 420 mm)' },
}

/** Standard Word margin presets in CSS px (96 px = 1 inch). */
export const PRINT_MARGIN_PX: Record<
  PrintMarginPreset,
  { top: number; right: number; bottom: number; left: number; label: string }
> = {
  normal: { top: 96, right: 96, bottom: 96, left: 96, label: 'Normal (1 in)' },
  narrow: { top: 48, right: 48, bottom: 48, left: 48, label: 'Narrow (0.5 in)' },
  moderate: { top: 96, right: 72, bottom: 96, left: 72, label: 'Moderate (1 × 0.75 in)' },
  wide: { top: 96, right: 192, bottom: 96, left: 192, label: 'Wide (1 × 2 in)' },
}

/** Resolve paper dimensions in twips for a chosen preset and orientation. */
export function resolvePrintPaper(
  preset: PrintPaperPreset,
  orientation: PrintOrientation,
  documentPaper?: PrintPaper,
): PrintPaper | undefined {
  const base = preset === 'auto' ? documentPaper : PRINT_PAPER_TWIPS[preset]
  if (!base) return undefined
  const shortSide = Math.min(base.widthTwips, base.heightTwips)
  const longSide = Math.max(base.widthTwips, base.heightTwips)
  return orientation === 'landscape'
    ? { widthTwips: longSide, heightTwips: shortSide }
    : { widthTwips: shortSide, heightTwips: longSide }
}

/** Filter a list of 0-based page indices by All / Odd / Even (using 1-based page numbers). */
export function filterPageSubset(pages: readonly number[], subset: PageSubset): number[] {
  if (subset === 'all') return [...pages]
  return pages.filter((zeroIdx) => {
    const oneBased = zeroIdx + 1
    return subset === 'odd' ? oneBased % 2 === 1 : oneBased % 2 === 0
  })
}

/** Grid layout (columns x rows) for N-up pages per sheet. */
export function nUpGridDimensions(nUp: PagesPerSheet): { cols: number; rows: number } {
  switch (nUp) {
    case 2:
      return { cols: 2, rows: 1 }
    case 4:
      return { cols: 2, rows: 2 }
    case 6:
      return { cols: 3, rows: 2 }
    default:
      return { cols: 1, rows: 1 }
  }
}

/** Group selected 0-based page indices into physical N-up sheets. */
export function groupPagesNUp(pages: readonly number[], nUp: PagesPerSheet): number[][] {
  if (pages.length === 0) return []
  const size = Math.max(1, nUp)
  const sheets: number[][] = []
  for (let i = 0; i < pages.length; i += size) {
    sheets.push(pages.slice(i, i + size))
  }
  return sheets
}

/** Resolve 0-based page indices selected by rangeMode + subset (null = invalid custom range). */
export function resolvePrintPages(opts: {
  pageCount: number
  currentPage: number
  rangeMode: RangeMode
  customRange: string
  selectionPages: readonly number[]
  subset: PageSubset
}): number[] | null {
  const { pageCount, currentPage, rangeMode, customRange, selectionPages, subset } = opts
  if (pageCount <= 0) return []
  let base: number[] | null
  if (rangeMode === 'all') {
    base = Array.from({ length: pageCount }, (_x, i) => i)
  } else if (rangeMode === 'current') {
    base = [Math.min(Math.max(0, currentPage), pageCount - 1)]
  } else if (rangeMode === 'selection') {
    base =
      selectionPages.length > 0
        ? selectionPages.filter((p) => p >= 0 && p < pageCount)
        : [Math.min(Math.max(0, currentPage), pageCount - 1)]
  } else {
    base = parsePrintRange(customRange, pageCount)
  }
  if (base === null) return null
  return filterPageSubset(base, subset)
}

/** Compute 0-based page indices covered by the editor's active non-empty selection. */
function selectionPageIndices(sheets: readonly HTMLElement[], editor: Editor | null): number[] {
  if (!editor || editor.state.selection.empty || sheets.length === 0) return []
  const { doc, selection } = editor.state
  const ids = new Set<string>()
  const fromBlock = doc.resolve(selection.from).index(0)
  const toBlock = doc.resolve(selection.to).index(0)
  for (let i = fromBlock; i <= toBlock && i < doc.childCount; i++) {
    const child = doc.child(i)
    if (child.attrs?.docxIndex != null) ids.add(String(child.attrs.docxIndex))
  }
  const perPage = pageBlockIds(sheets)
  const pages: number[] = []
  perPage.forEach((pageIds, idx) => {
    if (pageIds.some((id) => ids.has(id))) pages.push(idx)
  })
  if (pages.length > 0) return pages
  const fallback = initialPrintPageIndex(perPage, blockIdAtSelection(editor))
  return [fallback]
}

/// Printer option values that are not device names (Electron: '' = OS default).
const DEFAULT_PRINTER = ''
const SYSTEM_DIALOG = '\u0000system-dialog'
// macOS's print sheet already carries copies/duplex/paper, so it stays the
// default there; Windows 11's dialog buries them under "More settings".
const IS_MAC = navigator.platform.toLowerCase().includes('mac')
const DUPLEX_MODES: PrintDuplex[] = ['simplex', 'longEdge', 'shortEdge']
const NUP_OPTIONS: readonly PagesPerSheet[] = [1, 2, 4, 6]

const pvPages = (): HTMLElement[] => [
  ...document.querySelectorAll<HTMLElement>('.pagination-preview .pv-page'),
]

/** The document's own paper in twips, read off the first preview sheet: the
 * pagination slices pages at the section geometry (96 px per inch), so the
 * sheet's layout box maps back 1:1. `offsetWidth`/`offsetHeight` ignore the
 * preview's visual zoom. Null when no sheet exists yet — the CUPS route then
 * keeps Chromium's default paper rather than printing a wrong size. */
function paperOfPreview(): PrintPaper | undefined {
  const page = pvPages()[0]
  if (!page) return undefined
  const w = page.offsetWidth
  const h = page.offsetHeight
  if (!(w > 0) || !(h > 0)) return undefined
  return { widthTwips: Math.round(w * 15), heightTwips: Math.round(h * 15) }
}

export function PrintDialog({
  onClose,
  setStatus,
  editor,
}: {
  onClose: () => void
  setStatus: (s: string) => void
  editor: Editor | null
}) {
  const { t } = useI18n()
  const [pageCount, setPageCount] = useState(0)
  const [page, setPage] = useState(0)
  /** The initial preview page is resolved once the sheets exist; later navigation wins. */
  const initialPageRef = useRef(false)
  const [rangeMode, setRangeMode] = useState<RangeMode>('all')
  const [customRange, setCustomRange] = useState('')
  const [subset, setSubset] = useState<PageSubset>('all')
  const [orientation, setOrientation] = useState<PrintOrientation>('portrait')
  const [paperPreset, setPaperPreset] = useState<PrintPaperPreset>('auto')
  const [marginPreset, setMarginPreset] = useState<PrintMarginPreset>('normal')
  const [pagesPerSheet, setPagesPerSheet] = useState<PagesPerSheet>(1)
  const [printing, setPrinting] = useState(false)
  const [printers, setPrinters] = useState<PrinterInfo[]>([])
  const [deviceName, setDeviceName] = useState(IS_MAC ? SYSTEM_DIALOG : DEFAULT_PRINTER)
  const [copies, setCopies] = useState(1)
  const [collate, setCollate] = useState(true)
  const [duplex, setDuplex] = useState<PrintDuplex>('simplex')
  const systemDialog = deviceName === SYSTEM_DIALOG
  const paneRef = useRef<HTMLDivElement | null>(null)
  const hostRef = useRef<HTMLDivElement | null>(null)
  const hasSelection = !!editor && !editor.state.selection.empty

  // The pagination preview measures and slices asynchronously; poll until the
  // .pv-page count is stable (and keep tracking it, e.g. re-slices on resize).
  // Once the sheets exist, open the preview on the page holding the caret.
  useEffect(() => {
    let last = -1
    const timer = window.setInterval(() => {
      const sheets = pvPages()
      const n = sheets.length
      if (n > 0 && n === last) {
        setPageCount(n)
        if (!initialPageRef.current) {
          initialPageRef.current = true
          // Functional update: navigation the reader already did wins.
          setPage((shown) =>
            shown === 0
              ? initialPrintPageIndex(pageBlockIds(sheets), blockIdAtSelection(editor))
              : shown,
          )
        }
      }
      last = n
    }, 250)
    return () => window.clearInterval(timer)
  }, [editor])

  useEffect(() => {
    let alive = true
    window.desktop
      .listPrinters()
      .then((list) => {
        if (alive) setPrinters(list)
      })
      .catch(() => undefined)
    return () => {
      alive = false
    }
  }, [])

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape') {
        e.stopPropagation()
        onClose()
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [onClose])

  const current = Math.min(page, Math.max(0, pageCount - 1))
  const ready = pageCount > 0

  const selectionPages = useMemo(
    () => (ready && hasSelection ? selectionPageIndices(pvPages(), editor) : []),
    [ready, hasSelection, editor],
  )

  /** 0-based page indices selected by the range + subset options (null = invalid custom range) */
  const selected: number[] | null = useMemo(
    () =>
      resolvePrintPages({
        pageCount,
        currentPage: current,
        rangeMode,
        customRange,
        selectionPages,
        subset,
      }),
    [pageCount, current, rangeMode, customRange, selectionPages, subset],
  )
  const rangeInvalid = rangeMode === 'custom' && selected === null

  const nUpSheets = useMemo(
    () => (selected ? groupPagesNUp(selected, pagesPerSheet) : []),
    [selected, pagesPerSheet],
  )
  const sheetCount = pagesPerSheet === 1 ? pageCount : Math.max(1, nUpSheets.length)
  const activeSheetIndex = Math.min(current, Math.max(0, sheetCount - 1))

  /** Scale the cloned page or N-up sheet so it fits the preview pane */
  const applyZoom = useCallback(() => {
    const pane = paneRef.current
    const host = hostRef.current
    const pageEl = host?.firstElementChild as HTMLElement | null
    if (!pane || !host || !pageEl) return
    host.style.zoom = '1'
    const w = pageEl.offsetWidth
    const h = pageEl.offsetHeight
    if (w > 0 && h > 0) {
      host.style.zoom = String(Math.min((pane.clientWidth - 36) / w, (pane.clientHeight - 36) / h))
    }
  }, [])

  // Show one printed sheet at a time (single page or N-up composite grid)
  useEffect(() => {
    const host = hostRef.current
    if (!host) return
    host.replaceChildren()
    const allPages = pvPages()
    if (allPages.length === 0) return

    if (pagesPerSheet === 1) {
      const src = allPages[current]
      if (!src) return
      const clone = src.cloneNode(true) as HTMLElement
      clone.classList.remove('pv-print-skip')
      clone.querySelector('.pv-pageno')?.remove()
      if (orientation === 'landscape' && src.offsetHeight > src.offsetWidth) {
        clone.style.width = `${src.offsetHeight}px`
        clone.style.height = `${src.offsetWidth}px`
      }
      if (marginPreset !== 'normal') {
        const m = PRINT_MARGIN_PX[marginPreset]
        clone.style.padding = `${m.top}px ${m.right}px ${m.bottom}px ${m.left}px`
      }
      host.appendChild(clone)
      applyZoom()
      return
    }

    const group = nUpSheets[activeSheetIndex] ?? []
    if (group.length === 0) return
    const firstSrc = allPages[group[0]] ?? allPages[0]
    const baseW = firstSrc.offsetWidth || 794
    const baseH = firstSrc.offsetHeight || 1123
    const sheetW = orientation === 'landscape' ? Math.max(baseW, baseH) : Math.min(baseW, baseH)
    const sheetH = orientation === 'landscape' ? Math.min(baseW, baseH) : Math.max(baseW, baseH)
    const { cols, rows } = nUpGridDimensions(pagesPerSheet)

    const sheetEl = document.createElement('div')
    sheetEl.className = 'print-nup-sheet'
    sheetEl.style.width = `${sheetW}px`
    sheetEl.style.height = `${sheetH}px`
    sheetEl.style.gridTemplateColumns = `repeat(${cols}, 1fr)`
    sheetEl.style.gridTemplateRows = `repeat(${rows}, 1fr)`
    const pad = Math.round(PRINT_MARGIN_PX[marginPreset].left * 0.25)
    sheetEl.style.padding = `${pad}px`

    const cellW = (sheetW - pad * 2 - 8 * (cols - 1)) / cols
    const cellH = (sheetH - pad * 2 - 8 * (rows - 1)) / rows
    for (const idx of group) {
      const src = allPages[idx]
      if (!src) continue
      const cell = document.createElement('div')
      cell.className = 'print-nup-cell'
      const clone = src.cloneNode(true) as HTMLElement
      clone.classList.remove('pv-print-skip')
      clone.querySelector('.pv-pageno')?.remove()
      const scale = Math.min(
        cellW / (src.offsetWidth || baseW),
        cellH / (src.offsetHeight || baseH),
      )
      clone.style.zoom = String(scale)
      cell.appendChild(clone)
      sheetEl.appendChild(cell)
    }
    host.appendChild(sheetEl)
    applyZoom()
  }, [
    pageCount,
    current,
    activeSheetIndex,
    pagesPerSheet,
    nUpSheets,
    orientation,
    marginPreset,
    applyZoom,
  ])

  // `ready` in the deps: the pane only mounts once pages exist, so the observer
  // must (re)attach after the first pageCount update, not just on dialog mount
  useEffect(() => {
    const pane = paneRef.current
    if (!pane) return
    const ro = new ResizeObserver(applyZoom)
    ro.observe(pane)
    return () => ro.disconnect()
  }, [applyZoom, ready])

  const doPrint = async () => {
    const els = pvPages()
    if (!selected || selected.length === 0 || printing) return
    const sel = new Set(selected)
    setPrinting(true)
    // pv-print-skip only takes effect in the print stylesheet: the on-screen
    // (hidden) preview keeps its layout while unselected sheets don't print.
    els.forEach((el, i) => el.classList.toggle('pv-print-skip', !sel.has(i)))
    const scale = setPrintZoom('printer')
    const paper = resolvePrintPaper(paperPreset, orientation, paperOfPreview())
    try {
      const r = await window.desktop.print(
        scale,
        systemDialog ? { deviceName: null } : { deviceName, copies, collate, duplex },
        paper,
      )
      if (r.ok) {
        onClose()
        return
      }
      if (r.error) setStatus(t('appPrintFailed', { error: r.error }))
      // not ok without an error = canceled in the system dialog: keep the dialog open
    } finally {
      clearPrintZoom()
      els.forEach((el) => el.classList.remove('pv-print-skip'))
      setPrinting(false)
    }
  }

  return (
    <div className="modal-backdrop" onClick={onClose}>
      <div className="modal print-dialog" onClick={(e) => e.stopPropagation()}>
        <h2>{t('appPrintTitle')}</h2>
        <div className="print-dialog-body">
          <div className="print-options">
            <fieldset>
              <legend>{t('appPrintPrinter')}</legend>
              <select
                className="print-select"
                value={deviceName}
                onChange={(e) => setDeviceName(e.target.value)}
              >
                <option value={DEFAULT_PRINTER}>{t('appPrintDefaultPrinter')}</option>
                {printers.map((p) => (
                  <option key={p.name} value={p.name}>
                    {p.displayName}
                  </option>
                ))}
                <option value={SYSTEM_DIALOG}>{t('appPrintSystemDialog')}</option>
              </select>
              <label className="print-field">
                <span>{t('appPrintCopies')}</span>
                <input
                  type="number"
                  className="print-copies"
                  min={1}
                  max={999}
                  value={copies}
                  disabled={systemDialog}
                  onChange={(e) =>
                    setCopies(Math.min(999, Math.max(1, Math.round(Number(e.target.value)) || 1)))
                  }
                />
              </label>
              <label className="print-radio">
                <input
                  type="checkbox"
                  checked={collate}
                  disabled={systemDialog || copies < 2}
                  onChange={(e) => setCollate(e.target.checked)}
                />
                {t('appPrintCollate')}
              </label>
              <label className="print-field">
                <span>{t('appPrintDuplex')}</span>
                <select
                  className="print-select"
                  value={duplex}
                  disabled={systemDialog}
                  onChange={(e) => setDuplex(e.target.value as PrintDuplex)}
                >
                  {DUPLEX_MODES.map((m) => (
                    <option key={m} value={m}>
                      {t(
                        m === 'simplex'
                          ? 'appPrintDuplexOff'
                          : m === 'longEdge'
                            ? 'appPrintDuplexLong'
                            : 'appPrintDuplexShort',
                      )}
                    </option>
                  ))}
                </select>
              </label>
            </fieldset>
            <fieldset>
              <legend>{t('appPrintRange')}</legend>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'all'}
                  onChange={() => setRangeMode('all')}
                />
                {t('appPrintRangeAll')}
              </label>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'current'}
                  onChange={() => setRangeMode('current')}
                />
                {t('appPrintRangeCurrent')}
              </label>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'selection'}
                  disabled={!hasSelection}
                  onChange={() => setRangeMode('selection')}
                />
                {t('appPrintRangeSelection')}
              </label>
              <label className="print-radio">
                <input
                  type="radio"
                  name="print-range"
                  checked={rangeMode === 'custom'}
                  onChange={() => setRangeMode('custom')}
                />
                {t('appPrintRangeCustom')}
              </label>
              <input
                type="text"
                className={`print-range-input ${rangeInvalid ? 'invalid' : ''}`}
                placeholder={t('appPrintRangeHint')}
                value={customRange}
                disabled={rangeMode !== 'custom'}
                onFocus={() => setRangeMode('custom')}
                onChange={(e) => setCustomRange(e.target.value)}
              />
              <label className="print-field">
                <span>{t('appPrintPageSubset')}</span>
                <select
                  className="print-select"
                  aria-label={t('appPrintPageSubset')}
                  value={subset}
                  onChange={(e) => setSubset(e.target.value as PageSubset)}
                >
                  <option value="all">{t('appPrintSubsetAll')}</option>
                  <option value="odd">{t('appPrintSubsetOdd')}</option>
                  <option value="even">{t('appPrintSubsetEven')}</option>
                </select>
              </label>
            </fieldset>
            <fieldset>
              <legend>{t('appPrintPageSetup')}</legend>
              <label className="print-field">
                <span>{t('appPrintOrientation')}</span>
                <select
                  className="print-select"
                  aria-label={t('appPrintOrientation')}
                  value={orientation}
                  onChange={(e) => setOrientation(e.target.value as PrintOrientation)}
                >
                  <option value="portrait">{t('appPrintPortrait')}</option>
                  <option value="landscape">{t('appPrintLandscape')}</option>
                </select>
              </label>
              <label className="print-field">
                <span>{t('appPrintPaperSize')}</span>
                <select
                  className="print-select"
                  aria-label={t('appPrintPaperSize')}
                  value={paperPreset}
                  onChange={(e) => setPaperPreset(e.target.value as PrintPaperPreset)}
                >
                  <option value="auto">{t('appPrintDocDefault')}</option>
                  <option value="a4">{PRINT_PAPER_TWIPS.a4.label}</option>
                  <option value="letter">{PRINT_PAPER_TWIPS.letter.label}</option>
                  <option value="legal">{PRINT_PAPER_TWIPS.legal.label}</option>
                  <option value="a3">{PRINT_PAPER_TWIPS.a3.label}</option>
                </select>
              </label>
              <label className="print-field">
                <span>{t('appPrintMargins')}</span>
                <select
                  className="print-select"
                  aria-label={t('appPrintMargins')}
                  value={marginPreset}
                  onChange={(e) => setMarginPreset(e.target.value as PrintMarginPreset)}
                >
                  <option value="normal">{t('appPrintMarginNormal')}</option>
                  <option value="narrow">{t('appPrintMarginNarrow')}</option>
                  <option value="moderate">{t('appPrintMarginModerate')}</option>
                  <option value="wide">{t('appPrintMarginWide')}</option>
                </select>
              </label>
              <label className="print-field">
                <span>{t('appPrintPagesPerSheet')}</span>
                <select
                  className="print-select"
                  aria-label={t('appPrintPagesPerSheet')}
                  value={pagesPerSheet}
                  onChange={(e) => setPagesPerSheet(Number(e.target.value) as PagesPerSheet)}
                >
                  {NUP_OPTIONS.map((n) => (
                    <option key={n} value={n}>
                      {n === 1
                        ? t('appPrintPagesPerSheetOne')
                        : t('appPrintPagesPerSheetMany', { n })}
                    </option>
                  ))}
                </select>
              </label>
            </fieldset>
            <div className="print-page-count">
              {ready && selected && selected.length > 0 ? (
                <>
                  <div>{t('appPrintPageCount', { n: selected.length })}</div>
                  {pagesPerSheet > 1 && (
                    <div className="print-summary-meta">
                      {nUpSheets.length} sheet{nUpSheets.length === 1 ? '' : 's'} ({pagesPerSheet}
                      -up)
                    </div>
                  )}
                </>
              ) : (
                ''
              )}
            </div>
          </div>
          <div className="print-preview-pane">
            {ready ? (
              <>
                <div className="print-preview-page" ref={paneRef}>
                  <div className="print-preview-zoom" ref={hostRef} />
                </div>
                <div className="print-preview-nav">
                  <button
                    aria-label={t('appPrintPrevPage')}
                    title={t('appPrintPrevPage')}
                    disabled={activeSheetIndex <= 0}
                    onClick={() => setPage(activeSheetIndex - 1)}
                  >
                    ‹
                  </button>
                  <span>
                    {activeSheetIndex + 1} / {sheetCount}
                  </span>
                  <button
                    aria-label={t('appPrintNextPage')}
                    title={t('appPrintNextPage')}
                    disabled={activeSheetIndex >= sheetCount - 1}
                    onClick={() => setPage(activeSheetIndex + 1)}
                  >
                    ›
                  </button>
                </div>
              </>
            ) : (
              <div className="print-preview-empty">{t('appPrintRendering')}</div>
            )}
          </div>
        </div>
        <div className="modal-actions">
          <button onClick={onClose}>{t('appCancel')}</button>
          <button
            className="primary"
            disabled={!ready || !selected || selected.length === 0 || printing}
            onClick={() => void doPrint()}
          >
            {printing ? t('appPrintProgress') : t('appPrintTitle')}
          </button>
        </div>
      </div>
    </div>
  )
}
