/**
 * Export as PDF options dialog (ready for Wave 2B mounting in App.tsx):
 * - Layout: Full Page Slides, Handouts (2 / 3 / 4 / 6 / 9), Notes Pages, Outline
 * - Slide Range: All / Current Slide / From..To
 * - Include Hidden Slides & Frame Slides toggles
 */
import React, { useEffect, useMemo, useRef, useState } from 'react'
import type { RenderSlide } from '@genoffice/pptx-render'
import type { ExportPdfOp, ExportPdfResult } from '../../shared/ipc'
import {
  defaultPrintOrientation,
  isHandoutLayout,
  printPageCount,
  type PrintLayout,
  type PrintOrientation,
  type PrintOutlineItem,
} from '../../shared/print-html'
import { useEscOverlay } from '../esc-overlay'
import { collectExportPdfLinks } from '../export-links'
import { outlineOf } from '../outline'
import './ExportPdfDialog.css'

export type ExportPdfRangeMode = 'all' | 'current' | 'range'

export interface ExportPdfDialogOptions {
  layout: PrintLayout
  includeHidden: boolean
  frameSlides: boolean
  rangeMode: ExportPdfRangeMode
  /** 1-based inclusive range start (used when rangeMode === 'range') */
  rangeFrom: number
  /** 1-based inclusive range end (used when rangeMode === 'range') */
  rangeTo: number
}

export interface ExtendedExportPdfOp extends ExportPdfOp {
  layout?: PrintLayout
  includeHidden?: boolean
  hiddenIndices?: number[]
  frameSlides?: boolean
  slideRange?: { from: number; to: number } | number[]
  notes?: string[]
  outline?: PrintOutlineItem[]
  orientation?: PrintOrientation
}

export interface ExportPdfDialogProps {
  slides: RenderSlide[]
  images: Map<string, HTMLImageElement>
  /** 0-based active slide index */
  current: number
  /** Suggested output filename (without .pdf extension) */
  defaultName?: string
  /** Optional custom export handler; if omitted, executes the built-in vector PDF export flow */
  onExport?: (
    opts: ExportPdfDialogOptions,
    selectedIndices: number[],
  ) => Promise<ExportPdfResult | void>
  onClose: () => void
  setStatus?: (status: string) => void
}

const LAYOUT_OPTIONS: ReadonlyArray<[PrintLayout, string]> = [
  ['full', 'Full Page Slides'],
  ['handout2', 'Handouts (2 Slides Per Page)'],
  ['handout3', 'Handouts (3 Slides Per Page)'],
  ['handout4', 'Handouts (4 Slides Per Page)'],
  ['handout6', 'Handouts (6 Slides Per Page)'],
  ['handout9', 'Handouts (9 Slides Per Page)'],
  ['notes', 'Notes Pages'],
  ['outline', 'Outline'],
]

/**
 * Pure slide selection resolver for ExportPdfDialog:
 * resolves All / Current / From..To and applies the Include Hidden Slides filter.
 * Returns null when From..To is invalid.
 */
export function resolveExportPdfSlideIndices(
  slides: readonly Pick<RenderSlide, 'hidden'>[],
  current: number,
  opts: Pick<ExportPdfDialogOptions, 'rangeMode' | 'rangeFrom' | 'rangeTo' | 'includeHidden'>,
): number[] | null {
  const count = slides.length
  let base: number[]
  if (opts.rangeMode === 'all') {
    base = slides.map((_s, i) => i)
  } else if (opts.rangeMode === 'current') {
    base = Number.isInteger(current) && current >= 0 && current < count ? [current] : []
  } else {
    const from = opts.rangeFrom
    const to = opts.rangeTo
    if (!Number.isInteger(from) || !Number.isInteger(to) || from < 1 || to > count || from > to) {
      return null
    }
    base = Array.from({ length: to - from + 1 }, (_v, k) => from - 1 + k)
  }

  const hasHidden = slides.some((s) => s.hidden)
  return base.filter((i) => (opts.includeHidden && hasHidden) || !slides[i]?.hidden)
}

export function ExportPdfDialog({
  slides,
  images,
  current,
  defaultName = 'presentation',
  onExport,
  onClose,
  setStatus,
}: ExportPdfDialogProps) {
  useEscOverlay(true)
  const [layout, setLayout] = useState<PrintLayout>('full')
  const [rangeMode, setRangeMode] = useState<ExportPdfRangeMode>('all')
  const [rangeFrom, setRangeFrom] = useState('1')
  const [rangeTo, setRangeTo] = useState(String(Math.max(1, slides.length)))
  const [includeHidden, setIncludeHidden] = useState(false)
  const [frameSlides, setFrameSlides] = useState(false)
  const [exporting, setExporting] = useState(false)
  const dialogRef = useRef<HTMLDivElement>(null)

  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === 'Escape' && !exporting) {
        e.stopPropagation()
        onClose()
      }
    }
    window.addEventListener('keydown', onKey, true)
    return () => window.removeEventListener('keydown', onKey, true)
  }, [exporting, onClose])

  const hasHidden = slides.some((s) => s.hidden)
  const frameAllowed = layout === 'full' || isHandoutLayout(layout)
  const parsedFrom = Number(rangeFrom)
  const parsedTo = Number(rangeTo)

  const selectedIndices = useMemo(
    () =>
      resolveExportPdfSlideIndices(slides, current, {
        rangeMode,
        rangeFrom: parsedFrom,
        rangeTo: parsedTo,
        includeHidden,
      }),
    [slides, current, rangeMode, parsedFrom, parsedTo, includeHidden],
  )
  const rangeInvalid = rangeMode === 'range' && selectedIndices === null
  const activeIndices = selectedIndices ?? []

  const outlineItems = useMemo<PrintOutlineItem[] | undefined>(
    () =>
      layout === 'outline'
        ? activeIndices.map((i) => ({ number: i + 1, ...outlineOf(slides[i]!) }))
        : undefined,
    [layout, activeIndices, slides],
  )
  const pageCount = printPageCount(
    activeIndices.length,
    layout,
    outlineItems
      ? { items: outlineItems, orientation: defaultPrintOrientation(layout) }
      : undefined,
  )

  const handleExport = async () => {
    if (exporting || activeIndices.length === 0) return
    const opts: ExportPdfDialogOptions = {
      layout,
      includeHidden: includeHidden && hasHidden,
      frameSlides: frameAllowed && frameSlides,
      rangeMode,
      rangeFrom: parsedFrom,
      rangeTo: parsedTo,
    }
    setExporting(true)
    try {
      if (onExport) {
        const res = await onExport(opts, activeIndices)
        if (!res || res.ok) onClose()
        else if (res.error) setStatus?.(res.error)
        return
      }
      const filePath = await window.slidesApi.pickExportPdfPath(defaultName)
      if (!filePath) return
      const pickedSlides = activeIndices.map((i) => slides[i]!)
      const first = pickedSlides[0]!
      // Loaded on demand so pure unit tests importing ExportPdfDialog never pull react-konva/canvas
      const { renderSlidesToPdfPages } = await import('../export-pages')
      const rendered = await renderSlidesToPdfPages(pickedSlides, images)
      let links: ExportPdfOp['links']
      if (layout === 'full') {
        const [linkLists, runLinkLists] = await Promise.all([
          Promise.all(activeIndices.map((i) => window.slidesApi.getSlideLinks(i))),
          Promise.all(activeIndices.map((i) => window.slidesApi.getRunLinks(i))),
        ])
        const pageOfModelIndex = new Map(
          activeIndices.map((modelIdx, pageIdx) => [modelIdx, pageIdx]),
        )
        links = collectExportPdfLinks(pickedSlides, linkLists, runLinkLists, pageOfModelIndex)
      }
      const notes =
        layout === 'notes'
          ? await Promise.all(activeIndices.map((i) => window.slidesApi.getNotes(i)))
          : undefined
      const op: ExtendedExportPdfOp = {
        filePath,
        pages: rendered.pages,
        fontCss: rendered.fontCss,
        widthPx: first.widthPx,
        heightPx: first.heightPx,
        ...(links ? { links } : {}),
        layout: opts.layout,
        includeHidden: opts.includeHidden,
        frameSlides: opts.frameSlides,
        orientation: defaultPrintOrientation(opts.layout),
        ...(notes ? { notes } : {}),
        ...(outlineItems ? { outline: outlineItems } : {}),
      }
      const res = await window.slidesApi.exportPdf(op)
      if (res.ok) onClose()
      else if (res.error) setStatus?.(res.error)
    } finally {
      setExporting(false)
    }
  }

  return (
    <div className="modal-backdrop" onClick={() => !exporting && onClose()}>
      <div
        ref={dialogRef}
        className="modal export-pdf-dialog"
        role="dialog"
        aria-modal="true"
        aria-label="Export as PDF"
        onClick={(e) => e.stopPropagation()}
      >
        <h2>Export as PDF</h2>

        <fieldset className="export-pdf-section">
          <legend>Layout</legend>
          <select
            className="export-pdf-select"
            aria-label="PDF Layout"
            data-pdf-field="layout"
            value={layout}
            onChange={(e) => setLayout(e.target.value as PrintLayout)}
          >
            {LAYOUT_OPTIONS.map(([val, label]) => (
              <option key={val} value={val}>
                {label}
              </option>
            ))}
          </select>
        </fieldset>

        <fieldset className="export-pdf-section">
          <legend>Slide Range</legend>
          <label className="export-pdf-radio">
            <input
              type="radio"
              name="pdf-range"
              value="all"
              checked={rangeMode === 'all'}
              onChange={() => setRangeMode('all')}
            />
            <span>All Slides ({slides.length})</span>
          </label>
          <label className="export-pdf-radio">
            <input
              type="radio"
              name="pdf-range"
              value="current"
              checked={rangeMode === 'current'}
              onChange={() => setRangeMode('current')}
            />
            <span>Current Slide ({current + 1})</span>
          </label>
          <label className="export-pdf-radio">
            <input
              type="radio"
              name="pdf-range"
              value="range"
              checked={rangeMode === 'range'}
              onChange={() => setRangeMode('range')}
            />
            <span>Slides</span>
          </label>
          <div className={`export-pdf-range-row${rangeInvalid ? ' invalid' : ''}`}>
            <label>
              From
              <input
                type="text"
                inputMode="numeric"
                data-pdf-field="rangeFrom"
                value={rangeFrom}
                onFocus={() => setRangeMode('range')}
                onChange={(e) => setRangeFrom(e.target.value)}
              />
            </label>
            <label>
              To
              <input
                type="text"
                inputMode="numeric"
                data-pdf-field="rangeTo"
                value={rangeTo}
                onFocus={() => setRangeMode('range')}
                onChange={(e) => setRangeTo(e.target.value)}
              />
            </label>
          </div>
        </fieldset>

        <fieldset className="export-pdf-section">
          <legend>Options</legend>
          <label className={`export-pdf-check${!hasHidden ? ' disabled' : ''}`}>
            <input
              type="checkbox"
              data-pdf-field="includeHidden"
              disabled={!hasHidden}
              checked={includeHidden && hasHidden}
              onChange={(e) => setIncludeHidden(e.target.checked)}
            />
            <span>Include Hidden Slides</span>
          </label>
          <label className={`export-pdf-check${!frameAllowed ? ' disabled' : ''}`}>
            <input
              type="checkbox"
              data-pdf-field="frameSlides"
              disabled={!frameAllowed}
              checked={frameAllowed && frameSlides}
              onChange={(e) => setFrameSlides(e.target.checked)}
            />
            <span>Frame Slides</span>
          </label>
        </fieldset>

        <div className="export-pdf-summary">
          {activeIndices.length > 0
            ? `${activeIndices.length} slide(s) across ${pageCount} PDF page(s)`
            : 'No slides selected'}
        </div>

        <div className="modal-actions">
          <button type="button" disabled={exporting} onClick={onClose}>
            Cancel
          </button>
          <button
            type="button"
            className="primary"
            disabled={exporting || activeIndices.length === 0}
            onClick={() => void handleExport()}
          >
            {exporting ? 'Exporting…' : 'Export PDF'}
          </button>
        </div>
      </div>
    </div>
  )
}
