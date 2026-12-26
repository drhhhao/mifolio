import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import type { ReactElement } from 'react'
import { usePresence, useSpringActiveGlide } from '@mifolio/ui'
import { useI18n } from '../i18n/locale'
import type { WikiGraph } from '../../shared/ipc'
import { analyzeGraph } from './graph-analysis'
import { compileGraphTheme, fillFromTheme, isDocumentDark, rgbaFromHex } from './graph-colors'
import {
  GraphEngine,
  type GraphHoverPosition,
  type GraphScope,
  type GraphSelectionSnapshot,
} from './graph-engine'

/** Direction glyph matching Canvas Style E: thick purple line for mutual, thin line + open chevron for one-way. */
function DirectionIcon({
  dir,
  color,
  width = 26,
}: {
  dir: 1 | 2 | 3
  color: string
  width?: number
}): ReactElement {
  const mid = width / 2
  if (dir === 3) {
    return (
      <svg width={width} height="14" aria-hidden="true">
        <line
          x1="2"
          y1="7"
          x2={width - 2}
          y2="7"
          stroke={color}
          strokeWidth="3.4"
          strokeLinecap="round"
        />
      </svg>
    )
  }
  const vPath =
    dir === 1
      ? `M${mid - 3},3 L${mid + 2},7 L${mid - 3},11`
      : `M${mid + 3},3 L${mid - 2},7 L${mid + 3},11`
  return (
    <svg width={width} height="14" aria-hidden="true">
      <line x1="1" y1="7" x2={width - 1} y2="7" stroke={color} strokeWidth="1.8" />
      <path
        d={vPath}
        fill="none"
        stroke="var(--surface)"
        strokeWidth="4.5"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
      <path
        d={vPath}
        fill="none"
        stroke={color}
        strokeWidth="1.9"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  )
}

function LinkIcon(): ReactElement {
  return (
    <svg
      width="10.5"
      height="10.5"
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="2.2"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      <path d="M10 13a5 5 0 0 0 7.54.54l3-3a5 5 0 0 0-7.07-7.07l-1.72 1.71" />
      <path d="M14 11a5 5 0 0 0-7.54-.54l-3 3a5 5 0 0 0 7.07 7.07l1.71-1.71" />
    </svg>
  )
}

function FolderIcon(): ReactElement {
  return (
    <svg
      width="12.5"
      height="12.5"
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.8"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      <path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z" />
    </svg>
  )
}

function ChevronIcon(): ReactElement {
  return (
    <svg
      width="11"
      height="11"
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="2.4"
      strokeLinecap="round"
      strokeLinejoin="round"
      aria-hidden="true"
    >
      <path d="m9 6 6 6-6 6" />
    </svg>
  )
}

/**
 * Interactive knowledge graph overlay (v4): zero-clutter global overview with
 * enlarged outer-edge cluster pills, high-contrast floating hover cards,
 * structured topic/folder navigator with universal shallow-root + tier sorting,
 * and Style E anti-occlusion relation inspection.
 */
export function GraphView({
  current,
  onClose,
  onOpen,
  dataState = 'open',
}: {
  current: string | null
  onClose: () => void
  onOpen: (path: string) => void
  dataState?: 'open' | 'closing'
}): ReactElement {
  const { t } = useI18n()
  const canvasRef = useRef<HTMLCanvasElement>(null)
  const stageRef = useRef<HTMLDivElement>(null)
  const legendRef = useRef<HTMLDivElement>(null)
  const hoverCardRef = useRef<HTMLDivElement>(null)
  const hoverCaretRef = useRef<HTMLDivElement>(null)
  const lastHoverPosRef = useRef<GraphHoverPosition | null>(null)
  const engineRef = useRef<GraphEngine | null>(null)
  const onOpenRef = useRef(onOpen)
  onOpenRef.current = onOpen
  const onCloseRef = useRef(onClose)
  onCloseRef.current = onClose
  const initialCurrentRef = useRef(current)
  const legendUserToggledRef = useRef(false)

  const [graph, setGraph] = useState<WikiGraph | null>(null)
  const [failed, setFailed] = useState(false)
  const [filter, setFilter] = useState('')
  const [zoomPct, setZoomPct] = useState(100)
  const [dark, setDark] = useState<boolean>(() => isDocumentDark())
  const [legendOpen, setLegendOpen] = useState(false)
  const legendOpenRef = useRef(legendOpen)
  legendOpenRef.current = legendOpen
  const [flowOn, setFlowOn] = useState(true)
  const [selection, setSelection] = useState<GraphSelectionSnapshot | null>(null)
  const [hoveredIdx, setHoveredIdx] = useState(-1)
  const [showAllIndirect, setShowAllIndirect] = useState(false)

  // Right-sidebar navigator state
  const [navTab, setNavTab] = useState<'group' | 'folder'>('group')
  const [activeGroup, setActiveGroup] = useState(-1)
  const [activeFolder, setActiveFolder] = useState<string | null>(null)
  const [expandedTiers, setExpandedTiers] = useState<ReadonlySet<string>>(() => new Set())
  const segTrackRef = useRef<HTMLDivElement>(null)
  const segIndicatorRef = useRef<HTMLSpanElement>(null)

  const findSegBtn = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const items = container.querySelectorAll<HTMLElement>('.graph-seg-btn[data-seg-key]')
    for (const el of items) {
      if (el.dataset.segKey === key) return el
    }
    return null
  }, [])

  const positionHoverCard = useCallback((pos: GraphHoverPosition | null): void => {
    lastHoverPosRef.current = pos
    const card = hoverCardRef.current
    const stage = stageRef.current
    if (!card || !stage) return
    if (!pos) {
      card.dataset.visible = 'false'
      return
    }
    const wasVisible = card.dataset.visible === 'true'
    const sw = stage.clientWidth
    const sh = stage.clientHeight
    const cw = card.offsetWidth || 240
    const ch = card.offsetHeight || 72
    const flipBelow = pos.y - pos.radius - 18 - ch < 16
    const left = Math.max(14, Math.min(sw - cw - 14, Math.round(pos.x - cw / 2)))
    const top = Math.max(
      14,
      Math.min(
        sh - ch - 14,
        flipBelow ? Math.round(pos.y + pos.radius + 16) : Math.round(pos.y - pos.radius - 16 - ch),
      ),
    )
    card.classList.toggle('is-tracking', wasVisible)
    card.dataset.placement = flipBelow ? 'bottom' : 'top'
    card.style.left = `${left}px`
    card.style.top = `${top}px`
    card.dataset.visible = 'true'
    const caret = hoverCaretRef.current
    if (caret) {
      caret.className = `graph-hc-caret ${flipBelow ? 'is-top' : 'is-bottom'}`
      const cx = Math.max(16, Math.min(cw - 24, Math.round(pos.x - left - 5)))
      caret.style.left = `${cx}px`
    }
  }, [])

  useEffect(() => {
    let cancelled = false
    if (typeof window.markdownApi?.wikiGraph !== 'function') {
      setGraph({ nodes: [], edges: [], truncated: false, totalNotes: 0 })
      return
    }
    window.markdownApi
      .wikiGraph()
      .then((g) => {
        if (!cancelled) setGraph(g)
      })
      .catch(() => {
        if (!cancelled) setFailed(true)
      })
    return () => {
      cancelled = true
    }
  }, [])

  useEffect(() => {
    const sync = (): void => setDark(isDocumentDark())
    const observer = new MutationObserver(sync)
    observer.observe(document.documentElement, {
      attributes: true,
      attributeFilter: ['data-theme'],
    })
    const mql =
      typeof window.matchMedia === 'function'
        ? window.matchMedia('(prefers-color-scheme: dark)')
        : null
    mql?.addEventListener('change', sync)
    return () => {
      observer.disconnect()
      mql?.removeEventListener('change', sync)
    }
  }, [])

  const model = useMemo(() => (graph ? analyzeGraph(graph) : null), [graph])
  const compiledTheme = useMemo(() => compileGraphTheme(dark), [dark])

  // Boot the Canvas 2D physics engine whenever the analyzed graph changes
  useEffect(() => {
    const canvas = canvasRef.current
    const stage = stageRef.current
    if (!canvas || !stage || !model || model.n === 0) {
      engineRef.current = null
      return
    }

    let engine: GraphEngine | null = null
    const bootOrResize = (): void => {
      const rw = stage.clientWidth
      const rh = stage.clientHeight
      if (rw <= 0 || rh <= 0) return
      if (!engine) {
        engine = new GraphEngine(
          canvas,
          model,
          {
            width: rw,
            height: rh,
            dark: isDocumentDark(),
            initialFocusPath: initialCurrentRef.current,
            flowOn: true,
          },
          {
            onSelectionChange: (snap) => {
              setSelection(snap)
              setShowAllIndirect(false)
              if (!legendUserToggledRef.current) {
                setLegendOpen(snap !== null)
              }
            },
            onHoverChange: (idx) => setHoveredIdx(idx),
            onHoverPosition: (pos) => positionHoverCard(pos),
            onZoomChange: (pct) => setZoomPct(pct),
            onOpenNode: (path) => onOpenRef.current(path),
            onClusterPillClick: (commIdx) => {
              setNavTab('group')
              setActiveFolder(null)
              setExpandedTiers(new Set())
              setActiveGroup((prev) => (prev === commIdx ? -1 : commIdx))
            },
            onClearScope: () => {
              setActiveGroup(-1)
              setActiveFolder(null)
              setExpandedTiers(new Set())
            },
          },
        )
        engineRef.current = engine
        const el = legendRef.current
        engine.setLegendRect(el?.offsetWidth ?? 228, el?.offsetHeight ?? 200, legendOpenRef.current)
      } else {
        engine.resize(rw, rh)
      }
    }

    bootOrResize()
    const ro = typeof ResizeObserver === 'function' ? new ResizeObserver(bootOrResize) : null
    ro?.observe(stage)
    window.addEventListener('resize', bootOrResize)

    return () => {
      ro?.disconnect()
      window.removeEventListener('resize', bootOrResize)
      if (engine) {
        engine.dispose()
        if (engineRef.current === engine) engineRef.current = null
      }
    }
  }, [model, positionHoverCard])

  useEffect(() => {
    engineRef.current?.setDark(dark)
  }, [dark])

  useEffect(() => {
    engineRef.current?.setFilter(filter)
  }, [filter])

  useEffect(() => {
    engineRef.current?.setFlowEnabled(flowOn)
  }, [flowOn])

  useEffect(() => {
    const scope: GraphScope =
      navTab === 'group' && activeGroup >= 0
        ? { kind: 'group', group: activeGroup }
        : navTab === 'folder' && activeFolder !== null
          ? { kind: 'folder', folderKey: activeFolder }
          : { kind: 'none' }
    engineRef.current?.setActiveScope(scope)
  }, [navTab, activeGroup, activeFolder])

  useEffect(() => {
    const el = legendRef.current
    engineRef.current?.setLegendRect(el?.offsetWidth ?? 228, el?.offsetHeight ?? 200, legendOpen)
  }, [legendOpen, selection])

  useLayoutEffect(() => {
    if (hoveredIdx >= 0 && lastHoverPosRef.current?.index === hoveredIdx) {
      positionHoverCard(lastHoverPosRef.current)
    } else if (hoveredIdx < 0) {
      positionHoverCard(null)
    }
  }, [hoveredIdx, positionHoverCard])

  // Mark <html> so the native drag strip yields to header clicks (mifolio#2134).
  // Escape clears selection first when a node is focused, and closes when idle.
  useEffect(() => {
    document.documentElement.classList.add('markdown-graph-open')
    const onKey = (e: KeyboardEvent): void => {
      if (e.key !== 'Escape' || dataState === 'closing') return
      const engine = engineRef.current
      if (engine && engine.getFocus() >= 0) {
        engine.select(-1)
      } else {
        onCloseRef.current()
      }
    }
    window.addEventListener('keydown', onKey)
    return () => {
      document.documentElement.classList.remove('markdown-graph-open')
      window.removeEventListener('keydown', onKey)
    }
  }, [dataState])

  const zoomBy = useCallback((factor: number): void => {
    engineRef.current?.zoomBy(factor)
  }, [])

  const fitView = useCallback((): void => {
    engineRef.current?.fitView()
  }, [])

  const toggleLegend = useCallback((open: boolean): void => {
    legendUserToggledRef.current = true
    setLegendOpen(open)
  }, [])

  const expandTierKey = useCallback((key: string): void => {
    setExpandedTiers((prev) => {
      const next = new Set(prev)
      next.add(key)
      return next
    })
  }, [])

  const hasCanvas = !failed && model !== null && model.n > 0
  const legendPresence = usePresence(hasCanvas && legendOpen)
  const legendPillPresence = usePresence(hasCanvas && !legendOpen)
  const pal = compiledTheme.palette.pal
  const arw = compiledTheme.palette.arw
  const filterNorm = filter.trim().toLowerCase()

  const matchesFilter = (i: number): boolean => {
    if (!filterNorm || !model) return true
    return (
      model.names[i]!.toLowerCase().includes(filterNorm) ||
      model.folders[i]!.toLowerCase().includes(filterNorm)
    )
  }

  const hiddenSummary = !model
    ? ''
    : model.hiddenHubs > 0 && model.hiddenOrphans > 0
      ? t('graphHiddenBoth', { hubs: model.hiddenHubs, orphans: model.hiddenOrphans })
      : model.hiddenHubs > 0
        ? t('graphHiddenHubs', { hubs: model.hiddenHubs })
        : model.hiddenOrphans > 0
          ? t('graphHiddenOrphans', { orphans: model.hiddenOrphans })
          : ''

  const focusIdx = selection?.focus ?? -1
  const navVisible = hasCanvas && model !== null && !(selection !== null && focusIdx >= 0)

  useSpringActiveGlide({
    containerRef: segTrackRef,
    indicatorRef: segIndicatorRef,
    activeKey: navVisible ? navTab : null,
    findElement: findSegBtn,
    axis: 'x',
    preset: 'segmented',
    glidingClass: 'is-seg-gliding',
  })
  const maxIndirectInitial = selection ? Math.max(8, 18 - selection.direct.length) : 0
  const visibleIndirect = selection
    ? showAllIndirect
      ? selection.indirect
      : selection.indirect.slice(0, maxIndirectInitial)
    : []
  const hiddenIndirectCount = selection
    ? Math.max(0, selection.indirect.length - visibleIndirect.length)
    : 0

  const maxGroupSize =
    model && model.communities.length > 0 ? Math.max(...model.communities.map((c) => c.size)) : 1

  const renderTieredDocs = (
    docs: readonly number[],
    opts: {
      scopeKey: string
      showFolderSub: boolean
      showCommDot: boolean
      limits: readonly [number, number, number]
      tight: boolean
    },
  ): ReactElement[] => {
    if (!model) return []
    const t0 = docs.filter((i) => model.tier[i] === 0)
    const t1 = docs.filter((i) => model.tier[i] === 1)
    const t2 = docs.filter((i) => model.tier[i] === 2)
    const hasMultipleTiers = (t1.length > 0 || t2.length > 0) && docs.length > 0

    const tiers = [
      { id: 0 as const, label: t('graphTierFormal'), right: t('graphColLinks'), items: t0 },
      { id: 1 as const, label: t('graphTierProcess'), right: t('graphColDate'), items: t1 },
      { id: 2 as const, label: t('graphTierArchive'), right: t('graphColDate'), items: t2 },
    ]

    const out: ReactElement[] = []
    let shownLinksCol = false
    for (const tierGroup of tiers) {
      if (tierGroup.items.length === 0) continue
      const tKey = `${opts.scopeKey}:${tierGroup.id}`
      const isExp = expandedTiers.has(tKey)
      const lim = isExp ? tierGroup.items.length : opts.limits[tierGroup.id]
      const slice = tierGroup.items.slice(0, lim)
      const rightHint = !shownLinksCol ? t('graphColLinks') : tierGroup.right
      shownLinksCol = true

      out.push(
        <div key={`hd-${tKey}`} className="graph-tier-hd">
          <span>
            {hasMultipleTiers
              ? `${tierGroup.label} · ${tierGroup.items.length}`
              : t('graphDocCount', { count: tierGroup.items.length })}
          </span>
          <em>{rightHint}</em>
        </div>,
      )

      for (const idx of slice) {
        const isArchive = tierGroup.id === 2
        const isProc = tierGroup.id === 1
        const color = pal[model.comm[idx]! % pal.length]!
        const folderSub = model.cleanFolders[idx] || t('graphRootFolder')
        const tag = isArchive ? (
          <span className="graph-tier-tag is-old">{t('graphTagArchive')}</span>
        ) : isProc ? (
          <span className="graph-tier-tag is-proc">{t('graphTagProcess')}</span>
        ) : null

        out.push(
          <button
            key={`doc-${opts.scopeKey}-${idx}`}
            type="button"
            className={`graph-doc-row${opts.tight ? ' is-tight' : ''}${isArchive ? ' is-archive' : ''}${hoveredIdx === idx ? ' is-hov' : ''}`}
            onMouseEnter={() => engineRef.current?.setHoverFromSidebar(idx)}
            onMouseLeave={() => engineRef.current?.setHoverFromSidebar(-1)}
            onClick={() => engineRef.current?.select(idx)}
            onDoubleClick={() => onOpen(model.paths[idx]!)}
          >
            {opts.showCommDot && (
              <span className="graph-doc-dot" style={{ backgroundColor: color }} />
            )}
            <span className="graph-doc-main">
              <span className="graph-doc-title-line">
                <span className="graph-doc-title" title={model.names[idx]}>
                  {model.names[idx]}
                </span>
                {opts.tight && !opts.showFolderSub && tag}
              </span>
              {!opts.tight && (opts.showFolderSub || tag) && (
                <span className="graph-doc-sub">
                  {tag}
                  {opts.showFolderSub && <span>{folderSub}</span>}
                </span>
              )}
            </span>
            <span
              className="graph-link-cnt"
              title={t('graphLinkCount', { count: model.deg[idx]! })}
            >
              <LinkIcon />
              <span>{model.deg[idx]}</span>
            </span>
          </button>,
        )
      }

      if (tierGroup.items.length > lim) {
        out.push(
          <button
            key={`more-${tKey}`}
            type="button"
            className="graph-acc-more"
            onClick={() => expandTierKey(tKey)}
          >
            {t('graphExpandRest', { count: tierGroup.items.length - lim })}
          </button>,
        )
      }
    }
    return out
  }

  const showHoverCard = hasCanvas && model && hoveredIdx >= 0 && hoveredIdx !== focusIdx
  const lastHoverIdxRef = useRef(-1)
  if (showHoverCard) lastHoverIdxRef.current = hoveredIdx
  const renderedHoverIdx =
    hasCanvas && model && lastHoverIdxRef.current >= 0 && lastHoverIdxRef.current < model.n
      ? lastHoverIdxRef.current
      : -1
  const hoverTier = renderedHoverIdx >= 0 && model ? model.tier[renderedHoverIdx] : 0

  return (
    <div
      className="graph-overlay"
      data-state={dataState}
      aria-hidden={dataState === 'closing' || undefined}
      role="dialog"
      aria-label={t('graph')}
    >
      <div className="graph-head">
        <div className="graph-head-left">
          <span className="graph-title">{t('graph')}</span>
          {graph !== null && <span className="md-count-chip">{graph.nodes.length}</span>}
          {hasCanvas && model && model.communities.length > 0 && (
            <span className="graph-head-sub">
              {t('graphHeadGroups', { count: model.communities.length })}
            </span>
          )}
          {graph?.truncated === true && (
            <span className="graph-truncated">
              {t('graphTruncated', { shown: graph.nodes.length, total: graph.totalNotes })}
            </span>
          )}
        </div>
        <button
          type="button"
          className="graph-close"
          aria-label={t('graphClose')}
          onClick={onClose}
        >
          ✕
        </button>
      </div>

      <div className="graph-body">
        <div className="graph-stage" ref={stageRef}>
          {hasCanvas && (
            <div className="graph-hud-search">
              <svg
                width="12"
                height="12"
                viewBox="0 0 24 24"
                fill="none"
                stroke="currentColor"
                strokeWidth="1.9"
                aria-hidden="true"
              >
                <circle cx="11" cy="11" r="7" />
                <path d="m20 20-3.5-3.5" />
              </svg>
              <input
                type="text"
                className="graph-hud-input"
                value={filter}
                placeholder={t('graphFilterPlaceholder')}
                aria-label={t('graphFilterPlaceholder')}
                onChange={(e) => setFilter(e.target.value)}
              />
            </div>
          )}

          {failed || (graph !== null && graph.nodes.length === 0) ? (
            <div className="graph-empty">{failed ? t('slashNoResults') : t('graphEmpty')}</div>
          ) : graph !== null ? (
            <canvas ref={canvasRef} className="graph-canvas" />
          ) : null}

          {/* High-contrast floating hover card anchored to hovered node screen coordinates */}
          <div
            ref={hoverCardRef}
            className="graph-hover-card"
            data-visible={showHoverCard ? 'true' : 'false'}
            aria-hidden={!showHoverCard}
          >
            {renderedHoverIdx >= 0 && model && (
              <>
                <div className="graph-hc-title-row">
                  <span
                    className="graph-hc-dot"
                    style={{ backgroundColor: pal[model.comm[renderedHoverIdx]! % pal.length] }}
                  />
                  <span className="graph-hc-name">{model.names[renderedHoverIdx]}</span>
                  {hoverTier === 2 && (
                    <span className="graph-tier-tag is-old">{t('graphTagArchive')}</span>
                  )}
                  {hoverTier === 1 && (
                    <span className="graph-tier-tag is-proc">{t('graphTagProcess')}</span>
                  )}
                </div>
                <div className="graph-hc-meta">
                  <span className="graph-hc-folder">
                    <FolderIcon />
                    <span>{model.shortFolders[renderedHoverIdx] || t('graphRootFolder')}</span>
                  </span>
                  <span className="graph-hc-badge">
                    <LinkIcon />
                    <span>{t('graphLinkCount', { count: model.deg[renderedHoverIdx]! })}</span>
                  </span>
                </div>
                <div ref={hoverCaretRef} className="graph-hc-caret is-bottom" />
              </>
            )}
          </div>

          {legendPresence.present && (
            <div
              className="graph-legend ui-motion-pop"
              data-origin="bottom-left"
              data-state={legendPresence.dataState}
              aria-hidden={legendPresence.closing || undefined}
              ref={legendRef}
            >
              <div className="graph-legend-head">
                <span>{t('graphLegendShow')}</span>
                <button
                  type="button"
                  className="graph-legend-close"
                  aria-label={t('graphLegendClose')}
                  onClick={() => toggleLegend(false)}
                >
                  ✕
                </button>
              </div>
              <div className="graph-legend-row">
                <svg width="26" height="16" aria-hidden="true">
                  <circle cx="4" cy="10" r="3" fill={fillFromTheme(compiledTheme, 0, 0.55)} />
                  <circle cx="17" cy="8" r="7" fill={fillFromTheme(compiledTheme, 0, 0.55)} />
                </svg>
                <span>{t('graphLegendSize')}</span>
              </div>
              <div className="graph-legend-row">
                <svg width="26" height="16" aria-hidden="true">
                  {pal.map((p, idx) => (
                    <circle key={p} cx={3 + (idx % 3) * 10} cy={idx < 3 ? 4 : 12} r="3" fill={p} />
                  ))}
                </svg>
                <span>{t('graphLegendColor')}</span>
              </div>
              <div className="graph-legend-row">
                <svg width="26" height="16" aria-hidden="true">
                  <defs>
                    <linearGradient id="graph-depth-grad">
                      <stop offset="0" stopColor={fillFromTheme(compiledTheme, 0, 0.14)} />
                      <stop offset="1" stopColor={pal[0]} />
                    </linearGradient>
                  </defs>
                  <rect x="0" y="4" width="26" height="8" rx="4" fill="url(#graph-depth-grad)" />
                </svg>
                <span>{selection ? t('graphLegendDepthRelated') : t('graphLegendDepthCore')}</span>
              </div>
              {selection && (
                <>
                  <div className="graph-legend-row">
                    <DirectionIcon dir={1} color={arw[1]} />
                    <span>{t('graphLegendOut')}</span>
                  </div>
                  <div className="graph-legend-row">
                    <DirectionIcon dir={2} color={arw[2]} />
                    <span>{t('graphLegendIn')}</span>
                  </div>
                  <div className="graph-legend-row">
                    <DirectionIcon dir={3} color={arw[3]} />
                    <span>{t('graphLegendMutual')}</span>
                  </div>
                  <div className="graph-legend-row">
                    <svg width="26" height="16" aria-hidden="true">
                      <line
                        x1="1"
                        y1="8"
                        x2="25"
                        y2="8"
                        stroke={compiledTheme.palette.text3}
                        strokeWidth="1.4"
                      />
                      <circle cx="9" cy="8" r="2.4" fill={compiledTheme.palette.text2} />
                      <circle cx="19" cy="8" r="2.4" fill={compiledTheme.palette.text2} />
                    </svg>
                    <span>{t('graphLegendFlow')}</span>
                    <button
                      type="button"
                      role="switch"
                      aria-checked={flowOn}
                      aria-label={t('graphLegendFlow')}
                      className={`graph-switch${flowOn ? ' is-on' : ''}`}
                      onClick={() => setFlowOn((v) => !v)}
                    />
                  </div>
                </>
              )}
              {hiddenSummary && <div className="graph-legend-foot">{hiddenSummary}</div>}
            </div>
          )}

          {legendPillPresence.present && (
            <button
              type="button"
              className="graph-legend-pill ui-motion-pop"
              data-origin="bottom-left"
              data-state={legendPillPresence.dataState}
              aria-hidden={legendPillPresence.closing || undefined}
              onClick={() => toggleLegend(true)}
            >
              <svg
                width="13"
                height="13"
                viewBox="0 0 24 24"
                fill="none"
                stroke="currentColor"
                strokeWidth="2"
                aria-hidden="true"
              >
                <circle cx="6" cy="7" r="2.2" />
                <circle cx="18" cy="7" r="2.2" />
                <circle cx="12" cy="17" r="2.8" />
                <path d="M8 8.3 10.6 14.5M16 8.3 13.4 14.5" />
              </svg>
              <span>{t('graphLegendShow')}</span>
            </button>
          )}

          {hasCanvas && (
            <div className="graph-hud-zoom">
              <button
                type="button"
                className="graph-hud-btn"
                aria-label={t('zoomOut')}
                onClick={() => zoomBy(1 / 1.2)}
              >
                −
              </button>
              <span className="graph-hud-pct">{zoomPct}%</span>
              <button
                type="button"
                className="graph-hud-btn"
                aria-label={t('zoomIn')}
                onClick={() => zoomBy(1.2)}
              >
                +
              </button>
              <span className="graph-hud-sep" aria-hidden="true" />
              <button type="button" className="graph-hud-fit" onClick={fitView}>
                {t('graphFit')}
              </button>
            </div>
          )}
        </div>

        {hasCanvas && model && (
          <aside className="graph-side">
            {selection !== null && focusIdx >= 0 ? (
              <>
                <div className="graph-det-bar">
                  <button
                    type="button"
                    className="graph-back-btn"
                    onClick={() => engineRef.current?.select(-1)}
                  >
                    <svg
                      width="14"
                      height="14"
                      viewBox="0 0 24 24"
                      fill="none"
                      stroke="currentColor"
                      strokeWidth="2"
                      strokeLinecap="round"
                      strokeLinejoin="round"
                      aria-hidden="true"
                    >
                      <path d="M19 12H5" />
                      <path d="m12 19-7-7 7-7" />
                    </svg>
                    <span>
                      {navTab === 'group' && activeGroup >= 0 && model.communities[activeGroup]
                        ? model.communities[activeGroup]!.name
                        : t('graphBackAll')}
                    </span>
                  </button>
                  {model.communities[model.comm[focusIdx]!] && (
                    <button
                      type="button"
                      className="graph-grp-tag"
                      onClick={() => {
                        const c = model.comm[focusIdx]!
                        setNavTab('group')
                        setActiveFolder(null)
                        setActiveGroup(c)
                        engineRef.current?.select(-1)
                      }}
                    >
                      <i
                        style={{
                          backgroundColor: pal[model.comm[focusIdx]! % pal.length],
                        }}
                      />
                      <span>{model.communities[model.comm[focusIdx]!]!.name}</span>
                    </button>
                  )}
                </div>

                <div className="graph-det-body">
                  <div className="graph-side-title">{model.names[focusIdx]}</div>

                  {model.folders[focusIdx] && (
                    <div className="graph-side-path" title={model.folders[focusIdx]}>
                      <FolderIcon />
                      <span className="graph-side-path-text">{model.folders[focusIdx]}</span>
                    </div>
                  )}

                  <div className="graph-side-actions">
                    <button
                      type="button"
                      className="graph-open-btn"
                      onClick={() => onOpen(model.paths[focusIdx]!)}
                    >
                      <svg
                        width="13"
                        height="13"
                        viewBox="0 0 24 24"
                        fill="none"
                        stroke="currentColor"
                        strokeWidth="1.9"
                        strokeLinecap="round"
                        strokeLinejoin="round"
                        aria-hidden="true"
                      >
                        <path d="M14 4h6v6M20 4l-9 9M18 14v5a1 1 0 0 1-1 1H5a1 1 0 0 1-1-1V7a1 1 0 0 1 1-1h5" />
                      </svg>
                      <span>{t('graphOpenNote')}</span>
                    </button>
                  </div>

                  <div className="graph-side-stats">
                    <span>
                      <b>{selection.direct.length}</b>
                      {t('graphStatDirect')}
                    </span>
                    <span>
                      <b>{selection.indirect.length}</b>
                      {t('graphStatIndirect')}
                    </span>
                    <span>
                      <b>{selection.touchedCommunities}</b>
                      {t('graphStatGroups')}
                    </span>
                  </div>

                  {selection.direct.length > 0 && (
                    <>
                      <div className="graph-side-sec">
                        <span>{t('graphDirectLinks')}</span>
                        <em>{t('graphByStrength')}</em>
                      </div>
                      {selection.direct.map((item) => {
                        const color = pal[model.comm[item.index]! % pal.length]!
                        const pct = Math.max(8, Math.round(100 * Math.pow(item.score, 0.6)))
                        return (
                          <button
                            key={item.index}
                            type="button"
                            className={`graph-side-row${hoveredIdx === item.index ? ' is-hov' : ''}`}
                            onMouseEnter={() => engineRef.current?.setHoverFromSidebar(item.index)}
                            onMouseLeave={() => engineRef.current?.setHoverFromSidebar(-1)}
                            onClick={() => engineRef.current?.select(item.index)}
                            onDoubleClick={() => onOpen(model.paths[item.index]!)}
                          >
                            <span className="graph-side-dot" style={{ backgroundColor: color }} />
                            <span className="graph-side-name" title={model.names[item.index]}>
                              {model.names[item.index]}
                            </span>
                            <span className="graph-side-dir">
                              <DirectionIcon
                                dir={item.dir as 1 | 2 | 3}
                                color={arw[item.dir as 1 | 2 | 3]}
                                width={16}
                              />
                            </span>
                            <span className="graph-side-bar">
                              <i style={{ width: `${pct}%`, backgroundColor: color }} />
                            </span>
                          </button>
                        )
                      })}
                    </>
                  )}

                  {selection.indirect.length > 0 && (
                    <>
                      <div className="graph-side-sec">
                        <span>{t('graphIndirectLinks')}</span>
                        <em>{t('graphSharedLinks')}</em>
                      </div>
                      {visibleIndirect.map((item) => {
                        const color = pal[model.comm[item.index]! % pal.length]!
                        const pct = Math.max(8, Math.round(100 * Math.pow(item.score, 0.6)))
                        return (
                          <button
                            key={item.index}
                            type="button"
                            className={`graph-side-row${hoveredIdx === item.index ? ' is-hov' : ''}`}
                            onMouseEnter={() => engineRef.current?.setHoverFromSidebar(item.index)}
                            onMouseLeave={() => engineRef.current?.setHoverFromSidebar(-1)}
                            onClick={() => engineRef.current?.select(item.index)}
                            onDoubleClick={() => onOpen(model.paths[item.index]!)}
                          >
                            <span className="graph-side-dot" style={{ backgroundColor: color }} />
                            <span className="graph-side-name" title={model.names[item.index]}>
                              {model.names[item.index]}
                            </span>
                            <span className="graph-side-bar">
                              <i style={{ width: `${pct}%`, backgroundColor: color }} />
                            </span>
                          </button>
                        )
                      })}
                      {hiddenIndirectCount > 0 && (
                        <button
                          type="button"
                          className="graph-side-more"
                          onClick={() => setShowAllIndirect(true)}
                        >
                          {t('graphMoreCount', { count: hiddenIndirectCount })}
                        </button>
                      )}
                    </>
                  )}
                </div>
              </>
            ) : (
              <>
                <div className="graph-nav-head">
                  <div className="graph-seg" role="tablist" ref={segTrackRef}>
                    <span
                      className="graph-seg-indicator"
                      ref={segIndicatorRef}
                      aria-hidden="true"
                    />
                    <button
                      type="button"
                      role="tab"
                      data-seg-key="group"
                      aria-selected={navTab === 'group'}
                      className={`graph-seg-btn${navTab === 'group' ? ' is-on' : ''}`}
                      onClick={() => {
                        setNavTab('group')
                        setActiveFolder(null)
                        setExpandedTiers(new Set())
                      }}
                    >
                      <span>{t('graphTabGroup')}</span>
                      <em>{model.communities.length}</em>
                    </button>
                    <button
                      type="button"
                      role="tab"
                      data-seg-key="folder"
                      aria-selected={navTab === 'folder'}
                      className={`graph-seg-btn${navTab === 'folder' ? ' is-on' : ''}`}
                      onClick={() => {
                        setNavTab('folder')
                        setActiveGroup(-1)
                        setExpandedTiers(new Set())
                      }}
                    >
                      <span>{t('graphTabFolder')}</span>
                      <em>{model.totalFolders}</em>
                    </button>
                  </div>
                </div>

                <div className="graph-side-scroll">
                  {navTab === 'group' ? (
                    <>
                      {model.communities.map((c) => {
                        const filtered = c.nodes.filter(matchesFilter)
                        const isOpen = activeGroup === c.id
                        const hue = pal[c.id % pal.length]!
                        const pct = Math.max(12, Math.round((c.size / maxGroupSize) * 100))
                        return (
                          <div key={c.id} className={`graph-acc${isOpen ? ' is-open' : ''}`}>
                            <button
                              type="button"
                              className="graph-acc-h"
                              aria-expanded={isOpen}
                              onClick={() => {
                                setExpandedTiers(new Set())
                                setActiveGroup((prev) => (prev === c.id ? -1 : c.id))
                              }}
                            >
                              <span className="graph-acc-chev">
                                <ChevronIcon />
                              </span>
                              <span className="graph-acc-dot" style={{ backgroundColor: hue }} />
                              <span className="graph-acc-nm" title={c.name}>
                                {c.name}
                              </span>
                              <span className="graph-acc-bar">
                                <i style={{ width: `${pct}%`, backgroundColor: hue }} />
                              </span>
                              <span className="graph-acc-cnt">
                                {t('graphDocCount', { count: filtered.length })}
                              </span>
                            </button>
                            <div
                              className={`md-acc-collapse${isOpen ? ' is-open' : ''}`}
                              aria-hidden={!isOpen}
                            >
                              <div className="md-acc-collapse-inner">
                                <div
                                  className="graph-acc-list"
                                  style={{
                                    borderInlineStartColor: rgbaFromHex(hue, dark ? 0.4 : 0.34),
                                  }}
                                >
                                  {renderTieredDocs(filtered, {
                                    scopeKey: `g${c.id}`,
                                    showFolderSub: true,
                                    showCommDot: false,
                                    limits: [6, 2, 2],
                                    tight: false,
                                  })}
                                </div>
                              </div>
                            </div>
                          </div>
                        )
                      })}

                      {activeGroup < 0 && (
                        <>
                          <div className="graph-core-sec">
                            <span>{t('graphCoreDocs')}</span>
                            <em>{t('graphColLinks')}</em>
                          </div>
                          {model.coreDocs.filter(matchesFilter).map((idx) => {
                            const cId = model.comm[idx]!
                            const hue = pal[cId % pal.length]!
                            const commName = model.communities[cId]?.name ?? ''
                            const cleanFld = model.cleanFolders[idx] || t('graphRootFolder')
                            return (
                              <button
                                key={`core-${idx}`}
                                type="button"
                                className={`graph-doc-row${hoveredIdx === idx ? ' is-hov' : ''}`}
                                onMouseEnter={() => engineRef.current?.setHoverFromSidebar(idx)}
                                onMouseLeave={() => engineRef.current?.setHoverFromSidebar(-1)}
                                onClick={() => engineRef.current?.select(idx)}
                                onDoubleClick={() => onOpen(model.paths[idx]!)}
                              >
                                <span className="graph-doc-dot" style={{ backgroundColor: hue }} />
                                <span className="graph-doc-main">
                                  <span className="graph-doc-title" title={model.names[idx]}>
                                    {model.names[idx]}
                                  </span>
                                  <span className="graph-doc-sub">
                                    {commName && cleanFld !== commName
                                      ? `${commName} · ${cleanFld}`
                                      : commName || cleanFld}
                                  </span>
                                </span>
                                <span
                                  className="graph-link-cnt"
                                  title={t('graphLinkCount', { count: model.deg[idx]! })}
                                >
                                  <LinkIcon />
                                  <span>{model.deg[idx]}</span>
                                </span>
                              </button>
                            )
                          })}
                        </>
                      )}
                    </>
                  ) : (
                    model.folderSections.map((sec) => {
                      const visibleItems = sec.items
                        .map((item) => ({ item, docs: item.nodes.filter(matchesFilter) }))
                        .filter(({ docs }) => !filterNorm || docs.length > 0)
                      if (visibleItems.length === 0) return null
                      const secLabel = sec.top || t('graphRootFolder')
                      const secTotal = visibleItems.reduce((acc, x) => acc + x.docs.length, 0)
                      return (
                        <div key={`fsec-${sec.top}`}>
                          <div className="graph-f-sec">
                            <span>{secLabel}</span>
                            <em>{t('graphDocCount', { count: secTotal })}</em>
                          </div>
                          {visibleItems.map(({ item, docs }) => {
                            const isOpen = activeFolder === item.key
                            const itemLabel = item.label || t('graphRootFolder')
                            return (
                              <div
                                key={`fitem-${item.key}`}
                                className={`graph-acc${isOpen ? ' is-open' : ''}`}
                              >
                                <button
                                  type="button"
                                  className="graph-acc-h is-compact"
                                  aria-expanded={isOpen}
                                  onClick={() => {
                                    setExpandedTiers(new Set())
                                    setActiveFolder((prev) => (prev === item.key ? null : item.key))
                                  }}
                                >
                                  <span className="graph-acc-chev">
                                    <ChevronIcon />
                                  </span>
                                  <span className="graph-f-icon">
                                    <FolderIcon />
                                  </span>
                                  <span className="graph-acc-nm" title={itemLabel}>
                                    {itemLabel}
                                  </span>
                                  <span className="graph-f-dots">
                                    {item.topComms.map((cid) => (
                                      <i
                                        key={cid}
                                        style={{ backgroundColor: pal[cid % pal.length] }}
                                      />
                                    ))}
                                  </span>
                                  <span className="graph-acc-cnt">
                                    {t('graphDocCount', { count: docs.length })}
                                  </span>
                                </button>
                                <div
                                  className={`md-acc-collapse${isOpen ? ' is-open' : ''}`}
                                  aria-hidden={!isOpen}
                                >
                                  <div className="md-acc-collapse-inner">
                                    <div className="graph-acc-list">
                                      {renderTieredDocs(docs, {
                                        scopeKey: `f:${item.key}`,
                                        showFolderSub: false,
                                        showCommDot: true,
                                        limits: [4, 2, 2],
                                        tight: true,
                                      })}
                                    </div>
                                  </div>
                                </div>
                              </div>
                            )
                          })}
                        </div>
                      )
                    })
                  )}
                </div>

                <div className="graph-side-foot">
                  <span>{t('graphFootHint')}</span>
                  <b>{t('graphDocCount', { count: model.n })}</b>
                </div>
              </>
            )}
          </aside>
        )}
      </div>
    </div>
  )
}
