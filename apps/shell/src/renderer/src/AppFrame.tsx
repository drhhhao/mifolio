import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import type { CSSProperties, TransitionEvent } from 'react'
import { isRtlLang } from '@mifolio/i18n'
import type { ExternalSyncSnapshot } from '../../shared/external-sync-api'
import {
  DEFAULT_SIDEBAR_STATE,
  SIDEBAR_EASING,
  computeSidebarTotalWidth,
  sidebarTransitionDurationMs,
} from '../../shared/sidebar-api'
import type { SidebarState } from '../../shared/sidebar-api'
import type { TabSummary } from '../../shared/tabs-api'
import { CrashRecoveryBanner } from './CrashRecoveryBanner'
import { Home } from './Home'
import { useI18n } from './locale'
import { ExternalSyncBanner } from './sidebar/ExternalSyncBanner'
import { WorkspaceSidebar } from './sidebar/WorkspaceSidebar'
import { TabBar } from './TabBar'

interface AppFrameProps {
  /** optional legacy prop kept for compatibility */
  initialOnboardingSeen?: boolean
}

const EMPTY_EXTERNAL_SYNC: ExternalSyncSnapshot = {
  activeBanner: null,
  pulses: [],
  conflictTabIds: [],
  recentlyReloadedTabIds: [],
}

function queryReducedMotion(): boolean {
  return (
    typeof window !== 'undefined' &&
    typeof window.matchMedia === 'function' &&
    window.matchMedia('(prefers-reduced-motion: reduce)').matches
  )
}

export function AppFrame(_props: AppFrameProps = {}) {
  const { lang } = useI18n()
  const rtl = isRtlLang(lang)
  const [tabs, setTabs] = useState<TabSummary[]>([])
  const [homeActive, setHomeActive] = useState(true)
  const [activeFilePath, setActiveFilePath] = useState<string | undefined>(undefined)
  const [sidebarState, setSidebarState] = useState<SidebarState>(DEFAULT_SIDEBAR_STATE)
  const [committedInsetOpen, setCommittedInsetOpen] = useState<boolean>(DEFAULT_SIDEBAR_STATE.open)
  const [sidebarResizing, setSidebarResizing] = useState(false)
  const [reducedMotion, setReducedMotion] = useState<boolean>(queryReducedMotion)
  const [homeSqueezing, setHomeSqueezing] = useState(false)
  const [externalSync, setExternalSync] = useState<ExternalSyncSnapshot>(EMPTY_EXTERNAL_SYNC)

  const sidebarStateRef = useRef(sidebarState)
  sidebarStateRef.current = sidebarState
  const homeActiveRef = useRef(homeActive)
  homeActiveRef.current = homeActive
  const reducedMotionRef = useRef(reducedMotion)
  reducedMotionRef.current = reducedMotion
  const resizingRef = useRef(sidebarResizing)
  resizingRef.current = sidebarResizing
  const contentRef = useRef<HTMLDivElement | null>(null)

  // Sequence guard so rapid toggles never get overwritten by stale IPC echoes
  // or out-of-order `stateChanged` broadcasts.
  const reqSeqRef = useRef(0)
  const latestHandledSeqRef = useRef(0)
  const homeSqueezeTimerRef = useRef<number | null>(null)

  const clearHomeSqueezeTimer = useCallback(() => {
    if (homeSqueezeTimerRef.current !== null) {
      window.clearTimeout(homeSqueezeTimerRef.current)
      homeSqueezeTimerRef.current = null
    }
  }, [])

  const finishHomeSqueeze = useCallback(() => {
    clearHomeSqueezeTimer()
    setHomeSqueezing(false)
  }, [clearHomeSqueezeTimer])

  // Sync prefers-reduced-motion live with both renderer and main process.
  useEffect(() => {
    if (typeof window.matchMedia !== 'function') return
    const mq = window.matchMedia('(prefers-reduced-motion: reduce)')
    const sync = (matches: boolean) => {
      setReducedMotion(matches)
      window.aiOfficeSidebar?.setReducedMotion?.(matches)
      if (matches) {
        finishHomeSqueeze()
        setCommittedInsetOpen(sidebarStateRef.current.open)
      }
    }
    sync(mq.matches)
    const onChange = (event: MediaQueryListEvent) => sync(event.matches)
    mq.addEventListener('change', onChange)
    return () => mq.removeEventListener('change', onChange)
  }, [finishHomeSqueeze])

  useEffect(() => {
    const applyTabs = (nextTabs: TabSummary[]) => {
      setTabs(nextTabs)
      const active = nextTabs.find((tab) => tab.active)
      const nextHome = !active || active.kind === 'home'
      if (nextHome !== homeActiveRef.current) {
        finishHomeSqueeze()
        setCommittedInsetOpen(sidebarStateRef.current.open)
      }
      setHomeActive(nextHome)
      setActiveFilePath(active && active.kind !== 'home' ? active.filePath : undefined)
    }
    void window.aiOfficeTabs.list().then(applyTabs)
    return window.aiOfficeTabs.onChanged(applyTabs)
  }, [finishHomeSqueeze])

  const coordinateInsetForOpenChange = useCallback(
    (prevOpen: boolean, nextOpen: boolean) => {
      if (prevOpen === nextOpen) return
      clearHomeSqueezeTimer()

      if (reducedMotionRef.current || resizingRef.current) {
        setHomeSqueezing(false)
        setCommittedInsetOpen(nextOpen)
        return
      }

      if (homeActiveRef.current) {
        // Home mode: `.ws-panel-clip` width and `.app-frame-content`
        // `margin-inline-start` transition together in the exact same frame
        // using identical duration (240ms expand / 200ms collapse) and
        // `cubic-bezier(0.22, 1, 0.36, 1)`, keeping the sidebar border glued
        // to Home with zero blank gap, zero inner reflow, and full mid-flight
        // interruption support.
        setHomeSqueezing(true)
        setCommittedInsetOpen(nextOpen)
        homeSqueezeTimerRef.current = window.setTimeout(
          () => {
            homeSqueezeTimerRef.current = null
            setHomeSqueezing(false)
          },
          sidebarTransitionDurationMs(nextOpen) + 50,
        )
        return
      }

      // Document tab: native WebContentsView motion glides synchronized with
      // live `.ws-panel-stage` fade/drift; update banner offset immediately.
      setCommittedInsetOpen(nextOpen)
    },
    [clearHomeSqueezeTimer],
  )

  useEffect(() => {
    const api = window.aiOfficeSidebar
    if (!api) return
    void api.getState().then((initial) => {
      if (reqSeqRef.current === 0) {
        sidebarStateRef.current = initial
        setSidebarState(initial)
        setCommittedInsetOpen(initial.open)
      }
    })
    return api.onStateChanged((next) => {
      // Drop stale broadcasts while a newer local request is still in flight.
      if (reqSeqRef.current > latestHandledSeqRef.current) return
      const prevOpen = sidebarStateRef.current.open
      sidebarStateRef.current = next
      setSidebarState(next)
      coordinateInsetForOpenChange(prevOpen, next.open)
    })
  }, [coordinateInsetForOpenChange])

  // Drive main-process native WebContentsView bounds glide on the shell
  // window's VSync rAF clock so sidebar fade and document glide stay locked.
  useEffect(() => {
    const api = window.aiOfficeSidebar
    if (!api) return

    let activeToken = 0
    let rafId = 0

    const stopPump = () => {
      activeToken = 0
      if (rafId) {
        window.cancelAnimationFrame(rafId)
        rafId = 0
      }
    }

    const pump = () => {
      rafId = 0
      if (!activeToken) return
      api.sendMotionTick?.(activeToken)
      if (activeToken) {
        rafId = window.requestAnimationFrame(pump)
      }
    }

    const offStart = api.onMotionStart?.(({ token }) => {
      stopPump()
      activeToken = token
      // Send tick on the very next VSync frame (aligned with CSS transition frame 1).
      rafId = window.requestAnimationFrame(pump)
    })

    const offStop = api.onMotionStop?.(({ token }) => {
      if (token === activeToken) stopPump()
    })

    return () => {
      stopPump()
      offStart?.()
      offStop?.()
      clearHomeSqueezeTimer()
    }
  }, [clearHomeSqueezeTimer])

  useEffect(() => {
    const api = window.aiOfficeExternalSync
    if (!api) return
    void api.getSnapshot().then(setExternalSync)
    return api.onSnapshotChanged(setExternalSync)
  }, [])

  // Side-effect-free optimistic update with monotonic sequence guard (StrictMode-safe).
  const updateSidebarState = useCallback(
    (patch: Partial<SidebarState>) => {
      const prev = sidebarStateRef.current
      const next: SidebarState = { ...prev, ...patch }
      const seq = ++reqSeqRef.current
      sidebarStateRef.current = next
      setSidebarState(next)
      coordinateInsetForOpenChange(prev.open, next.open)

      const api = window.aiOfficeSidebar
      if (!api) {
        latestHandledSeqRef.current = seq
        return
      }
      void api.updateState(patch).then((authoritative) => {
        if (seq < reqSeqRef.current) return
        latestHandledSeqRef.current = seq
        sidebarStateRef.current = authoritative
        setSidebarState(authoritative)
      })
    },
    [coordinateInsetForOpenChange],
  )

  const toggleSidebar = useCallback(() => {
    updateSidebarState({ open: !sidebarStateRef.current.open })
  }, [updateSidebarState])

  const handleSidebarResizingChange = useCallback(
    (nextResizing: boolean) => {
      resizingRef.current = nextResizing
      setSidebarResizing(nextResizing)
      window.aiOfficeSidebar?.setResizing?.(nextResizing)
      if (nextResizing) {
        finishHomeSqueeze()
        setCommittedInsetOpen(sidebarStateRef.current.open)
      }
    },
    [finishHomeSqueeze],
  )

  const handleHomeContentTransitionEnd = useCallback(
    (event: TransitionEvent<HTMLDivElement>) => {
      if (
        event.target !== event.currentTarget ||
        (event.propertyName !== 'margin-inline-start' &&
          event.propertyName !== 'margin-left' &&
          event.propertyName !== 'margin-right')
      ) {
        return
      }
      finishHomeSqueeze()
    },
    [finishHomeSqueeze],
  )

  const committedInsetWidth = computeSidebarTotalWidth({
    open: committedInsetOpen,
    width: sidebarState.width,
  })
  // Freeze Home's inline margin while a document WebContentsView is active so
  // toggling the sidebar on a document tab never forces a hidden Home reflow.
  const lastHomeInsetRef = useRef(committedInsetWidth)
  if (homeActive) {
    lastHomeInsetRef.current = committedInsetWidth
  }
  const homeInsetWidth = homeActive ? committedInsetWidth : lastHomeInsetRef.current
  const memoHome = useMemo(() => <Home />, [])

  const activeDurationMs = sidebarTransitionDurationMs(sidebarState.open)
  const frameStyle = {
    '--ws-sidebar-inset': `${committedInsetWidth}px`,
    '--ws-sidebar-duration': `${activeDurationMs}ms`,
    '--ws-sidebar-ease': SIDEBAR_EASING,
  } as CSSProperties

  return (
    <div
      className={`app-frame${sidebarResizing ? ' is-resizing' : ''}${!homeActive ? ' is-doc-mode' : ''}`}
      dir={rtl ? 'rtl' : 'ltr'}
      style={frameStyle}
    >
      <TabBar
        sidebarOpen={sidebarState.open}
        onToggleSidebar={toggleSidebar}
        conflictTabIds={externalSync.conflictTabIds}
        recentlyReloadedTabIds={externalSync.recentlyReloadedTabIds}
      />
      <WorkspaceSidebar
        state={sidebarState}
        onUpdateState={updateSidebarState}
        tabs={tabs}
        activeFilePath={activeFilePath}
        externalSync={externalSync}
        rtl={rtl}
        homeActive={homeActive}
        homeSqueezing={homeSqueezing}
        onResizingChange={handleSidebarResizingChange}
      />
      <ExternalSyncBanner
        banner={!homeActive ? externalSync.activeBanner : null}
        leftOffsetPx={rtl ? 0 : committedInsetWidth}
      />
      {/* docs/sheets tabs render as WebContentsView children of this window, positioned
       * by the main process to cover this area — only Home paints its own content here. */}
      <div
        ref={contentRef}
        className={`app-frame-content${homeSqueezing ? ' is-home-squeezing' : ''}`}
        onTransitionEnd={handleHomeContentTransitionEnd}
        style={{
          visibility: homeActive ? 'visible' : 'hidden',
          contentVisibility: homeActive ? 'visible' : 'hidden',
          marginInlineStart: `${homeInsetWidth}px`,
        }}
      >
        {homeActive && <CrashRecoveryBanner />}
        {memoHome}
      </div>
    </div>
  )
}
