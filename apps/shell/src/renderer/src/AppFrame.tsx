import { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import type { CSSProperties, TransitionEvent } from 'react'
import { isRtlLang } from '@mifolio/i18n'
import type { ExternalSyncSnapshot } from '../../shared/external-sync-api'
import {
  DEFAULT_SIDEBAR_STATE,
  SIDEBAR_EASING,
  SIDEBAR_TRANSITION_MS,
  clampSidebarWidth,
  computeSidebarTotalWidth,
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

const HOME_GLIDE_EASE = SIDEBAR_EASING

function readCurrentTranslateX(el: HTMLElement): number {
  const tr = window.getComputedStyle(el).transform
  if (!tr || tr === 'none') return 0
  const m = tr.match(/matrix\(([^)]+)\)/)
  if (m) {
    const tx = parseFloat(m[1].split(',')[4])
    return Number.isFinite(tx) ? tx : 0
  }
  const m3 = tr.match(/matrix3d\(([^)]+)\)/)
  if (m3) {
    const tx = parseFloat(m3[1].split(',')[12])
    return Number.isFinite(tx) ? tx : 0
  }
  return 0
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
  const [homeGliding, setHomeGliding] = useState(false)
  const [externalSync, setExternalSync] = useState<ExternalSyncSnapshot>(EMPTY_EXTERNAL_SYNC)

  const sidebarStateRef = useRef(sidebarState)
  sidebarStateRef.current = sidebarState
  const homeActiveRef = useRef(homeActive)
  homeActiveRef.current = homeActive
  const reducedMotionRef = useRef(reducedMotion)
  reducedMotionRef.current = reducedMotion
  const resizingRef = useRef(sidebarResizing)
  resizingRef.current = sidebarResizing
  const rtlRef = useRef(rtl)
  rtlRef.current = rtl
  const committedInsetOpenRef = useRef(committedInsetOpen)
  committedInsetOpenRef.current = committedInsetOpen
  const contentRef = useRef<HTMLDivElement | null>(null)
  const pendingHomeFlipRef = useRef<{
    fromTx: number
    toTx: number
    commitOpenOnEnd: boolean
  } | null>(null)

  // Sequence guard so rapid toggles never get overwritten by stale IPC echoes
  // or out-of-order `stateChanged` broadcasts.
  const reqSeqRef = useRef(0)
  const latestHandledSeqRef = useRef(0)
  const homeExpandCommitTimerRef = useRef<number | null>(null)

  const clearHomeContentGlide = useCallback(() => {
    pendingHomeFlipRef.current = null
    setHomeGliding(false)
    const el = contentRef.current
    if (el) {
      el.style.transition = ''
      el.style.transform = ''
    }
  }, [])

  const clearHomeExpandTimer = useCallback(() => {
    if (homeExpandCommitTimerRef.current !== null) {
      window.clearTimeout(homeExpandCommitTimerRef.current)
      homeExpandCommitTimerRef.current = null
    }
  }, [])

  // Sync prefers-reduced-motion live with both renderer and main process.
  useEffect(() => {
    if (typeof window.matchMedia !== 'function') return
    const mq = window.matchMedia('(prefers-reduced-motion: reduce)')
    const sync = (matches: boolean) => {
      setReducedMotion(matches)
      window.aiOfficeSidebar?.setReducedMotion?.(matches)
      if (matches) {
        clearHomeExpandTimer()
        clearHomeContentGlide()
        setCommittedInsetOpen(sidebarStateRef.current.open)
      }
    }
    sync(mq.matches)
    const onChange = (event: MediaQueryListEvent) => sync(event.matches)
    mq.addEventListener('change', onChange)
    return () => mq.removeEventListener('change', onChange)
  }, [clearHomeContentGlide, clearHomeExpandTimer])

  useEffect(() => {
    const applyTabs = (nextTabs: TabSummary[]) => {
      setTabs(nextTabs)
      const active = nextTabs.find((tab) => tab.active)
      const nextHome = !active || active.kind === 'home'
      if (nextHome !== homeActiveRef.current) {
        clearHomeExpandTimer()
        clearHomeContentGlide()
        setCommittedInsetOpen(sidebarStateRef.current.open)
      }
      setHomeActive(nextHome)
      setActiveFilePath(active && active.kind !== 'home' ? active.filePath : undefined)
    }
    void window.aiOfficeTabs.list().then(applyTabs)
    return window.aiOfficeTabs.onChanged(applyTabs)
  }, [clearHomeContentGlide, clearHomeExpandTimer])

  const finishHomeContentGlide = useCallback(() => {
    clearHomeExpandTimer()
    pendingHomeFlipRef.current = null
    setHomeGliding(false)
    if (homeActiveRef.current) {
      setCommittedInsetOpen(sidebarStateRef.current.open)
    }
  }, [clearHomeExpandTimer])

  // Apply or clear `.app-frame-content` GPU transform atomically with React's
  // `marginInlineStart` commit before paint so there is never a 1-frame jump.
  useLayoutEffect(() => {
    const el = contentRef.current
    const pending = pendingHomeFlipRef.current
    if (!pending) {
      if (!homeGliding && el && (el.style.transform || el.style.transition)) {
        el.style.transition = ''
        el.style.transform = ''
      }
      return
    }
    pendingHomeFlipRef.current = null
    if (!el || !homeActiveRef.current || reducedMotionRef.current || resizingRef.current) {
      if (el) {
        el.style.transition = ''
        el.style.transform = ''
      }
      setHomeGliding(false)
      return
    }
    el.style.transition = 'none'
    el.style.transform = `translate3d(${pending.fromTx}px, 0, 0)`
    void el.offsetWidth
    el.style.transition = `transform ${SIDEBAR_TRANSITION_MS}ms ${HOME_GLIDE_EASE}`
    el.style.transform = `translate3d(${pending.toTx}px, 0, 0)`
  }, [homeGliding, committedInsetOpen])

  const coordinateInsetForOpenChange = useCallback(
    (prevOpen: boolean, nextOpen: boolean) => {
      if (prevOpen === nextOpen) return
      clearHomeExpandTimer()

      if (reducedMotionRef.current || resizingRef.current) {
        clearHomeContentGlide()
        setCommittedInsetOpen(nextOpen)
        return
      }

      if (homeActiveRef.current) {
        // Home mirrors the document choreography in pure GPU CSS:
        // - `.ws-panel` fades opacity + 8px drift.
        // - `.app-frame-content` commits its final layout margin ONCE at t=0
        //   and FLIP-glides smoothly via GPU translate3d into translate3d(0,0,0),
        //   landing pixel-for-pixel at rest with zero end snap.
        const panelW = clampSidebarWidth(sidebarStateRef.current.width)
        const sign = rtlRef.current ? -1 : 1
        const el = contentRef.current
        const liveTx = el ? readCurrentTranslateX(el) : 0
        const wasCommittedOpen = committedInsetOpenRef.current
        const marginDelta = (nextOpen ? 1 : 0) - (wasCommittedOpen ? 1 : 0)
        const fromTx = -marginDelta * sign * panelW + liveTx

        pendingHomeFlipRef.current = { fromTx, toTx: 0, commitOpenOnEnd: false }
        setHomeGliding(true)
        setCommittedInsetOpen(nextOpen)
        homeExpandCommitTimerRef.current = window.setTimeout(() => {
          homeExpandCommitTimerRef.current = null
          finishHomeContentGlide()
        }, SIDEBAR_TRANSITION_MS + 35)
        return
      }

      // Document tab: native WebContentsView motion glides synchronized with
      // live `.ws-panel` fade/drift; update banner offset immediately.
      setCommittedInsetOpen(nextOpen)
    },
    [clearHomeContentGlide, clearHomeExpandTimer, finishHomeContentGlide],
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
      clearHomeExpandTimer()
    }
  }, [clearHomeExpandTimer])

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
        clearHomeExpandTimer()
        clearHomeContentGlide()
        setCommittedInsetOpen(sidebarStateRef.current.open)
      }
    },
    [clearHomeContentGlide, clearHomeExpandTimer],
  )

  const handleHomeContentTransitionEnd = useCallback(
    (event: TransitionEvent<HTMLDivElement>) => {
      if (event.target !== event.currentTarget || event.propertyName !== 'transform') return
      finishHomeContentGlide()
    },
    [finishHomeContentGlide],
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

  const frameStyle = {
    '--ws-sidebar-inset': `${committedInsetWidth}px`,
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
        className={`app-frame-content${homeGliding ? ' is-gliding' : ''}`}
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
