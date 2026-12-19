import { useCallback, useEffect, useState } from 'react'
import type { CSSProperties } from 'react'
import { isRtlLang } from '@genoffice/i18n'
import type { ExternalSyncSnapshot } from '../../shared/external-sync-api'
import { DEFAULT_SIDEBAR_STATE, computeSidebarTotalWidth } from '../../shared/sidebar-api'
import type { SidebarState } from '../../shared/sidebar-api'
import type { TabSummary } from '../../shared/tabs-api'
import { CrashRecoveryBanner } from './CrashRecoveryBanner'
import { Home } from './Home'
import { useI18n } from './locale'
import { Onboarding } from './Onboarding'
import { ExternalSyncBanner } from './sidebar/ExternalSyncBanner'
import { WorkspaceSidebar } from './sidebar/WorkspaceSidebar'
import { StarPromptCard } from './StarPromptCard'
import { TabBar } from './TabBar'

interface AppFrameProps {
  /** resolved before first paint (main.tsx) so home never flashes under the overlay */
  initialOnboardingSeen: boolean
}

const EMPTY_EXTERNAL_SYNC: ExternalSyncSnapshot = {
  activeBanner: null,
  pulses: [],
  conflictTabIds: [],
  recentlyReloadedTabIds: [],
}

export function AppFrame({ initialOnboardingSeen }: AppFrameProps) {
  const { lang } = useI18n()
  const rtl = isRtlLang(lang)
  const [tabs, setTabs] = useState<TabSummary[]>([])
  const [homeActive, setHomeActive] = useState(true)
  const [activeFilePath, setActiveFilePath] = useState<string | undefined>(undefined)
  const [sidebarState, setSidebarState] = useState<SidebarState>(DEFAULT_SIDEBAR_STATE)
  const [externalSync, setExternalSync] = useState<ExternalSyncSnapshot>(EMPTY_EXTERNAL_SYNC)
  const [showOnboarding, setShowOnboarding] = useState(!initialOnboardingSeen)
  const [starPromptDocOpens, setStarPromptDocOpens] = useState<number | null>(null)

  useEffect(() => {
    const applyTabs = (nextTabs: TabSummary[]) => {
      setTabs(nextTabs)
      const active = nextTabs.find((tab) => tab.active)
      setHomeActive(!active || active.kind === 'home')
      setActiveFilePath(active && active.kind !== 'home' ? active.filePath : undefined)
    }
    void window.aiOfficeTabs.list().then(applyTabs)
    return window.aiOfficeTabs.onChanged(applyTabs)
  }, [])

  useEffect(() => {
    const api = window.aiOfficeSidebar
    if (!api) return
    void api.getState().then(setSidebarState)
    return api.onStateChanged(setSidebarState)
  }, [])

  useEffect(() => {
    const api = window.aiOfficeExternalSync
    if (!api) return
    void api.getSnapshot().then(setExternalSync)
    return api.onSnapshotChanged(setExternalSync)
  }, [])

  const updateSidebarState = useCallback((patch: Partial<SidebarState>) => {
    setSidebarState((prev) => ({ ...prev, ...patch }))
    void window.aiOfficeSidebar?.updateState(patch).then(setSidebarState)
  }, [])

  const toggleSidebar = useCallback(() => {
    setSidebarState((prev) => {
      const nextOpen = !prev.open
      void window.aiOfficeSidebar?.updateState({ open: nextOpen }).then(setSidebarState)
      return { ...prev, open: nextOpen }
    })
  }, [])

  // The "star us" invitation is decided (and counted as shown) by the main
  // process; ask once per session, and never while onboarding is up — a
  // first-run user can't have met the value threshold anyway.
  useEffect(() => {
    if (showOnboarding) return
    let alive = true
    void window.aiOffice.starPromptShouldShow?.().then((result) => {
      if (alive && result.show) setStarPromptDocOpens(result.docOpens)
    })
    return () => {
      alive = false
    }
  }, [showOnboarding])

  const finishOnboarding = async (): Promise<boolean> => {
    try {
      const persisted = await window.aiOffice.setOnboardingSeen()
      if (!persisted) return false
      setShowOnboarding(false)
      return true
    } catch {
      return false
    }
  }

  const sidebarTotalWidth = computeSidebarTotalWidth(sidebarState)
  const frameStyle = {
    '--ws-sidebar-inset': `${sidebarTotalWidth}px`,
  } as CSSProperties

  return (
    <div className="app-frame" dir={rtl ? 'rtl' : 'ltr'} style={frameStyle}>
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
      />
      <ExternalSyncBanner
        banner={!homeActive ? externalSync.activeBanner : null}
        leftOffsetPx={rtl ? 0 : sidebarTotalWidth}
      />
      {/* docs/sheets tabs render as WebContentsView children of this window, positioned
       * by the main process to cover this area — only Home paints its own content here. */}
      <div
        className="app-frame-content"
        style={{
          visibility: homeActive ? 'visible' : 'hidden',
          marginInlineStart: `${sidebarTotalWidth}px`,
        }}
      >
        {homeActive && <CrashRecoveryBanner />}
        <Home hasGlobalSidebar />
      </div>
      {/* editor WebContentsViews paint above ALL shell DOM, so the overlay only
       * renders while the home tab is active — it comes back when home does */}
      {showOnboarding && homeActive && <Onboarding onDone={finishOnboarding} />}
      {starPromptDocOpens !== null && !showOnboarding && homeActive && (
        <StarPromptCard docOpens={starPromptDocOpens} onClose={() => setStarPromptDocOpens(null)} />
      )}
    </div>
  )
}
