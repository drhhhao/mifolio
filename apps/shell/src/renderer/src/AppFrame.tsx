import { useCallback, useEffect, useState } from 'react'
import type { CSSProperties } from 'react'
import { isRtlLang } from '@mifolio/i18n'
import type { ExternalSyncSnapshot } from '../../shared/external-sync-api'
import { DEFAULT_SIDEBAR_STATE, computeSidebarTotalWidth } from '../../shared/sidebar-api'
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

export function AppFrame(_props: AppFrameProps = {}) {
  const { lang } = useI18n()
  const rtl = isRtlLang(lang)
  const [tabs, setTabs] = useState<TabSummary[]>([])
  const [homeActive, setHomeActive] = useState(true)
  const [activeFilePath, setActiveFilePath] = useState<string | undefined>(undefined)
  const [sidebarState, setSidebarState] = useState<SidebarState>(DEFAULT_SIDEBAR_STATE)
  const [externalSync, setExternalSync] = useState<ExternalSyncSnapshot>(EMPTY_EXTERNAL_SYNC)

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
        <Home />
      </div>
    </div>
  )
}
