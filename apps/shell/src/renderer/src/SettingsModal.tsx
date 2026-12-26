import { useCallback, useEffect, useRef, useState } from 'react'
import type { ReactNode } from 'react'
import { Dropdown, useSpringActiveGlide, useSpringHoverTrack } from '@mifolio/ui'
import type {
  AuthorNameSetting,
  DefaultAppStatus,
  DocTheme,
  PdfDefaultZoom,
  UiTheme,
} from '../../shared/home-api'
import {
  AUTHOR_NAME_MAX,
  CSV_IMPORT_DEFAULT_LIMIT_MB,
  CSV_IMPORT_LIMIT_CHOICES_MB,
} from '../../shared/home-api'
import { uiScaleChoices, uiScalePercent } from '../../shared/ui-scale'
import type { UpdateUiState } from '../../shared/update-api'
import { useI18n } from './locale'
import type { StringKey } from './locale'
import { IntegrationsPane, skillUpdateDue } from './IntegrationsPane'
import {
  MEASUREMENT_UNITS,
  isMeasurementUnit,
  type MeasurementUnit,
  type MeasurementUnitState,
} from '@mifolio/ui/measurement'
import './settings.css'
import './settings-skin.css'
import './settings-fx.css'

const UNIT_LABEL_KEYS = {
  in: 'setUnitIn',
  cm: 'setUnitCm',
  mm: 'setUnitMm',
  pt: 'setUnitPt',
  pi: 'setUnitPi',
} as const satisfies Record<MeasurementUnit, StringKey>

// ── Settings modal ───────────────────────────────────────
// Two-pane dialog: section nav on the left, fields on the right.
// All values go through the existing home IPC; nothing is stored locally.

// sorted by ISO 639 language code — native-script labels have no natural
// shared alphabet, so the code is the ordering key
const LANG_OPTIONS = [
  { value: 'ar', label: 'العربية' },
  { value: 'cs', label: 'Čeština' },
  { value: 'de', label: 'Deutsch' },
  { value: 'en', label: 'English' },
  { value: 'es', label: 'Español' },
  { value: 'fr', label: 'Français' },
  { value: 'he', label: 'עברית' },
  { value: 'hu', label: 'Magyar' },
  { value: 'hi', label: 'हिन्दी' },
  { value: 'id', label: 'Bahasa Indonesia' },
  { value: 'it', label: 'Italiano' },
  { value: 'ja', label: '日本語' },
  { value: 'ko', label: '한국어' },
  { value: 'ms', label: 'Bahasa Melayu' },
  { value: 'nl', label: 'Nederlands' },
  { value: 'pl', label: 'Polski' },
  { value: 'pt', label: 'Português' },
  { value: 'ru', label: 'Русский' },
  { value: 'th', label: 'ไทย' },
  { value: 'tr', label: 'Türkçe' },
  { value: 'vi', label: 'Tiếng Việt' },
  { value: 'zh', label: '简体中文' },
  { value: 'zh-TW', label: '繁體中文' },
] as const

// GenMail's option order: follow-system first, then the manual picks
const THEME_OPTIONS = [
  { value: 'system', labelKey: 'themeSystem' },
  { value: 'light', labelKey: 'themeLight' },
  { value: 'dark', labelKey: 'themeDark' },
] as const satisfies readonly { value: UiTheme; labelKey: StringKey }[]

// Document page theme (mifolio#1811): the canvas/paper preference the editors follow;
// 'follow' keeps the pre-existing behavior of riding the UI theme
const DOC_THEME_OPTIONS = [
  { value: 'follow', labelKey: 'docThemeFollowApp' },
  { value: 'light', labelKey: 'themeLight' },
  { value: 'dark', labelKey: 'themeDark' },
] as const satisfies readonly { value: DocTheme; labelKey: StringKey }[]

const CHANNEL_OPTIONS = [
  { value: 'stable', labelKey: 'channelStable' },
  { value: 'beta', labelKey: 'channelBeta' },
] as const satisfies readonly { value: 'stable' | 'beta'; labelKey: StringKey }[]

const PDF_ZOOM_OPTIONS = [
  { value: 'width', labelKey: 'setPdfDefaultZoomWidth' },
  { value: 'page', labelKey: 'setPdfDefaultZoomPage' },
  { value: 'last', labelKey: 'setPdfDefaultZoomLast' },
] as const satisfies readonly { value: PdfDefaultZoom; labelKey: StringKey }[]

export type SectionId = 'general' | 'integrations' | 'about'

export function resolveSettingsSection(section?: string | null): SectionId {
  if (section === 'integrations' || section === 'about') return section
  return 'general'
}

export interface SettingsTarget {
  section: SectionId
}

const SECTIONS: readonly { id: SectionId; labelKey: StringKey }[] = [
  { id: 'general', labelKey: 'setSecGeneral' },
  { id: 'integrations', labelKey: 'setSecIntegrations' },
  { id: 'about', labelKey: 'setSecAbout' },
]

function SectionIcon({ id }: { id: SectionId }) {
  if (id === 'integrations') {
    return (
      <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <path
          d="M5.5 2v3M10.5 2v3M4 5h8v2.5a4 4 0 0 1-8 0V5ZM8 11.5V14"
          stroke="currentColor"
          strokeWidth="1.3"
          strokeLinecap="round"
          strokeLinejoin="round"
        />
      </svg>
    )
  }
  if (id === 'general') {
    return (
      <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
        <path
          d="M2 5h8M13 5h1M2 11h1M6 11h8"
          stroke="currentColor"
          strokeWidth="1.3"
          strokeLinecap="round"
        />
        <circle cx="11.5" cy="5" r="1.7" stroke="currentColor" strokeWidth="1.3" />
        <circle cx="4.5" cy="11" r="1.7" stroke="currentColor" strokeWidth="1.3" />
      </svg>
    )
  }
  return (
    <svg width="16" height="16" viewBox="0 0 16 16" fill="none" aria-hidden="true">
      <circle cx="8" cy="8" r="6.3" stroke="currentColor" strokeWidth="1.3" />
      <path d="M8 7.4v3.4" stroke="currentColor" strokeWidth="1.3" strokeLinecap="round" />
      <circle cx="8" cy="5.1" r="0.8" fill="currentColor" />
    </svg>
  )
}

/** label-over-value field row with an optional right-aligned action */
function Field({
  label,
  value,
  valueTitle,
  action,
}: {
  label: string
  value: ReactNode
  valueTitle?: string
  action?: ReactNode
}) {
  return (
    <div className="set-field">
      <div className="set-field-text">
        <div className="set-field-label">{label}</div>
        <div className="set-field-value" data-tip={valueTitle}>
          {value}
        </div>
      </div>
      {action}
    </div>
  )
}

export interface SettingsModalProps {
  onClose: () => void
  /** an installed skill is older than the bundled one: dot on the Integrations entry */
  skillUpdateDue?: boolean
  onSkillUpdateDue?: (due: boolean) => void
  /** open on this section instead of General */
  target?: SettingsTarget | null
  /** true while playing the damped exit animation before unmount */
  closing?: boolean
}

export function SettingsModal({
  onClose,
  skillUpdateDue: updateDue = false,
  onSkillUpdateDue,
  target,
  closing = false,
}: SettingsModalProps) {
  const { lang, setLang, t } = useI18n()
  const [section, setSection] = useState<SectionId>(() => resolveSettingsSection(target?.section))
  const navRef = useRef<HTMLElement | null>(null)
  const navHoverRef = useRef<HTMLSpanElement | null>(null)
  const navActiveRef = useRef<HTMLSpanElement | null>(null)
  const navAccentRef = useRef<HTMLSpanElement | null>(null)

  const findNavItem = useCallback((container: HTMLElement, key: string): HTMLElement | null => {
    const items = container.querySelectorAll<HTMLElement>('.set-nav-item[data-nav-section]')
    for (const item of items) {
      if (item.dataset.navSection === key) return item
    }
    return null
  }, [])

  useSpringHoverTrack({
    containerRef: navRef,
    indicatorRef: navHoverRef,
    itemSelector: '.set-nav-item',
    skipSelector: '.active',
    axis: 'y',
    preset: 'treeHover',
    activeClass: 'has-nav-hover',
  })

  useSpringActiveGlide({
    containerRef: navRef,
    indicatorRef: navActiveRef,
    accentRef: navAccentRef,
    accentInsetPx: 7,
    activeKey: section,
    findElement: findNavItem,
    axis: 'y',
    preset: 'treeActive',
    glidingClass: 'is-nav-gliding',
  })
  useEffect(() => {
    if (target) setSection(resolveSettingsSection(target.section))
  }, [target])
  const [uiScale, setUiScale] = useState(1)
  const [theme, setTheme] = useState<UiTheme>('system')
  const [docTheme, setDocTheme] = useState<DocTheme>('follow')
  /** app-wide measurement unit; null until the shell answers */
  const [unitState, setUnitState] = useState<MeasurementUnitState | null>(null)
  const [csvLimitMb, setCsvLimitMb] = useState(CSV_IMPORT_DEFAULT_LIMIT_MB)
  const [saveDir, setSaveDir] = useState('')
  const [analyticsOn, setAnalyticsOn] = useState(true)
  const [analyticsSaving, setAnalyticsSaving] = useState(false)
  const [analyticsDetailsOpen, setAnalyticsDetailsOpen] = useState(false)
  const [autoSaveOn, setAutoSaveOn] = useState(false)
  const [tabSleepOn, setTabSleepOn] = useState(true)
  const [stayOnHomeOn, setStayOnHomeOn] = useState(false)
  const [restoreSessionOn, setRestoreSessionOn] = useState(true)
  const [closeToTray, setCloseToTray] = useState<{ supported: boolean; enabled: boolean }>({
    supported: false,
    enabled: true,
  })
  const [launchAtLogin, setLaunchAtLogin] = useState<{ supported: boolean; enabled: boolean }>({
    supported: false,
    enabled: false,
  })
  const [excludedFolders, setExcludedFoldersList] = useState<string[]>([])
  const [autoUpdateCheckOn, setAutoUpdateCheckOn] = useState(true)
  const [silentInstallOn, setSilentInstallOn] = useState(false)
  const [defaultApp, setDefaultApp] = useState<DefaultAppStatus | null>(null)
  const [defaultAppBusy, setDefaultAppBusy] = useState(false)
  const [defaultAppFailed, setDefaultAppFailed] = useState(false)
  const [authorName, setAuthorName] = useState<AuthorNameSetting>({ value: '', fallback: '' })
  const [legacyImportPrompt, setLegacyImportPrompt] = useState(true)
  const [pdfDefaultZoom, setPdfDefaultZoom] = useState<PdfDefaultZoom>('width')
  const [channel, setChannel] = useState<'stable' | 'beta'>('stable')
  const [appVersion, setAppVersion] = useState('')
  const [updateState, setUpdateState] = useState<UpdateUiState | null>(null)

  useEffect(() => {
    let alive = true
    void window.aiOffice.getUiScale?.().then((scale) => {
      if (alive) setUiScale(scale)
    })
    void window.aiOffice.getTheme?.().then((th) => {
      if (alive) setTheme(th)
    })
    void window.aiOffice.getDocumentTheme?.().then((th) => {
      if (alive) setDocTheme(th)
    })
    void window.aiOffice
      .getMeasurementUnit?.()
      .then((state) => {
        if (alive) setUnitState(state)
      })
      .catch(() => undefined)
    void window.aiOffice.getDefaultSaveDir?.().then((dir) => {
      if (alive && dir) setSaveDir(dir)
    })
    void window.aiOffice.getAnalyticsEnabled?.().then((on) => {
      if (alive) setAnalyticsOn(on !== false)
    })
    void window.aiOffice.getAutoSaveDefault?.().then((v) => {
      if (alive) setAutoSaveOn(v.on)
    })
    void window.aiOffice.getTabSleepEnabled?.().then((on) => {
      if (alive) setTabSleepOn(on)
    })
    void window.aiOffice.getStayOnHome?.().then((on) => {
      if (alive) setStayOnHomeOn(on)
    })
    void window.aiOffice.getCsvImportLimit?.().then((mb) => {
      if (alive && mb > 0) setCsvLimitMb(mb)
    })
    void window.aiOffice.getRestoreLastSession?.().then((on) => {
      if (alive) setRestoreSessionOn(on)
    })
    void window.aiOffice.getCloseToTray?.().then((state) => {
      if (alive) setCloseToTray(state)
    })
    void window.aiOffice.getLaunchAtLogin?.().then((state) => {
      if (alive) setLaunchAtLogin(state)
    })
    void window.aiOffice.getExcludedFolders?.().then((list) => {
      if (alive) setExcludedFoldersList(list ?? [])
    })
    void window.aiOffice.getDefaultAppStatus?.().then((st) => {
      if (alive) setDefaultApp(st)
    })
    void window.aiOffice.getLegacyImportPrompt?.().then((v) => {
      if (alive) setLegacyImportPrompt(v)
    })
    void window.aiOffice.getPdfDefaultZoom?.().then((v) => {
      if (alive) setPdfDefaultZoom(v)
    })
    void window.aiOffice.getAuthorName?.().then((v) => {
      if (alive) setAuthorName(v)
    })
    void window.aiOffice.getUpdateChannel?.().then((ch) => {
      if (alive) setChannel(ch)
    })
    void window.aiOffice.getAutoUpdateCheck?.().then((on) => {
      if (alive) setAutoUpdateCheckOn(on)
    })
    void window.aiOffice.getSilentInstallUpdate?.().then((on) => {
      if (alive) setSilentInstallOn(on)
    })
    void window.aiOffice.getAppVersion?.().then((v) => {
      if (alive && v) setAppVersion(v)
    })
    // a rejected invoke (main process not ready, a shell whose preload does
    // not expose the channel) must not surface as an unhandled rejection;
    // without a known state the About row simply stays hidden
    void window.aiOffice
      .getUpdateState?.()
      .then((s) => {
        if (alive) setUpdateState(s)
      })
      .catch(() => undefined)
    return () => {
      alive = false
    }
  }, [])

  // the tab-strip button, the View menu and the shortcuts change it too
  useEffect(() => {
    const off = window.aiOffice.onUiScaleChanged?.((scale) => setUiScale(scale))
    return () => off?.()
  }, [])

  // tray popup toggle stays synced with an open Settings dialog
  useEffect(() => {
    const off = window.aiOffice.onLaunchAtLoginChanged?.((enabled) => {
      setLaunchAtLogin((prev) => ({ ...prev, enabled }))
    })
    return () => off?.()
  }, [])

  // live update state: the About row offers the update as soon as one is known
  useEffect(() => {
    const off = window.aiOffice.onUpdateStateChanged?.((s) => setUpdateState(s))
    return () => off?.()
  }, [])

  useEffect(() => {
    if (closing) return
    const handler = (e: KeyboardEvent) => {
      if (e.key === 'Escape') onClose()
    }
    window.addEventListener('keydown', handler)
    return () => window.removeEventListener('keydown', handler)
  }, [closing, onClose])

  const applyUiScale = (next: number) => {
    void window.aiOffice
      .setUiScale?.(next)
      .then(setUiScale)
      .catch(() => undefined)
  }

  const applyTheme = (next: UiTheme) => {
    setTheme(next)
    void window.aiOffice.setTheme(next)
    if (next === 'system') document.documentElement.removeAttribute('data-theme')
    else document.documentElement.setAttribute('data-theme', next)
  }

  const applyMeasurementUnit = (next: MeasurementUnit | null) => {
    void window.aiOffice
      .setMeasurementUnit?.(next)
      .then(setUnitState)
      .catch(() => undefined)
  }

  const applyDocumentTheme = (next: DocTheme) => {
    setDocTheme(next)
    void window.aiOffice.setDocumentTheme(next)
  }

  const addExcludedFolder = async (): Promise<void> => {
    const picked = await window.aiOffice.pickExcludedFolder?.()
    if (!picked) return
    const next = await window.aiOffice.setExcludedFolders?.([...excludedFolders, picked])
    setExcludedFoldersList(next ?? [])
  }
  const removeExcludedFolder = async (folder: string): Promise<void> => {
    const next = await window.aiOffice.setExcludedFolders?.(
      excludedFolders.filter((p) => p !== folder),
    )
    setExcludedFoldersList(next ?? [])
  }
  const commitAuthorName = () => {
    void window.aiOffice.setAuthorName?.(authorName.value).then(setAuthorName)
  }

  const changeSaveDir = () => {
    void window.aiOffice.pickDefaultSaveDir?.().then((dir) => {
      if (dir) setSaveDir(dir)
    })
  }

  // Windows only opens the system page; re-read ownership when the user comes back
  useEffect(() => {
    if (!defaultApp?.manualOnly) return
    const refresh = () => {
      void window.aiOffice.getDefaultAppStatus?.().then(setDefaultApp)
    }
    window.addEventListener('focus', refresh)
    return () => window.removeEventListener('focus', refresh)
  }, [defaultApp?.manualOnly])

  const claimDefaultApp = () => {
    setDefaultAppBusy(true)
    setDefaultAppFailed(false)
    void window.aiOffice
      .setDefaultApp()
      .then((st) => {
        setDefaultApp(st)
        if (!st.manualOnly && st.state !== 'default') setDefaultAppFailed(true)
      })
      .catch(() => setDefaultAppFailed(true))
      .finally(() => setDefaultAppBusy(false))
  }

  const defaultAppDesc = (() => {
    if (!defaultApp) return ''
    if (defaultAppFailed) return t('setDefaultAppFailed')
    if (defaultApp.state === 'default') return t('setDefaultAppIs')
    if (defaultApp.state === 'other' && defaultApp.others.length > 0)
      return t('setDefaultAppOther', { app: defaultApp.others.join(', ') })
    return t('setDefaultAppDesc')
  })()

  return (
    <div
      className="set-overlay"
      data-state={closing ? 'closing' : 'open'}
      aria-hidden={closing || undefined}
      onMouseDown={(e) => {
        if (!closing && e.target === e.currentTarget) onClose()
      }}
    >
      <div className="set-dialog" role="dialog" aria-modal="true" aria-label={t('settings')}>
        <div className="set-header">
          <h2 className="set-title">{t('settings')}</h2>
          <button className="set-close" onClick={onClose} aria-label={t('cancel')}>
            <svg width="14" height="14" viewBox="0 0 14 14" aria-hidden="true">
              <path
                d="M2 2l10 10M12 2L2 12"
                stroke="currentColor"
                strokeWidth="1.5"
                strokeLinecap="round"
              />
            </svg>
          </button>
        </div>
        <div className="set-body">
          <nav ref={navRef} className="set-nav" aria-label={t('settings')}>
            <span ref={navHoverRef} className="set-nav-hover-indicator" aria-hidden="true" />
            <span ref={navActiveRef} className="set-nav-active-indicator" aria-hidden="true" />
            <span ref={navAccentRef} className="set-nav-accent-bar" aria-hidden="true" />
            <div className="set-nav-label" aria-hidden="true">
              {t('settings')}
            </div>
            {SECTIONS.map((s) => (
              <button
                key={s.id}
                data-nav-section={s.id}
                className={`set-nav-item${section === s.id ? ' active' : ''}`}
                aria-current={section === s.id}
                onClick={() => setSection(s.id)}
              >
                <SectionIcon id={s.id} />
                {t(s.labelKey)}
                {s.id === 'integrations' && updateDue && (
                  <span className="set-nav-dot" role="img" aria-label={t('intgUpdateDue')} />
                )}
              </button>
            ))}
          </nav>
          <div className="set-pane" data-section={section} key={section}>
            {section === 'general' && (
              <>
                <h3 className="set-pane-title">{t('setSecGeneral')}</h3>
                <h4 className="set-pane-subtitle">{t('setGrpInterface')}</h4>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <label className="set-field-label">{t('uiScale')}</label>
                      <div className="set-field-desc">{t('uiScaleDesc')}</div>
                    </div>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={String(uiScale)}
                    ariaLabel={t('uiScale')}
                    options={uiScaleChoices(uiScale).map((scale) => ({
                      value: String(scale),
                      label: scale === 1 ? t('uiScaleDefault') : uiScalePercent(scale),
                    }))}
                    onPick={(v) => applyUiScale(Number(v))}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('language')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={lang}
                    ariaLabel={t('language')}
                    options={LANG_OPTIONS.map((opt) => ({ value: opt.value, label: opt.label }))}
                    onPick={(v) => setLang(v as typeof lang)}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('theme')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={theme}
                    ariaLabel={t('theme')}
                    options={THEME_OPTIONS.map((opt) => ({
                      value: opt.value,
                      label: t(opt.labelKey),
                    }))}
                    onPick={(v) => applyTheme(v as UiTheme)}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('documentTheme')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={docTheme}
                    ariaLabel={t('documentTheme')}
                    options={DOC_THEME_OPTIONS.map((opt) => ({
                      value: opt.value,
                      label: t(opt.labelKey),
                    }))}
                    onPick={(v) => applyDocumentTheme(v as DocTheme)}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('setMeasureUnits')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={unitState?.explicit ? unitState.unit : 'auto'}
                    ariaLabel={t('setMeasureUnits')}
                    options={[
                      { value: 'auto', label: t('setUnitAuto') },
                      ...MEASUREMENT_UNITS.map((unit) => ({
                        value: unit,
                        label: t(UNIT_LABEL_KEYS[unit]),
                      })),
                    ]}
                    onPick={(v) => applyMeasurementUnit(isMeasurementUnit(v) ? v : null)}
                  />
                </div>
                <h4 className="set-pane-subtitle">{t('setGrpFiles')}</h4>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <label className="set-field-label" htmlFor="set-author-name">
                        {t('setAuthorName')}
                      </label>
                      <div className="set-field-desc">{t('setAuthorNameDesc')}</div>
                    </div>
                  </div>
                  <input
                    id="set-author-name"
                    className="set-input"
                    type="text"
                    value={authorName.value}
                    placeholder={authorName.fallback}
                    maxLength={AUTHOR_NAME_MAX}
                    spellCheck={false}
                    autoComplete="off"
                    onChange={(e) => setAuthorName((prev) => ({ ...prev, value: e.target.value }))}
                    onBlur={commitAuthorName}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') e.currentTarget.blur()
                    }}
                  />
                </div>
                <Field
                  label={t('saveLocation')}
                  value={saveDir || '—'}
                  valueTitle={saveDir}
                  action={
                    <button className="set-btn" onClick={changeSaveDir}>
                      {t('setChange')}
                    </button>
                  }
                />
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setExcludedFolders')}</div>
                      <div className="set-field-desc">{t('setExcludedFoldersDesc')}</div>
                    </div>
                  </div>
                  <button className="set-btn" onClick={() => void addExcludedFolder()}>
                    {t('setExcludedFoldersAdd')}
                  </button>
                </div>
                {excludedFolders.length === 0 ? (
                  <div className="set-field-desc">{t('setExcludedFoldersEmpty')}</div>
                ) : (
                  excludedFolders.map((folder) => (
                    <div key={folder} className="set-field">
                      <div className="set-field-text">
                        <div className="set-field-stack">
                          <div className="set-field-label" title={folder}>
                            {folder}
                          </div>
                        </div>
                      </div>
                      <button
                        className="set-btn"
                        aria-label={t('setAiEndpointRemove')}
                        onClick={() => void removeExcludedFolder(folder)}
                      >
                        ✕
                      </button>
                    </div>
                  ))
                )}
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setAutoSave')}</div>
                      <div className="set-field-desc">{t('setAutoSaveDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={autoSaveOn}
                    aria-label={t('setAutoSave')}
                    onClick={() => {
                      const next = !autoSaveOn
                      setAutoSaveOn(next)
                      void window.aiOffice.setAutoSaveDefault?.(next).catch(() => {})
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <label className="set-field-label">{t('setPdfDefaultZoom')}</label>
                      <div className="set-field-desc">{t('setPdfDefaultZoomDesc')}</div>
                    </div>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={pdfDefaultZoom}
                    ariaLabel={t('setPdfDefaultZoom')}
                    options={PDF_ZOOM_OPTIONS.map((opt) => ({
                      value: opt.value,
                      label: t(opt.labelKey),
                    }))}
                    onPick={(v) => {
                      const next = v as PdfDefaultZoom
                      setPdfDefaultZoom(next)
                      void window.aiOffice.setPdfDefaultZoom?.(next).then(setPdfDefaultZoom)
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setLegacyImportPrompt')}</div>
                      <div className="set-field-desc">{t('setLegacyImportPromptDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={legacyImportPrompt}
                    aria-label={t('setLegacyImportPrompt')}
                    onClick={() => {
                      const next = !legacyImportPrompt
                      setLegacyImportPrompt(next)
                      void window.aiOffice.setLegacyImportPrompt?.(next).then(setLegacyImportPrompt)
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('csvImportLimit')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={String(csvLimitMb)}
                    ariaLabel={t('csvImportLimit')}
                    options={CSV_IMPORT_LIMIT_CHOICES_MB.map((mb) => ({
                      value: String(mb),
                      label: `${mb} MB`,
                    }))}
                    onPick={(v) => {
                      const mb = Number(v)
                      if (!Number.isInteger(mb)) return
                      setCsvLimitMb(mb)
                      void window.aiOffice.setCsvImportLimit?.(mb)
                    }}
                  />
                </div>
                {defaultApp && defaultApp.state !== 'unsupported' && (
                  <div className="set-field">
                    <div className="set-field-text">
                      <div className="set-field-stack">
                        <div className="set-field-label">{t('setDefaultApp')}</div>
                        <div className="set-field-desc">{defaultAppDesc}</div>
                      </div>
                    </div>
                    <button
                      className="set-btn"
                      disabled={defaultAppBusy || defaultApp.state === 'default'}
                      onClick={claimDefaultApp}
                    >
                      {defaultApp.manualOnly
                        ? t('setDefaultAppOpenSettings')
                        : t('setDefaultAppSet')}
                    </button>
                  </div>
                )}
                <h4 className="set-pane-subtitle">{t('setGrpStartup')}</h4>
                {closeToTray.supported && (
                  <div className="set-field">
                    <div className="set-field-text">
                      <div className="set-field-stack">
                        <div className="set-field-label">{t('setCloseToTray')}</div>
                        <div className="set-field-desc">{t('setCloseToTrayDesc')}</div>
                      </div>
                    </div>
                    <button
                      className="set-switch"
                      role="switch"
                      aria-checked={closeToTray.enabled}
                      aria-label={t('setCloseToTray')}
                      onClick={() => {
                        const next = !closeToTray.enabled
                        setCloseToTray((prev) => ({ ...prev, enabled: next }))
                        void window.aiOffice
                          .setCloseToTray?.(next)
                          .then((state) => setCloseToTray(state))
                          .catch(() => {})
                      }}
                    />
                  </div>
                )}
                {launchAtLogin.supported && (
                  <div className="set-field">
                    <div className="set-field-text">
                      <div className="set-field-stack">
                        <div className="set-field-label">{t('setLaunchAtLogin')}</div>
                        <div className="set-field-desc">{t('setLaunchAtLoginDesc')}</div>
                      </div>
                    </div>
                    <button
                      className="set-switch"
                      role="switch"
                      aria-checked={launchAtLogin.enabled}
                      aria-label={t('setLaunchAtLogin')}
                      onClick={() => {
                        const next = !launchAtLogin.enabled
                        setLaunchAtLogin((prev) => ({ ...prev, enabled: next }))
                        void window.aiOffice
                          .setLaunchAtLogin?.(next)
                          .then((state) => setLaunchAtLogin(state))
                          .catch(() => {})
                      }}
                    />
                  </div>
                )}
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-label">{t('setRestoreSession')}</div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={restoreSessionOn}
                    aria-label={t('setRestoreSession')}
                    onClick={() => {
                      const next = !restoreSessionOn
                      setRestoreSessionOn(next)
                      void window.aiOffice.setRestoreLastSession?.(next).catch(() => {})
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setTabSleep')}</div>
                      <div className="set-field-desc">{t('setTabSleepDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={tabSleepOn}
                    aria-label={t('setTabSleep')}
                    onClick={() => {
                      const next = !tabSleepOn
                      setTabSleepOn(next)
                      void window.aiOffice.setTabSleepEnabled?.(next).catch(() => {})
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setStayOnHome')}</div>
                      <div className="set-field-desc">{t('setStayOnHomeDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={stayOnHomeOn}
                    aria-label={t('setStayOnHome')}
                    onClick={() => {
                      const next = !stayOnHomeOn
                      setStayOnHomeOn(next)
                      void window.aiOffice.setStayOnHome?.(next).catch(() => {})
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setAnalytics')}</div>
                      <div className="set-field-desc">
                        {t('setAnalyticsShort')}
                        <button
                          type="button"
                          className="set-desc-more"
                          aria-expanded={analyticsDetailsOpen}
                          onClick={() => setAnalyticsDetailsOpen((open) => !open)}
                        >
                          {t('setDetails')}
                        </button>
                      </div>
                      <div
                        className={`set-intg-accordion${analyticsDetailsOpen ? ' is-open' : ''}`}
                        aria-hidden={!analyticsDetailsOpen}
                      >
                        <div className="set-intg-accordion-inner">
                          <div className="set-field-desc">{t('setAnalyticsDesc')}</div>
                        </div>
                      </div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={analyticsOn}
                    aria-label={t('setAnalytics')}
                    disabled={analyticsSaving}
                    onClick={() => {
                      const next = !analyticsOn
                      setAnalyticsSaving(true)
                      void window.aiOffice
                        .setAnalyticsEnabled(next)
                        .then((persisted) => {
                          if (persisted) setAnalyticsOn(next)
                        })
                        .catch(() => {})
                        .finally(() => setAnalyticsSaving(false))
                    }}
                  />
                </div>
              </>
            )}
            {section === 'integrations' && (
              <IntegrationsPane t={t} onStatus={(st) => onSkillUpdateDue?.(skillUpdateDue(st))} />
            )}
            {section === 'about' && (
              <>
                <h3 className="set-pane-title">{t('setSecAbout')}</h3>
                <Field label={t('versionLabel')} value={appVersion || '—'} />
                {updateState && (
                  <div className="set-field">
                    <div className="set-field-text">
                      <label className="set-field-label">{t('setUpdateAvailableLabel')}</label>
                    </div>
                    {updateState.phase === 'downloading' ? (
                      <span className="set-field-value">
                        {t('setUpdateDownloading', { percent: Math.round(updateState.percent) })}
                      </span>
                    ) : (
                      <button
                        type="button"
                        className="set-update-btn"
                        onClick={() => void window.aiOffice.openUpdateDialog?.()}
                      >
                        {updateState.phase === 'downloaded'
                          ? t('setUpdateRestart')
                          : t('setUpdateTo', { version: updateState.version })}
                      </button>
                    )}
                  </div>
                )}
                <div className="set-field">
                  <div className="set-field-text">
                    <label className="set-field-label">{t('updateChannel')}</label>
                  </div>
                  <Dropdown
                    className="set-dd"
                    value={channel}
                    ariaLabel={t('updateChannel')}
                    options={CHANNEL_OPTIONS.map((opt) => ({
                      value: opt.value,
                      label: t(opt.labelKey),
                    }))}
                    onPick={(v) => {
                      const next = v === 'beta' ? 'beta' : 'stable'
                      setChannel(next)
                      void window.aiOffice.setUpdateChannel(next)
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setAutoUpdateCheck')}</div>
                      <div className="set-field-desc">{t('setAutoUpdateCheckDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={autoUpdateCheckOn}
                    aria-label={t('setAutoUpdateCheck')}
                    onClick={() => {
                      const next = !autoUpdateCheckOn
                      setAutoUpdateCheckOn(next)
                      void window.aiOffice.setAutoUpdateCheck?.(next).catch(() => {})
                    }}
                  />
                </div>
                <div className="set-field">
                  <div className="set-field-text">
                    <div className="set-field-stack">
                      <div className="set-field-label">{t('setSilentInstall')}</div>
                      <div className="set-field-desc">{t('setSilentInstallDesc')}</div>
                    </div>
                  </div>
                  <button
                    className="set-switch"
                    role="switch"
                    aria-checked={silentInstallOn}
                    aria-label={t('setSilentInstall')}
                    onClick={() => {
                      const next = !silentInstallOn
                      setSilentInstallOn(next)
                      void window.aiOffice.setSilentInstallUpdate?.(next).catch(() => {})
                    }}
                  />
                </div>
              </>
            )}
          </div>
        </div>
      </div>
    </div>
  )
}
