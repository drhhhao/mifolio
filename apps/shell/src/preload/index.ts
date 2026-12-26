import { contextBridge, ipcRenderer, webUtils, webFrame } from 'electron'
import type { IpcRendererEvent } from 'electron'
import {
  MEASUREMENT_UNIT_CHANNELS,
  isMeasurementUnit,
  isMeasurementUnitState,
} from '@mifolio/ui/measurement'
import type { AiSettings, CodexModelCatalog } from '@mifolio/ai-provider/browser'
import { installDropOpenBridge } from '@mifolio/electron-utils/drop-open'
import type { UpdateUiState } from '../shared/update-api'
import { normalizeAiPanelPrefs } from '@mifolio/ui/ai-panel-prefs'
import type {
  AccountLoginEvent,
  AccountStatus,
  CloudProjectsSnapshot,
  DefaultAppStatus,
  FolderListing,
  FolderRoot,
  MoveResult,
  AuthorNameSetting,
  HomeApi,
  RecentEntry,
  RecentPage,
  RenameResult,
  UiLanguage,
  FileSearchPage,
  FileSearchRerank,
  FileSearchSettings,
} from '../shared/home-api'
import type { ProjectApi } from '@mifolio/project-store'
import { HOME_CHANNELS } from '../shared/home-api'
import { INTEGRATIONS_CHANNELS } from '../shared/integrations-api'
import type {
  IntegrationsApi,
  IntegrationsStatus,
  LegacySweepResult,
  SkillInstallState,
} from '../shared/integrations-api'
import type { FoundSkill, RecommendedSkill } from '../shared/found-skill'
import type { DetachedStripInfo, DockPreview, TabsApi, TabSummary } from '../shared/tabs-api'
import { TABS_CHANNELS } from '../shared/tabs-api'
import { SIDEBAR_CHANNELS, sanitizeSidebarState } from '../shared/sidebar-api'
import type {
  SidebarApi,
  SidebarMenuAction,
  SidebarMotionPayload,
  SidebarShortcutCommand,
} from '../shared/sidebar-api'
import { EXTERNAL_SYNC_CHANNELS } from '../shared/external-sync-api'
import type { ExternalSyncApi, ExternalSyncSnapshot } from '../shared/external-sync-api'
import type { RecoveryManifestEntry } from '@mifolio/electron-utils'
import type { CRASH_RECOVERY_CHANNELS as MainCrashRecoveryChannels } from '../main/crash-recovery-registry'

const UI_LANGUAGES: readonly UiLanguage[] = [
  'zh',
  'en',
  'ja',
  'ko',
  'fr',
  'de',
  'es',
  'th',
  'id',
  'ru',
  'ar',
  'pt',
  'it',
  'pl',
  'cs',
  'nl',
  'ms',
  'he',
  'hi',
  'zh-TW',
  'vi',
  'tr',
  'hu',
]

function isUiLanguage(value: unknown): value is UiLanguage {
  return UI_LANGUAGES.includes(value as UiLanguage)
}

const EMPTY_PAGE: RecentPage = { entries: [], total: 0, totalAll: 0 }

function asRecentPage(result: unknown): RecentPage {
  if (result && typeof result === 'object' && Array.isArray((result as RecentPage).entries)) {
    return result as RecentPage
  }
  return EMPTY_PAGE
}

const EMPTY_SEARCH: FileSearchPage = {
  hits: [],
  total: 0,
  index: { indexed: 0, pending: 0, scanning: false },
}

function asSearchPage(result: unknown): FileSearchPage {
  if (result && typeof result === 'object' && Array.isArray((result as FileSearchPage).hits)) {
    return result as FileSearchPage
  }
  return EMPTY_SEARCH
}

function normalizeDefaultAppStatus(result: unknown): DefaultAppStatus {
  const r = (result ?? {}) as Partial<DefaultAppStatus>
  const state = r.state
  return {
    state: state === 'default' || state === 'other' || state === 'unknown' ? state : 'unsupported',
    others: Array.isArray(r.others) ? r.others.filter((x) => typeof x === 'string') : [],
    manualOnly: r.manualOnly === true,
  }
}

function normalizeAuthorNameSetting(result: unknown): AuthorNameSetting {
  const r = (result ?? {}) as Partial<AuthorNameSetting>
  return {
    value: typeof r.value === 'string' ? r.value : '',
    fallback: typeof r.fallback === 'string' ? r.fallback : '',
  }
}

// a Settings request (menu click, Cmd+,) can land before Home has subscribed
const pendingOpenSettings: Array<{ section: string }> = []
ipcRenderer.on(HOME_CHANNELS.openSettings, (_event, target: { section: string }) => {
  if (ipcRenderer.listenerCount(HOME_CHANNELS.openSettings) === 1) pendingOpenSettings.push(target)
})

const homeApi: HomeApi = {
  async recents(query) {
    return asRecentPage(await ipcRenderer.invoke(HOME_CHANNELS.recents, query))
  },
  async searchFiles(query) {
    return asSearchPage(await ipcRenderer.invoke(HOME_CHANNELS.searchFiles, query))
  },
  async rerankSearch(query) {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.rerankSearch, query)
    return result && typeof result === 'object' && Array.isArray((result as FileSearchRerank).order)
      ? (result as FileSearchRerank)
      : null
  },
  async getFileSearchSettings() {
    return (await ipcRenderer.invoke(HOME_CHANNELS.getFileSearchSettings)) as FileSearchSettings
  },
  async setFileSearchSettings(patch) {
    return (await ipcRenderer.invoke(
      HOME_CHANNELS.setFileSearchSettings,
      patch,
    )) as FileSearchSettings
  },
  async testFileSearchRerank(input) {
    const raw = ((await ipcRenderer.invoke(HOME_CHANNELS.testFileSearchRerank, input)) ?? {}) as {
      ok?: unknown
      error?: unknown
    }
    return raw.ok === true
      ? { ok: true }
      : { ok: false, error: typeof raw.error === 'string' ? raw.error : 'Connection failed' }
  },
  async starred(query) {
    return asRecentPage(await ipcRenderer.invoke(HOME_CHANNELS.starred, query))
  },
  async starredGroups() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.starredGroups)
    return Array.isArray(result) ? result.filter((g): g is string => typeof g === 'string') : []
  },
  async setStarredGroup(paths, group) {
    await ipcRenderer.invoke(HOME_CHANNELS.setStarredGroup, paths, group)
  },
  async statPaths(paths) {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.statPaths, paths)
    return Array.isArray(result) ? (result as RecentEntry[]) : []
  },
  async toggleStar(path) {
    if (typeof path !== 'string' || !path) throw new Error('Invalid path.')
    await ipcRenderer.invoke(HOME_CHANNELS.toggleStar, path)
  },
  async openHelp() {
    await ipcRenderer.invoke(HOME_CHANNELS.openHelp)
  },
  // knowledge-base ask panel (handlers live in the shell main, same process
  // that owns the index and the shared ai:stream registration)
  async kbList() {
    return ipcRenderer.invoke('kb:list')
  },
  async skillsList() {
    return ipcRenderer.invoke('ai:skills-list')
  },
  async skillText(name) {
    return ipcRenderer.invoke('ai:skill-text', name)
  },
  async openSkillsSettings() {
    await ipcRenderer.invoke('ai:open-skills-settings')
  },
  async kbSearch(query) {
    return ipcRenderer.invoke('kb:search', query)
  },
  async kbRead(path, offset) {
    return ipcRenderer.invoke('kb:read', { path, offset })
  },
  async kbGrantMention(path) {
    return ipcRenderer.invoke('kb:grant-mention', path)
  },
  async kbCreateDocument(request) {
    return ipcRenderer.invoke('kb:create-document', request)
  },
  async kbCliContext(sessionId) {
    return ipcRenderer.invoke('kb:cli-context', sessionId)
  },
  async kbRunCli(sessionId, request) {
    return ipcRenderer.invoke('kb:run-cli', { sessionId, ...request })
  },
  async pickAttachments() {
    return ipcRenderer.invoke('files:pick')
  },
  async addAttachmentPaths(paths) {
    return ipcRenderer.invoke('files:add', paths)
  },
  async addPastedImage(data, ext) {
    return ipcRenderer.invoke('files:add-pasted-image', data, ext)
  },
  async readAttachment(path, offset, maxChars) {
    return ipcRenderer.invoke('files:read', path, offset, maxChars)
  },
  async readAttachmentImage(path) {
    return ipcRenderer.invoke('files:read-image', path)
  },
  async aiGetSettings() {
    return ipcRenderer.invoke('ai:get-settings')
  },
  async aiStream(request) {
    await ipcRenderer.invoke('ai:stream', request)
  },
  async aiStreamCancel(requestId) {
    await ipcRenderer.invoke('ai:stream-cancel', requestId)
  },
  onAiStream(handler) {
    const listener = (_event: Electron.IpcRendererEvent, chunk: unknown) => handler(chunk as never)
    ipcRenderer.on('ai:stream-chunk', listener)
    return () => ipcRenderer.removeListener('ai:stream-chunk', listener)
  },
  async aiGskStatus() {
    return ipcRenderer.invoke('ai:gsk-status')
  },
  async openPath(path, opts) {
    if (typeof path !== 'string' || !path) throw new Error('Invalid path.')
    const cleanOpts =
      opts && typeof opts.page === 'number' && Number.isSafeInteger(opts.page) && opts.page >= 1
        ? { page: opts.page }
        : undefined
    await ipcRenderer.invoke(HOME_CHANNELS.openPath, path, cleanOpts)
  },
  async browse() {
    await ipcRenderer.invoke(HOME_CHANNELS.browse)
  },
  async newDoc(opts) {
    await ipcRenderer.invoke(HOME_CHANNELS.newDoc, opts)
  },
  async newSheet(opts) {
    await ipcRenderer.invoke(HOME_CHANNELS.newSheet, opts)
  },
  async newSlide(opts) {
    await ipcRenderer.invoke(HOME_CHANNELS.newSlide, opts)
  },
  async newMarkdown(opts) {
    await ipcRenderer.invoke(HOME_CHANNELS.newMarkdown, opts)
  },
  async newWhiteboard(opts) {
    await ipcRenderer.invoke(HOME_CHANNELS.newWhiteboard, opts)
  },
  async newHtml(opts) {
    await ipcRenderer.invoke(HOME_CHANNELS.newHtml, opts)
  },
  async newPdf(opts) {
    await ipcRenderer.invoke(HOME_CHANNELS.newPdf, opts)
  },
  async removeRecent(paths) {
    await ipcRenderer.invoke(HOME_CHANNELS.removeRecent, paths)
  },
  async unstarPaths(paths) {
    await ipcRenderer.invoke(HOME_CHANNELS.unstarPaths, paths)
  },
  async starFolderFiles(dir) {
    const count: unknown = await ipcRenderer.invoke(HOME_CHANNELS.starFolderFiles, dir)
    return typeof count === 'number' ? count : 0
  },
  async revealPath(path) {
    if (typeof path !== 'string' || !path) throw new Error('Invalid path.')
    await ipcRenderer.invoke(HOME_CHANNELS.revealPath, path)
  },
  async renameFile(path, newName) {
    if (typeof path !== 'string' || !path) throw new Error('Invalid path.')
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.renameFile, path, newName)
    return (result ?? { ok: false, error: 'Rename failed' }) as RenameResult
  },
  async duplicateFile(path) {
    if (typeof path !== 'string' || !path) throw new Error('Invalid path.')
    await ipcRenderer.invoke(HOME_CHANNELS.duplicateFile, path)
  },
  async deleteFiles(paths) {
    await ipcRenderer.invoke(HOME_CHANNELS.deleteFiles, paths)
  },
  async folderRoots() {
    return (await ipcRenderer.invoke(HOME_CHANNELS.folderRoots)) as FolderRoot[]
  },
  async addFolderRoot() {
    return (await ipcRenderer.invoke(HOME_CHANNELS.addFolderRoot)) as FolderRoot | null
  },
  async dropFolderRoots(paths) {
    return (await ipcRenderer.invoke(HOME_CHANNELS.dropFolderRoots, paths)) as FolderRoot[]
  },
  async removeFolderRoot(path) {
    await ipcRenderer.invoke(HOME_CHANNELS.removeFolderRoot, path)
  },
  pathForFile(file) {
    return webUtils.getPathForFile(file)
  },
  async listFolder(dir) {
    return (await ipcRenderer.invoke(HOME_CHANNELS.listFolder, dir)) as FolderListing
  },
  async createFolder(parent, name) {
    return (await ipcRenderer.invoke(HOME_CHANNELS.createFolder, parent, name)) as RenameResult
  },
  async renameFolder(dir, newName) {
    return (await ipcRenderer.invoke(HOME_CHANNELS.renameFolder, dir, newName)) as RenameResult
  },
  async movePaths(paths, targetDir, onConflict) {
    return (await ipcRenderer.invoke(
      HOME_CHANNELS.movePaths,
      paths,
      targetDir,
      onConflict,
    )) as MoveResult
  },
  async deleteFolder(dir) {
    await ipcRenderer.invoke(HOME_CHANNELS.deleteFolder, dir)
  },
  onFolderChanged(handler) {
    const listener = (_event: IpcRendererEvent, dirs: unknown) => {
      if (Array.isArray(dirs)) handler(dirs.filter((d): d is string => typeof d === 'string'))
    }
    ipcRenderer.on(HOME_CHANNELS.folderChanged, listener)
    return () => ipcRenderer.removeListener(HOME_CHANNELS.folderChanged, listener)
  },
  async openTrash() {
    await ipcRenderer.invoke(HOME_CHANNELS.openTrash)
  },
  async getLanguage() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getLanguage)
    return isUiLanguage(result) ? result : 'zh'
  },
  async setLanguage(lang) {
    if (!isUiLanguage(lang)) throw new Error('Invalid language.')
    await ipcRenderer.invoke(HOME_CHANNELS.setLanguage, lang)
  },
  async getUpdateChannel() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getUpdateChannel)
    return result === 'beta' ? 'beta' : 'stable'
  },
  async setUpdateChannel(channel) {
    // validated inline: a runtime import from ../shared/update-api would be
    // shared with the update.ts preload entry and get split into a chunk,
    // which sandboxed preload scripts cannot load (window.aiOffice would
    // silently disappear). Preload entries must stay single-file bundles.
    if (channel !== 'stable' && channel !== 'beta') throw new Error('Invalid update channel.')
    await ipcRenderer.invoke(HOME_CHANNELS.setUpdateChannel, channel)
  },
  async getAutoUpdateCheck() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getAutoUpdateCheck)
    return result !== false
  },
  async setAutoUpdateCheck(on) {
    if (typeof on !== 'boolean') throw new Error('Invalid update check setting.')
    await ipcRenderer.invoke(HOME_CHANNELS.setAutoUpdateCheck, on)
  },
  async getSilentInstallUpdate() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getSilentInstallUpdate)
    return result === true
  },
  async setSilentInstallUpdate(on) {
    if (typeof on !== 'boolean') throw new Error('Invalid silent install setting.')
    await ipcRenderer.invoke(HOME_CHANNELS.setSilentInstallUpdate, on)
  },
  async accountStatus() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.accountStatus)
    return (result ?? { loggedIn: false }) as AccountStatus
  },
  async accountLogin() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.accountLogin)
    return result === true
  },
  onOpenSettings(handler) {
    const listener = (_event: IpcRendererEvent, target: { section: string }) => handler(target)
    ipcRenderer.on(HOME_CHANNELS.openSettings, listener)
    for (const target of pendingOpenSettings.splice(0)) handler(target)
    return () => ipcRenderer.removeListener(HOME_CHANNELS.openSettings, listener)
  },
  onAccountLogin(handler) {
    const listener = (_event: IpcRendererEvent, ev: AccountLoginEvent) => handler(ev)
    ipcRenderer.on(HOME_CHANNELS.accountLoginEvent, listener)
    return () => ipcRenderer.removeListener(HOME_CHANNELS.accountLoginEvent, listener)
  },
  async openLoginUrl() {
    await ipcRenderer.invoke(HOME_CHANNELS.accountLoginOpenUrl)
  },
  async accountLogout() {
    await ipcRenderer.invoke(HOME_CHANNELS.accountLogout)
  },
  async getAppVersion() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getAppVersion)
    return typeof result === 'string' ? result : ''
  },
  async getUpdateState() {
    const result: unknown = await ipcRenderer.invoke('update:get-state')
    return (result as UpdateUiState | null) ?? null
  },
  async openUpdateDialog() {
    const result: unknown = await ipcRenderer.invoke('update:open-for-update')
    return result === true
  },
  onUpdateStateChanged(handler: (state: UpdateUiState) => void) {
    const listener = (_e: IpcRendererEvent, state: UpdateUiState) => handler(state)
    ipcRenderer.on('update:state-changed', listener)
    return () => ipcRenderer.removeListener('update:state-changed', listener)
  },
  async claimSplash() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.splashClaim)
    return result === true
  },
  splashDone() {
    ipcRenderer.send(HOME_CHANNELS.splashDone)
  },
  async onboardingSeen() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.onboardingSeen)
    return result === true
  },
  async setOnboardingSeen() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.setOnboardingSeen)
    return result === true
  },
  async getUiScale() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getUiScale)
    return typeof result === 'number' && result > 0 ? result : 1
  },
  async setUiScale(scale) {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.setUiScale, scale)
    return typeof result === 'number' && result > 0 ? result : 1
  },
  onUiScaleChanged(handler) {
    const listener = (_event: Electron.IpcRendererEvent, scale: unknown) => {
      if (typeof scale === 'number' && scale > 0) handler(scale)
    }
    ipcRenderer.on(HOME_CHANNELS.uiScaleChanged, listener)
    return () => ipcRenderer.removeListener(HOME_CHANNELS.uiScaleChanged, listener)
  },
  async getTheme() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getTheme)
    return result === 'dark' || result === 'light' ? result : 'system'
  },
  async setTheme(theme) {
    if (theme !== 'light' && theme !== 'dark' && theme !== 'system')
      throw new Error('Invalid theme.')
    await ipcRenderer.invoke(HOME_CHANNELS.setTheme, theme)
  },
  async getDocumentTheme() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getDocumentTheme)
    return result === 'dark' || result === 'light' ? result : 'follow'
  },
  async setDocumentTheme(theme) {
    if (theme !== 'light' && theme !== 'dark' && theme !== 'follow')
      throw new Error('Invalid document theme.')
    await ipcRenderer.invoke(HOME_CHANNELS.setDocumentTheme, theme)
  },
  async getMeasurementUnit() {
    const result: unknown = await ipcRenderer.invoke(MEASUREMENT_UNIT_CHANNELS.get)
    if (!isMeasurementUnitState(result)) throw new Error('Invalid measurement unit state.')
    return result
  },
  async setMeasurementUnit(unit) {
    if (unit !== null && !isMeasurementUnit(unit)) throw new Error('Invalid measurement unit.')
    const result: unknown = await ipcRenderer.invoke(MEASUREMENT_UNIT_CHANNELS.set, unit)
    if (!isMeasurementUnitState(result)) throw new Error('Invalid measurement unit state.')
    return result
  },
  async getAutoSaveDefault() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getAutoSaveDefault)
    const r = result as { on?: unknown; updatedAt?: unknown } | null
    return {
      on: r?.on === true,
      updatedAt: typeof r?.updatedAt === 'number' ? r.updatedAt : 0,
    }
  },
  async getCsvImportLimit() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getCsvImportLimit)
    return typeof result === 'number' ? result : 0
  },
  async setCsvImportLimit(mb) {
    if (typeof mb !== 'number' || !Number.isInteger(mb))
      throw new Error('Invalid CSV import limit.')
    await ipcRenderer.invoke(HOME_CHANNELS.setCsvImportLimit, mb)
  },
  async getCloseToTray() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getCloseToTray)
    if (result && typeof result === 'object') {
      const r = result as { supported?: unknown; enabled?: unknown }
      return { supported: r.supported === true, enabled: r.enabled === true }
    }
    return { supported: false, enabled: false }
  },
  async setCloseToTray(on) {
    if (typeof on !== 'boolean') throw new Error('Invalid close-to-tray setting.')
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.setCloseToTray, on)
    if (result && typeof result === 'object') {
      const r = result as { supported?: unknown; enabled?: unknown }
      return { supported: r.supported === true, enabled: r.enabled === true }
    }
    return { supported: false, enabled: false }
  },
  async getLaunchAtLogin() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getLaunchAtLogin)
    if (result && typeof result === 'object') {
      const r = result as { supported?: unknown; enabled?: unknown }
      return { supported: r.supported === true, enabled: r.enabled === true }
    }
    return { supported: false, enabled: false }
  },
  async setLaunchAtLogin(on) {
    if (typeof on !== 'boolean') throw new Error('Invalid launch-at-login setting.')
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.setLaunchAtLogin, on)
    if (result && typeof result === 'object') {
      const r = result as { supported?: unknown; enabled?: unknown }
      return { supported: r.supported === true, enabled: r.enabled === true }
    }
    return { supported: false, enabled: false }
  },
  onLaunchAtLoginChanged(handler) {
    const listener = (_event: IpcRendererEvent, enabled: unknown) => {
      if (typeof enabled === 'boolean') handler(enabled)
    }
    ipcRenderer.on(HOME_CHANNELS.launchAtLoginChanged, listener)
    return () => ipcRenderer.removeListener(HOME_CHANNELS.launchAtLoginChanged, listener)
  },
  async getTabSleepEnabled() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getTabSleepEnabled)
    return result !== false
  },
  async setTabSleepEnabled(on) {
    if (typeof on !== 'boolean') throw new Error('Invalid tab sleep setting.')
    await ipcRenderer.invoke(HOME_CHANNELS.setTabSleepEnabled, on)
  },
  async getStayOnHome() {
    return (await ipcRenderer.invoke(HOME_CHANNELS.getStayOnHome)) === true
  },
  async setStayOnHome(on) {
    if (typeof on !== 'boolean') throw new Error('Invalid stay-on-Home setting.')
    await ipcRenderer.invoke(HOME_CHANNELS.setStayOnHome, on)
  },
  async getRestoreLastSession() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getRestoreLastSession)
    return result === true
  },
  async setRestoreLastSession(on) {
    if (typeof on !== 'boolean') throw new Error('Invalid restore session setting.')
    await ipcRenderer.invoke(HOME_CHANNELS.setRestoreLastSession, on)
  },
  async getExcludedFolders() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getExcludedFolders)
    return Array.isArray(result) ? (result as string[]) : []
  },
  async setExcludedFolders(paths) {
    if (!Array.isArray(paths)) throw new Error('Invalid excluded folders list.')
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.setExcludedFolders, paths)
    return Array.isArray(result) ? (result as string[]) : []
  },
  async pickExcludedFolder() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.pickExcludedFolder)
    return typeof result === 'string' ? result : null
  },
  async setAutoSaveDefault(on) {
    if (typeof on !== 'boolean') throw new Error('Invalid AutoSave default.')
    await ipcRenderer.invoke(HOME_CHANNELS.setAutoSaveDefault, on)
  },
  async getMcpStatus() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getMcpStatus)
    const r = result as {
      running?: unknown
      enabled?: unknown
      port?: unknown
      background?: unknown
      logging?: unknown
      url?: unknown
      capabilities?: unknown
      error?: unknown
    } | null
    return {
      running: r?.running === true,
      enabled: r?.enabled === true,
      port: typeof r?.port === 'number' ? r.port : 3093,
      background: r?.background === true,
      logging: r?.logging === true,
      url: typeof r?.url === 'string' ? r.url : null,
      capabilities: Array.isArray(r?.capabilities)
        ? r.capabilities.filter((c): c is string => typeof c === 'string')
        : ['docs'],
      ...(typeof r?.error === 'string' ? { error: r.error } : {}),
    }
  },
  async setMcpSettings(patch: {
    enabled?: boolean
    port?: number
    background?: boolean
    logging?: boolean
  }) {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.setMcpSettings, patch)
    const r = result as {
      running?: unknown
      enabled?: unknown
      port?: unknown
      background?: unknown
      logging?: unknown
      url?: unknown
      capabilities?: unknown
      error?: unknown
    } | null
    return {
      running: r?.running === true,
      enabled: r?.enabled === true,
      port: typeof r?.port === 'number' ? r.port : 3093,
      background: r?.background === true,
      logging: r?.logging === true,
      url: typeof r?.url === 'string' ? r.url : null,
      capabilities: Array.isArray(r?.capabilities)
        ? r.capabilities.filter((c): c is string => typeof c === 'string')
        : ['docs'],
      ...(typeof r?.error === 'string' ? { error: r.error } : {}),
    }
  },
  async getMcpLogs() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getMcpLogs)
    return Array.isArray(result) ? result.filter((l): l is string => typeof l === 'string') : []
  },
  async clearMcpLogs() {
    await ipcRenderer.invoke(HOME_CHANNELS.clearMcpLogs)
  },
  async openMcpLogFile() {
    await ipcRenderer.invoke(HOME_CHANNELS.openMcpLogFile)
  },
  async getAnalyticsEnabled() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getAnalyticsEnabled)
    return result !== false
  },
  async setAnalyticsEnabled(enabled) {
    if (typeof enabled !== 'boolean') throw new Error('Invalid analytics consent.')
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.setAnalyticsEnabled, enabled)
    return result === true
  },
  async getLegacyImportPrompt() {
    return (await ipcRenderer.invoke(HOME_CHANNELS.getLegacyImportPrompt)) !== false
  },
  async setLegacyImportPrompt(prompt) {
    return (await ipcRenderer.invoke(HOME_CHANNELS.setLegacyImportPrompt, prompt)) !== false
  },
  getPdfDefaultZoom: () => ipcRenderer.invoke(HOME_CHANNELS.getPdfDefaultZoom),
  setPdfDefaultZoom: (zoom) => ipcRenderer.invoke(HOME_CHANNELS.setPdfDefaultZoom, zoom),
  async getAuthorName() {
    return normalizeAuthorNameSetting(await ipcRenderer.invoke(HOME_CHANNELS.getAuthorName))
  },
  async setAuthorName(value) {
    return normalizeAuthorNameSetting(await ipcRenderer.invoke(HOME_CHANNELS.setAuthorName, value))
  },
  async getAiPanelPrefs() {
    return normalizeAiPanelPrefs(await ipcRenderer.invoke(HOME_CHANNELS.getAiPanelPrefs))
  },
  async setAiPanelPrefs(patch) {
    return normalizeAiPanelPrefs(await ipcRenderer.invoke(HOME_CHANNELS.setAiPanelPrefs, patch))
  },
  async getDefaultSaveDir() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.getDefaultSaveDir)
    return typeof result === 'string' ? result : ''
  },
  async getDefaultAppStatus() {
    return normalizeDefaultAppStatus(await ipcRenderer.invoke(HOME_CHANNELS.getDefaultAppStatus))
  },
  async setDefaultApp() {
    return normalizeDefaultAppStatus(await ipcRenderer.invoke(HOME_CHANNELS.setDefaultApp))
  },
  async pickDefaultSaveDir() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.pickDefaultSaveDir)
    return typeof result === 'string' && result ? result : null
  },
  onThemeChanged(handler) {
    const listener = (_event: Electron.IpcRendererEvent, theme: unknown) => {
      if (theme === 'light' || theme === 'dark' || theme === 'system') handler(theme)
    }
    ipcRenderer.on('app:theme-changed', listener)
    return () => ipcRenderer.removeListener('app:theme-changed', listener)
  },
  onDocumentThemeChanged(handler) {
    const listener = (_event: Electron.IpcRendererEvent, theme: unknown) => {
      if (theme === 'light' || theme === 'dark' || theme === 'follow') handler(theme)
    }
    ipcRenderer.on('app:document-theme-changed', listener)
    return () => ipcRenderer.removeListener('app:document-theme-changed', listener)
  },
  async openGenTeam() {
    await ipcRenderer.invoke(HOME_CHANNELS.openGenTeam)
  },
  async openCreditUsage() {
    await ipcRenderer.invoke(HOME_CHANNELS.openCreditUsage)
  },
  async openGitHubRepo() {
    await ipcRenderer.invoke(HOME_CHANNELS.openGitHubRepo)
  },
  async githubStars() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.githubStars)
    return typeof result === 'number' && Number.isFinite(result) ? result : null
  },
  async starPromptShouldShow() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.starPromptShouldShow)
    const raw = (result ?? {}) as { show?: unknown; docOpens?: unknown }
    return {
      show: raw.show === true,
      docOpens:
        typeof raw.docOpens === 'number' && Number.isFinite(raw.docOpens) ? raw.docOpens : 0,
    }
  },
  async starPromptAction(action) {
    if (action !== 'starred' && action !== 'later') throw new Error('Invalid star prompt action.')
    await ipcRenderer.invoke(HOME_CHANNELS.starPromptAction, action)
  },
  async cloudProjectsCached() {
    const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.cloudProjectsCached)
    return asCloudProjectsSnapshot(result)
  },
  async cloudProjectsSync() {
    // failures (network / CLI) resolve to null so the renderer keeps whatever it has
    try {
      const result: unknown = await ipcRenderer.invoke(HOME_CHANNELS.cloudProjects)
      return asCloudProjectsSnapshot(result)
    } catch {
      return null
    }
  },
  async openCloudProject(projectUrl) {
    if (typeof projectUrl !== 'string' || !projectUrl) throw new Error('Invalid project URL.')
    await ipcRenderer.invoke(HOME_CHANNELS.openCloudProject, projectUrl)
  },
  // AI settings channels are registered once by the shell's aggregated docs handlers
  onAiSettingsChanged(handler) {
    const listener = () => handler()
    ipcRenderer.on('ai:settings-changed', listener)
    return () => ipcRenderer.removeListener('ai:settings-changed', listener)
  },
  async getAiSettings() {
    return (await ipcRenderer.invoke('ai:get-settings')) as AiSettings
  },
  async setAiSettings(settings) {
    await ipcRenderer.invoke('ai:set-settings', settings)
  },
  getAiProviders() {
    return []
  },
  async getCodexModels(cliPath) {
    return (await ipcRenderer.invoke('ai:codex-models', cliPath)) as CodexModelCatalog
  },
  async getCustomModels(baseUrl, apiKey, api) {
    return (await ipcRenderer.invoke('ai:custom-models', {
      baseUrl,
      apiKey,
      ...(api ? { api } : {}),
    })) as CodexModelCatalog
  },
  async testAiSettings(settings) {
    const result: unknown = await ipcRenderer.invoke('ai:chat', {
      settings,
      system: 'You are a connectivity test. Reply with the single word OK.',
      user: 'ping',
    })
    const raw = (result ?? {}) as { ok?: unknown; error?: unknown }
    return raw.ok === true
      ? { ok: true }
      : { ok: false, error: typeof raw.error === 'string' ? raw.error : 'Connection failed' }
  },
  getAiMediaProviders() {
    return []
  },
  getAiSearchProviders() {
    return []
  },
  async testAiSearchSettings(input) {
    const raw = ((await ipcRenderer.invoke('ai:search-test', input)) ?? {}) as {
      ok?: unknown
      error?: unknown
    }
    return raw.ok === true
      ? { ok: true }
      : { ok: false, error: typeof raw.error === 'string' ? raw.error : 'Connection failed' }
  },
  async testAiMediaSettings(input) {
    const raw = ((await ipcRenderer.invoke('ai:media-test', input)) ?? {}) as {
      ok?: unknown
      error?: unknown
    }
    return raw.ok === true
      ? { ok: true }
      : { ok: false, error: typeof raw.error === 'string' ? raw.error : 'Connection failed' }
  },
}

function asCloudProjectsSnapshot(result: unknown): CloudProjectsSnapshot | null {
  if (
    result &&
    typeof result === 'object' &&
    Array.isArray((result as CloudProjectsSnapshot).projects)
  ) {
    return result as CloudProjectsSnapshot
  }
  return null
}

contextBridge.exposeInMainWorld('aiOffice', homeApi)

/**
 * Model file naming.
 *
 * The same channel the editor apps expose under this name, so the shared
 * client (`@mifolio/ui`) finds one bridge wherever it runs.
 *
 * A global of its own rather than part of `aiOffice`: `aiOffice` is the
 * shell's home API, and an editor window that reused the name would shadow it
 * there — `window.aiOffice.setTheme` would vanish with it.
 */
const aiNamingApi = {
  suggestFileName(input: { content: string }) {
    return ipcRenderer.invoke('ai:suggest-file-name', input)
  },
}

contextBridge.exposeInMainWorld('aiNamingApi', aiNamingApi)

// The same project:* channels the editor preloads use; the home screen's
// knowledge-base ask panel keeps its thread through them. The handlers are
// registered once by the docs main process in shell mode (registerProjectIpc).
const projectApi: ProjectApi = {
  resolveChat: (args) => ipcRenderer.invoke('project:resolveChat', args),
  appendChat: (args) => ipcRenderer.invoke('project:appendChat', args),
  loadChat: (args) => ipcRenderer.invoke('project:loadChat', args),
  rebindChat: (args) => ipcRenderer.invoke('project:rebindChat', args),
  listChats: (args) => ipcRenderer.invoke('project:listChats', args),
  deleteChat: (args) => ipcRenderer.invoke('project:deleteChat', args),
}

contextBridge.exposeInMainWorld('projectApi', projectApi)

const integrationsApi: IntegrationsApi = {
  async status() {
    return (await ipcRenderer.invoke(INTEGRATIONS_CHANNELS.status)) as IntegrationsStatus
  },
  async installSkill(target) {
    return (await ipcRenderer.invoke(
      INTEGRATIONS_CHANNELS.installSkill,
      target,
    )) as SkillInstallState
  },
  async uninstallSkill(agentId) {
    return (await ipcRenderer.invoke(
      INTEGRATIONS_CHANNELS.uninstallSkill,
      agentId,
    )) as SkillInstallState
  },
  async sweepLegacySkillCopies() {
    return (await ipcRenderer.invoke(
      INTEGRATIONS_CHANNELS.sweepLegacySkillCopies,
    )) as LegacySweepResult
  },
  async pickSkillDir(title) {
    const r: unknown = await ipcRenderer.invoke(INTEGRATIONS_CHANNELS.pickSkillDir, title)
    return typeof r === 'string' ? r : null
  },
  async saveSkillZip(title) {
    const r: unknown = await ipcRenderer.invoke(INTEGRATIONS_CHANNELS.saveSkillZip, title)
    return typeof r === 'string' ? r : null
  },
  async copyText(text) {
    await ipcRenderer.invoke(INTEGRATIONS_CHANNELS.copyText, text)
  },
  async listSkills() {
    return (await ipcRenderer.invoke(INTEGRATIONS_CHANNELS.listSkills)) as FoundSkill[]
  },
  async skillBody(path) {
    return (await ipcRenderer.invoke(INTEGRATIONS_CHANNELS.skillBody, path)) as string
  },
  async importSkillFolder(title) {
    const r: unknown = await ipcRenderer.invoke(INTEGRATIONS_CHANNELS.importSkillFolder, title)
    return (r as FoundSkill | null) ?? null
  },
  async importSkillZip(title) {
    const r: unknown = await ipcRenderer.invoke(INTEGRATIONS_CHANNELS.importSkillZip, title)
    return (r as FoundSkill | null) ?? null
  },
  async listRecommendedSkills() {
    return (await ipcRenderer.invoke(
      INTEGRATIONS_CHANNELS.listRecommendedSkills,
    )) as RecommendedSkill[]
  },
  async removeSkill(name) {
    await ipcRenderer.invoke(INTEGRATIONS_CHANNELS.removeSkill, name)
  },
  async installRecommendedSkill(name) {
    return (await ipcRenderer.invoke(
      INTEGRATIONS_CHANNELS.installRecommendedSkill,
      name,
    )) as FoundSkill
  },
}
contextBridge.exposeInMainWorld('aiOfficeIntegrations', integrationsApi)

// The page carries the interface scale as its zoom factor, while native menus
// and popups are placed in window DIPs.
function toDip(css: number): number {
  return Math.round(css * webFrame.getZoomFactor())
}

function atDip<T extends { x: number; y: number }>(point: T): T {
  return { ...point, x: toDip(point.x), y: toDip(point.y) }
}

const tabsApi: TabsApi = {
  async list() {
    const result: unknown = await ipcRenderer.invoke(TABS_CHANNELS.list)
    return Array.isArray(result) ? (result as TabSummary[]) : []
  },
  async activate(id) {
    await ipcRenderer.invoke(TABS_CHANNELS.activate, id)
  },
  async close(id) {
    await ipcRenderer.invoke(TABS_CHANNELS.close, id)
  },
  async showMenu(x, y) {
    await ipcRenderer.invoke(TABS_CHANNELS.showMenu, toDip(x), toDip(y))
  },
  async showNewMenu(x, y) {
    await ipcRenderer.invoke(TABS_CHANNELS.showNewMenu, toDip(x), toDip(y))
  },
  async showTabMenu(id, x, y) {
    await ipcRenderer.invoke(TABS_CHANNELS.showTabMenu, id, toDip(x), toDip(y))
  },
  async detach(id) {
    await ipcRenderer.invoke(TABS_CHANNELS.detach, id)
  },
  async tearOff(id, screenX, screenY) {
    const result: unknown = await ipcRenderer.invoke(TABS_CHANNELS.tearOff, id, screenX, screenY)
    return result === true
  },
  dragTornWindow(screenX, screenY, zone) {
    ipcRenderer.send(TABS_CHANNELS.dragTornWindow, screenX, screenY, zone)
  },
  async dockTornWindow(index) {
    await ipcRenderer.invoke(TABS_CHANNELS.dockTornWindow, index)
  },
  async endTornDrag() {
    await ipcRenderer.invoke(TABS_CHANNELS.endTornDrag)
  },
  onDockPreview(handler) {
    const listener = (_event: IpcRendererEvent, preview: DockPreview | null) =>
      // main measures the pointer in window DIPs; the strip lays out in CSS px
      handler(
        preview && typeof preview.x === 'number'
          ? { ...preview, x: preview.x / webFrame.getZoomFactor() }
          : null,
      )
    ipcRenderer.on(TABS_CHANNELS.dockPreview, listener)
    return () => ipcRenderer.removeListener(TABS_CHANNELS.dockPreview, listener)
  },
  reportDockIndex(index) {
    ipcRenderer.send(TABS_CHANNELS.dockIndex, index)
  },
  async showAppMenu(x, y) {
    await ipcRenderer.invoke(TABS_CHANNELS.showAppMenu, toDip(x), toDip(y))
  },
  async showScaleMenu(x, y) {
    await ipcRenderer.invoke(TABS_CHANNELS.showScaleMenu, toDip(x), toDip(y))
  },
  async reorder(id, toIndex) {
    await ipcRenderer.invoke(TABS_CHANNELS.reorder, id, toIndex)
  },
  onChanged(handler) {
    const listener = (_event: IpcRendererEvent, tabs: TabSummary[]) => handler(tabs)
    ipcRenderer.on(TABS_CHANNELS.changed, listener)
    return () => ipcRenderer.removeListener(TABS_CHANNELS.changed, listener)
  },
  notifyChromePressed() {
    ipcRenderer.send(TABS_CHANNELS.chromePressed)
  },
  onChromePressed(handler) {
    const listener = () => handler()
    ipcRenderer.on('app:chrome-pressed', listener)
    return () => ipcRenderer.removeListener('app:chrome-pressed', listener)
  },
  onStartRename(handler) {
    const listener = (_event: IpcRendererEvent, id: unknown) => {
      if (typeof id === 'string') handler(id)
    }
    ipcRenderer.on(TABS_CHANNELS.startRename, listener)
    return () => ipcRenderer.removeListener(TABS_CHANNELS.startRename, listener)
  },
  async detachedInfo() {
    const info: unknown = await ipcRenderer.invoke(TABS_CHANNELS.detachedInfo)
    return info && typeof info === 'object' ? (info as DetachedStripInfo) : null
  },
  onDetachedInfo(handler) {
    const listener = (_event: IpcRendererEvent, info: DetachedStripInfo) => handler(info)
    ipcRenderer.on(TABS_CHANNELS.detachedInfoChanged, listener)
    return () => ipcRenderer.removeListener(TABS_CHANNELS.detachedInfoChanged, listener)
  },
  async dockDetached() {
    await ipcRenderer.invoke(TABS_CHANNELS.dockDetached)
  },
  async closeDetached() {
    await ipcRenderer.invoke(TABS_CHANNELS.closeDetached)
  },
}

contextBridge.exposeInMainWorld('aiOfficeTabs', tabsApi)

const EMPTY_SYNC_SNAPSHOT: ExternalSyncSnapshot = {
  activeBanner: null,
  pulses: [],
  conflictTabIds: [],
  recentlyReloadedTabIds: [],
}

function asExternalSyncSnapshot(result: unknown): ExternalSyncSnapshot {
  if (
    result &&
    typeof result === 'object' &&
    Array.isArray((result as ExternalSyncSnapshot).pulses)
  ) {
    return result as ExternalSyncSnapshot
  }
  return EMPTY_SYNC_SNAPSHOT
}

function normalizeLiveSidebarState(raw: unknown): ReturnType<typeof sanitizeSidebarState> {
  const sanitized = sanitizeSidebarState(raw)
  if (
    raw &&
    typeof raw === 'object' &&
    (raw as { activePanel?: unknown }).activePanel === 'quick'
  ) {
    sanitized.activePanel = 'quick'
  }
  return sanitized
}

const sidebarApi: SidebarApi = {
  async getState() {
    return normalizeLiveSidebarState(await ipcRenderer.invoke(SIDEBAR_CHANNELS.getState))
  },
  async updateState(patch) {
    return normalizeLiveSidebarState(await ipcRenderer.invoke(SIDEBAR_CHANNELS.updateState, patch))
  },
  onStateChanged(handler) {
    const listener = (_event: IpcRendererEvent, state: unknown) =>
      handler(normalizeLiveSidebarState(state))
    ipcRenderer.on(SIDEBAR_CHANNELS.stateChanged, listener)
    return () => ipcRenderer.removeListener(SIDEBAR_CHANNELS.stateChanged, listener)
  },
  onShortcut(handler) {
    const listener = (_event: IpcRendererEvent, cmd: unknown) => {
      if (cmd === 'toggle-sidebar' || cmd === 'focus-search' || cmd === 'open-quick-switcher') {
        handler(cmd as SidebarShortcutCommand)
      }
    }
    ipcRenderer.on(SIDEBAR_CHANNELS.shortcut, listener)
    return () => ipcRenderer.removeListener(SIDEBAR_CHANNELS.shortcut, listener)
  },
  onMenuAction(handler) {
    const listener = (_event: IpcRendererEvent, action: unknown) => {
      if (
        action &&
        typeof action === 'object' &&
        typeof (action as { type?: unknown }).type === 'string'
      ) {
        handler(action as SidebarMenuAction)
      }
    }
    ipcRenderer.on(SIDEBAR_CHANNELS.menuAction, listener)
    return () => ipcRenderer.removeListener(SIDEBAR_CHANNELS.menuAction, listener)
  },
  async showEntryMenu(payload) {
    await ipcRenderer.invoke(SIDEBAR_CHANNELS.showEntryMenu, atDip(payload))
  },
  async showVaultMenu(payload) {
    await ipcRenderer.invoke(SIDEBAR_CHANNELS.showVaultMenu, atDip(payload))
  },
  async showVaultContextMenu(payload) {
    await ipcRenderer.invoke(SIDEBAR_CHANNELS.showVaultContextMenu, atDip(payload))
  },
  async showNewFileMenu(payload) {
    await ipcRenderer.invoke(SIDEBAR_CHANNELS.showNewFileMenu, atDip(payload))
  },
  async showSortMenu(payload) {
    await ipcRenderer.invoke(SIDEBAR_CHANNELS.showSortMenu, atDip(payload))
  },
  async showBookmarkMenu(payload) {
    await ipcRenderer.invoke(SIDEBAR_CHANNELS.showBookmarkMenu, atDip(payload))
  },
  async openSettings() {
    await ipcRenderer.invoke(SIDEBAR_CHANNELS.openSettings)
  },
  async openHome() {
    await ipcRenderer.invoke(SIDEBAR_CHANNELS.openHome)
  },
  async openInNewWindow(filePath) {
    if (typeof filePath !== 'string' || !filePath) throw new Error('Invalid path.')
    await ipcRenderer.invoke(SIDEBAR_CHANNELS.openInNewWindow, filePath)
  },
  setInputFocusLock(locked) {
    ipcRenderer.send(SIDEBAR_CHANNELS.setInputFocusLock, Boolean(locked))
  },
  onMotionStart(handler) {
    const listener = (_event: IpcRendererEvent, payload: unknown) => {
      if (
        payload &&
        typeof payload === 'object' &&
        typeof (payload as { token?: unknown }).token === 'number'
      ) {
        handler(payload as SidebarMotionPayload)
      }
    }
    ipcRenderer.on(SIDEBAR_CHANNELS.motionStart, listener)
    return () => ipcRenderer.removeListener(SIDEBAR_CHANNELS.motionStart, listener)
  },
  sendMotionTick(token) {
    ipcRenderer.send(SIDEBAR_CHANNELS.motionTick, token)
  },
  onMotionStop(handler) {
    const listener = (_event: IpcRendererEvent, payload: unknown) => {
      if (
        payload &&
        typeof payload === 'object' &&
        typeof (payload as { token?: unknown }).token === 'number'
      ) {
        handler(payload as SidebarMotionPayload)
      }
    }
    ipcRenderer.on(SIDEBAR_CHANNELS.motionStop, listener)
    return () => ipcRenderer.removeListener(SIDEBAR_CHANNELS.motionStop, listener)
  },
  setReducedMotion(reduced) {
    ipcRenderer.send(SIDEBAR_CHANNELS.setReducedMotion, Boolean(reduced))
  },
  setResizing(resizing) {
    ipcRenderer.send(SIDEBAR_CHANNELS.setResizing, Boolean(resizing))
  },
}

contextBridge.exposeInMainWorld('aiOfficeSidebar', sidebarApi)

const externalSyncApi: ExternalSyncApi = {
  async getSnapshot() {
    return asExternalSyncSnapshot(await ipcRenderer.invoke(EXTERNAL_SYNC_CHANNELS.getSnapshot))
  },
  onSnapshotChanged(handler) {
    const listener = (_event: IpcRendererEvent, snapshot: unknown) =>
      handler(asExternalSyncSnapshot(snapshot))
    ipcRenderer.on(EXTERNAL_SYNC_CHANNELS.snapshotChanged, listener)
    return () => ipcRenderer.removeListener(EXTERNAL_SYNC_CHANNELS.snapshotChanged, listener)
  },
  async reloadTabFromDisk(tabId) {
    if (typeof tabId !== 'string' || !tabId) return false
    return (await ipcRenderer.invoke(EXTERNAL_SYNC_CHANNELS.reloadTab, tabId)) === true
  },
  async keepTabMine(tabId) {
    if (typeof tabId !== 'string' || !tabId) return
    await ipcRenderer.invoke(EXTERNAL_SYNC_CHANNELS.keepMine, tabId)
  },
  async acknowledgeFilePulse(filePath) {
    if (typeof filePath !== 'string' || !filePath) return
    await ipcRenderer.invoke(EXTERNAL_SYNC_CHANNELS.ackPulse, filePath)
  },
}

contextBridge.exposeInMainWorld('aiOfficeExternalSync', externalSyncApi)

// Keep channel literals inline so the sandboxed preload stays a single-file
// bundle without pulling main-process Node modules from crash-recovery-registry.
const CRASH_RECOVERY_CHANNELS: typeof MainCrashRecoveryChannels = {
  list: 'shell:crash-recovery-list',
  restore: 'shell:crash-recovery-restore',
  discard: 'shell:crash-recovery-discard',
  discardAll: 'shell:crash-recovery-discard-all',
  changed: 'shell:crash-recovery-changed',
}

function asCrashRecoveryEntries(result: unknown): RecoveryManifestEntry[] {
  return Array.isArray(result) ? (result as RecoveryManifestEntry[]) : []
}

const crashRecoveryApi = {
  async list(): Promise<RecoveryManifestEntry[]> {
    return asCrashRecoveryEntries(await ipcRenderer.invoke(CRASH_RECOVERY_CHANNELS.list))
  },
  async restore(id: string): Promise<boolean> {
    if (typeof id !== 'string' || !id) return false
    return (await ipcRenderer.invoke(CRASH_RECOVERY_CHANNELS.restore, id)) === true
  },
  async discard(id: string): Promise<boolean> {
    if (typeof id !== 'string' || !id) return false
    return (await ipcRenderer.invoke(CRASH_RECOVERY_CHANNELS.discard, id)) === true
  },
  async discardAll(): Promise<number> {
    const result: unknown = await ipcRenderer.invoke(CRASH_RECOVERY_CHANNELS.discardAll)
    return typeof result === 'number' && Number.isFinite(result) ? result : 0
  },
  onChanged(handler: (entries: RecoveryManifestEntry[]) => void): () => void {
    const listener = (_event: IpcRendererEvent, entries: unknown) =>
      handler(asCrashRecoveryEntries(entries))
    ipcRenderer.on(CRASH_RECOVERY_CHANNELS.changed, listener)
    return () => ipcRenderer.removeListener(CRASH_RECOVERY_CHANNELS.changed, listener)
  },
}

contextBridge.exposeInMainWorld('aiOfficeCrashRecovery', crashRecoveryApi)

// open documents dragged from the OS anywhere over Home or the tab strip
installDropOpenBridge((target) => {
  if (!(target instanceof Element)) return undefined
  return (
    target.closest('[data-docs-drop-tab-id]')?.getAttribute('data-docs-drop-tab-id') ?? undefined
  )
})
