import React from 'react'
import { createRoot } from 'react-dom/client'
import { htmlDir, htmlLang } from '@mifolio/i18n'
import { AppFrame } from './AppFrame'
import { DetachedStrip } from './DetachedStrip'
import { LocaleProvider } from './locale'
import '@mifolio/ui/tokens.css'
import '@mifolio/ui/screentip.css'
import '@mifolio/ui/dropdown.css'
import './home.css'
import './tabbar.css'
import { installScreenTips } from '@mifolio/ui'

installScreenTips()

// macOS shell window is created with vibrancy; a transparent body lets the
// editor views' translucent regions (e.g. slides thumbnail pane) show it
const IS_MAC = navigator.platform.toLowerCase().includes('mac')
// a detached editor window's own page is just its tab strip (DetachedStrip);
// that window has no vibrancy, so its body stays opaque
const IS_DETACHED = new URLSearchParams(location.search).get('mode') === 'detached'
// the manual tab is the same bundle branched on ?mode=help (issue #1520)
const IS_HELP = new URLSearchParams(location.search).get('mode') === 'help'
if (IS_MAC && !IS_DETACHED) document.body.classList.add('vib')
// non-mac: the tab strip doubles as the title bar (caption buttons overlay it)
document.body.classList.add(IS_MAC ? 'mac' : 'overlay-title-bar')

// resolve the persisted language, first-run flag, and theme before first paint
// so the UI never flashes (home showing briefly before the onboarding overlay)
void Promise.all([
  window.aiOffice.getLanguage(),
  // if the flag is unreadable, skip onboarding rather than block the home screen
  window.aiOffice.onboardingSeen().catch(() => true),
  window.aiOffice.getTheme().catch(() => 'system' as const),
  // the launch splash plays once per process, on the main window's own page;
  // its module is only fetched when it will play
  IS_DETACHED || IS_HELP
    ? null
    : window.aiOffice
        .claimSplash()
        .then((play) => (play ? import('./splash/splash') : null))
        .catch(() => {
          // claimed but unusable: lift the cover main is holding over the documents
          window.aiOffice.splashDone()
          return null
        }),
]).then(([lang, onboardingSeen, theme, splashModule]) => {
  document.documentElement.lang = htmlLang(lang)
  document.documentElement.dir = htmlDir(lang)
  // apply theme attribute before first paint to avoid flash
  if (theme !== 'system') {
    document.documentElement.setAttribute('data-theme', theme)
  }
  window.aiOffice.onThemeChanged((next) => {
    if (next === 'system') document.documentElement.removeAttribute('data-theme')
    else document.documentElement.setAttribute('data-theme', next)
  })
  // The manual tab is the same bundle branched on ?mode=help: no onboarding,
  // no home state, just the searchable topic browser (issue #1520).
  //
  // Split, though: this entry chunk is parsed on every launch whatever the tab
  // is, and the screen plus its stylesheet are only ever wanted on the other
  // one. A static import meant Home's first paint paid for a manual nobody had
  // opened.
  const isHelp = IS_HELP
  // up before the app's first paint, so the home screen never flashes under it
  let splash: { play(): Promise<void> } | undefined
  try {
    splash = splashModule?.mountSplash(() => window.aiOffice.splashDone())
  } catch (err) {
    console.warn('[splash] skipped:', err)
    window.aiOffice.splashDone()
  }
  const HelpScreen = React.lazy(() =>
    import('./i18n/help/HelpScreen').then((m) => ({ default: m.HelpScreen })),
  )
  createRoot(document.getElementById('root')!).render(
    <React.StrictMode>
      <LocaleProvider initial={lang}>
        {IS_DETACHED ? (
          <DetachedStrip />
        ) : isHelp ? (
          <React.Suspense fallback={<div className="boot" />}>
            <HelpScreen />
          </React.Suspense>
        ) : (
          <AppFrame initialOnboardingSeen={onboardingSeen} />
        )}
      </LocaleProvider>
    </React.StrictMode>,
  )
  void splash?.play()
})
