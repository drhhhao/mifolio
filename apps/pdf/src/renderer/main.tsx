import { createRoot } from 'react-dom/client'
import { htmlDir, htmlLang, type Lang } from '@mifolio/i18n'
import App from './App'
import { LocaleProvider } from './i18n/locale'
import type { UiTheme } from '../shared/ipc'
import '@mifolio/ui/tokens.css'
import '@mifolio/ui/screentip.css'
import '@mifolio/ui/color-picker.css'
import '@mifolio/ui/dropdown.css'
import '@mifolio/ui/ribbon-collapse.css'
import '@mifolio/ui/ribbon-edge-scroll.css'
import '@mifolio/ui/external-reload-toast.css'
import './styles.css'
import { installScreenTips } from '@mifolio/ui'

installScreenTips()

function applyTheme(theme: UiTheme): void {
  if (theme === 'system') document.documentElement.removeAttribute('data-theme')
  else document.documentElement.setAttribute('data-theme', theme)
}

void (async () => {
  const [lang, theme] = await Promise.all([
    window.pdfApi.getLanguage().catch(() => 'zh' as const),
    window.pdfApi.getTheme().catch(() => 'system' as const),
  ])
  document.documentElement.lang = htmlLang(lang as Lang)
  document.documentElement.dir = htmlDir(lang)
  applyTheme(theme)
  window.pdfApi.onThemeChanged(applyTheme)
  createRoot(document.getElementById('root')!).render(
    <LocaleProvider initial={lang}>
      <App />
    </LocaleProvider>,
  )
})()
