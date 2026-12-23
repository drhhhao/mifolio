import react from '@vitejs/plugin-react'
import { externalizeDepsPlugin } from 'electron-vite'
import { defineAppConfig } from '../../tools/electron-vite-app-config'

export default defineAppConfig({
  // @mifolio/i18n and @mifolio/electron-utils ship as TS source — must be bundled
  main: {
    plugins: [externalizeDepsPlugin({ exclude: ['@mifolio/i18n', '@mifolio/electron-utils'] })],
  },
  preload: {
    plugins: [externalizeDepsPlugin({ exclude: ['@mifolio/i18n', '@mifolio/electron-utils'] })],
  },
  renderer: {
    plugins: [react()],
    server: {
      port: Number(process.env.HTML_DEV_PORT) || 5178,
      strictPort: Boolean(process.env.HTML_DEV_PORT),
    },
  },
})
