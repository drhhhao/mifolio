import react from '@vitejs/plugin-react'
import { externalizeDepsPlugin } from 'electron-vite'
import { defineAppConfig } from '../../tools/electron-vite-app-config'

export default defineAppConfig({
  main: {
    plugins: [
      externalizeDepsPlugin({
        exclude: [
          '@mifolio/electron-utils',
          '@mifolio/ai-provider',
          '@mifolio/ai-search',
          '@mifolio/i18n',
          '@mifolio/ui',
          '@mifolio/vsdx-reader',
          'zod',
        ],
      }),
    ],
  },
  preload: {},
  renderer: { plugins: [react()] },
})
