import react from '@vitejs/plugin-react'
import { defineConfig, externalizeDepsPlugin } from 'electron-vite'

export default defineConfig({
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
