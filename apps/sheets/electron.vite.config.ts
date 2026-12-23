import react from '@vitejs/plugin-react'
import { externalizeDepsPlugin } from 'electron-vite'
import { defineAppConfig } from '../../tools/electron-vite-app-config'

export default defineAppConfig({
  main: {
    // @mifolio/* workspace packages ship TS source (no build step, no
    // compiled entry point) — externalizing them makes Node's ESM loader try
    // to resolve their relative imports at runtime and fail. Bundle those;
    // externalize everything else (Electron, zod, node builtins).
    plugins: [
      externalizeDepsPlugin({
        exclude: [
          '@mifolio/ai-provider',
          '@mifolio/agent-core',
          '@mifolio/ai-search',
          '@mifolio/docx-engine',
          '@mifolio/file-parse',
          '@mifolio/electron-utils',
          '@mifolio/i18n',
          '@mifolio/pptx-render',
          '@mifolio/xlsx-gateway',
        ],
      }),
    ],
  },
  preload: {
    // Sandboxed preload scripts cannot require arbitrary npm packages at
    // runtime, so the drop-open bridge and the measurement-unit channels
    // must be bundled, not externalized.
    plugins: [
      externalizeDepsPlugin({
        exclude: ['@mifolio/electron-utils', '@mifolio/ui', '@mifolio/xlsx-gateway'],
      }),
    ],
  },
  renderer: {
    plugins: [react()],
  },
})
