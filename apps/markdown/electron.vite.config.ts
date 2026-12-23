import react from '@vitejs/plugin-react'
import { externalizeDepsPlugin } from 'electron-vite'
import { defineAppConfig } from '../../tools/electron-vite-app-config'

// npm hoists some @tiptap packages to the repo root (shared with docs at a
// different version) and nests others under this app — dedupe forces every
// import onto this app's single copy so the bundle never carries two cores.
const TIPTAP_DEDUPE = [
  '@tiptap/core',
  '@tiptap/pm',
  '@tiptap/react',
  '@tiptap/extensions',
  '@tiptap/extension-list',
  '@tiptap/extension-table',
  '@tiptap/extension-image',
  '@tiptap/suggestion',
  '@tiptap/markdown',
  '@tiptap/extension-highlight',
  '@tiptap/extension-code-block',
]

export default defineAppConfig({
  // @mifolio/i18n and @mifolio/electron-utils ship as TS source — must be bundled
  main: {
    plugins: [externalizeDepsPlugin({ exclude: ['@mifolio/i18n', '@mifolio/electron-utils'] })],
  },
  preload: {
    // same bundling requirement as main (see comment above)
    plugins: [externalizeDepsPlugin({ exclude: ['@mifolio/i18n', '@mifolio/electron-utils'] })],
  },
  renderer: {
    plugins: [react()],
    resolve: { dedupe: TIPTAP_DEDUPE },
    server: {
      port: Number(process.env.MARKDOWN_DEV_PORT) || 5177,
      strictPort: Boolean(process.env.MARKDOWN_DEV_PORT),
    },
  },
})
