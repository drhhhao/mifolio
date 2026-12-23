import { resolve } from 'node:path'
import react from '@vitejs/plugin-react'
import { defineAppConfig } from '../../tools/electron-vite-app-config'

export default defineAppConfig({
  // Bundle everything into the shell main (same policy as apps/docs): the
  // imported docs/sheets main modules are TS source with no build artifacts,
  // so externalizing them would break Node ESM resolution at runtime.
  main: {
    // node:sqlite is a Node 22+ builtin the bundler's builtin list may predate
    build: { rollupOptions: { external: ['node:sqlite'] } },
  },
  preload: {
    build: {
      rollupOptions: {
        input: {
          index: resolve(__dirname, 'src/preload/index.ts'),
          // dedicated preload for the auto-update window
          update: resolve(__dirname, 'src/preload/update.ts'),
          // dedicated preload for the PDF password prompt window
          'pdf-password': resolve(__dirname, 'src/preload/pdf-password.ts'),
          // dedicated preload for the animated new-file popup menu
          'new-menu': resolve(__dirname, 'src/preload/new-menu.ts'),
          // dedicated preload for the interactive workspace switcher popup
          'vault-menu': resolve(__dirname, 'src/preload/vault-menu.ts'),
          // dedicated preload for the Scheme-A system tray right-click popup
          'tray-menu': resolve(__dirname, 'src/preload/tray-menu.ts'),
        },
      },
    },
  },
  renderer: {
    plugins: [react()],
    build: {
      rollupOptions: {
        input: {
          index: resolve(__dirname, 'src/renderer/index.html'),
          // strong-guidance update window (see src/main/update-window.ts)
          update: resolve(__dirname, 'src/renderer/update.html'),
          // PDF password prompt window (see src/main/pdf-password-dialog.ts)
          'pdf-password': resolve(__dirname, 'src/renderer/pdf-password.html'),
          // animated new-file popup menu (see src/main/new-menu-popup.ts)
          'new-menu': resolve(__dirname, 'src/renderer/new-menu.html'),
          // interactive workspace switcher popup (see src/main/vault-menu-popup.ts)
          'vault-menu': resolve(__dirname, 'src/renderer/vault-menu.html'),
          // Scheme-A system tray right-click popup (see src/main/tray-menu-popup.ts)
          'tray-menu': resolve(__dirname, 'src/renderer/tray-menu.html'),
        },
      },
    },
    server: {
      port: Number(process.env.SHELL_DEV_PORT) || 5199,
      strictPort: Boolean(process.env.SHELL_DEV_PORT),
    },
  },
})
