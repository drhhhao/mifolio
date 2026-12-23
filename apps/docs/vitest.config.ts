import { fileURLToPath } from 'node:url'
import { defineConfig } from 'vitest/config'

// resolve sibling source packages by path (not via node_modules), so a git
// worktree whose node_modules is linked to another checkout still tests
// against this checkout's edits (same convention as packages/pdf2docx)
const local = (rel: string) => fileURLToPath(new URL(rel, import.meta.url))

export default defineConfig({
  resolve: {
    alias: {
      '@mifolio/docx-engine/lazy-media': local('../../packages/docx-engine/src/lazy-media.ts'),
      '@mifolio/docx-engine/zip-splice': local('../../packages/docx-engine/src/zip-splice.ts'),
      '@mifolio/docx-engine': local('../../packages/docx-engine/src/index.ts'),
      '@mifolio/font-metrics/resolve': local('../../packages/font-metrics/src/resolve.ts'),
      '@mifolio/font-metrics/word-faces.json': local(
        '../../packages/font-metrics/word-faces.json',
      ),
      '@mifolio/font-metrics': local('../../packages/font-metrics/src/index.ts'),
      // subpath before the bare name: string aliases are prefix replacements
      '@mifolio/electron-utils/headless-export': local(
        '../../packages/electron-utils/src/headless-export.ts',
      ),
      '@mifolio/electron-utils/atomic-write': local(
        '../../packages/electron-utils/src/atomic-write.ts',
      ),
      '@mifolio/electron-utils/safe-external-url': local(
        '../../packages/electron-utils/src/safe-external-url.ts',
      ),
      '@mifolio/electron-utils/program-files': local(
        '../../packages/electron-utils/src/program-files.ts',
      ),
      '@mifolio/electron-utils/print-cups': local(
        '../../packages/electron-utils/src/print-cups.ts',
      ),
      '@mifolio/electron-utils/print-job': local(
        '../../packages/electron-utils/src/print-job.ts',
      ),
      '@mifolio/electron-utils/generated-images': local(
        '../../packages/electron-utils/src/generated-images.ts',
      ),
      '@mifolio/electron-utils/remote-image': local(
        '../../packages/electron-utils/src/remote-image.ts',
      ),
      '@mifolio/electron-utils/safe-remote-url': local(
        '../../packages/electron-utils/src/safe-remote-url.ts',
      ),
      '@mifolio/electron-utils/file-access': local(
        '../../packages/electron-utils/src/file-access.ts',
      ),
      '@mifolio/electron-utils': local('../../packages/electron-utils/src/index.ts'),
      '@mifolio/ai-provider/codex-app-server': local(
        '../../packages/ai-provider/src/codex-app-server.ts',
      ),
      '@mifolio/ai-provider/trace': local('../../packages/ai-provider/src/trace.ts'),
      '@mifolio/ai-provider/custom-models': local(
        '../../packages/ai-provider/src/custom-models.ts',
      ),
      '@mifolio/ai-provider/browser': local('../../packages/ai-provider/src/browser.ts'),
      '@mifolio/ai-provider': local('../../packages/ai-provider/src/index.ts'),
      '@mifolio/i18n': local('../../packages/i18n/src/index.ts'),
      '@mifolio/ui/measurement': local('../../packages/ui/src/measurement.ts'),
      '@mifolio/ui': local('../../packages/ui/src/index.ts'),
    },
  },
  test: {
    include: ['tests/**/*.test.ts'],
    // the engine's display-only `effective` keys stay out of saved-model toEqual
    setupFiles: [
      local('../../packages/docx-engine/tests/setup-equality.ts'),
      // every package a test saves must read back as strict XML
      local('../../packages/docx-engine/tests/setup-strict-xml.ts'),
      local('./tests/setup-dom.ts'),
    ],
    environment: 'jsdom',
    testTimeout: 20000,
  },
})
