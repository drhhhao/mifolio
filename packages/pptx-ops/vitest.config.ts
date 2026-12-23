import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { defineConfig } from 'vitest/config'

const here = dirname(fileURLToPath(import.meta.url))

export default defineConfig({
  resolve: {
    alias: {
      // Resolve sibling sources by path (not via node_modules) so a worktree
      // whose node_modules is linked to another checkout still tests local edits.
      '@mifolio/pptx-engine/table-grid': resolve(here, '../pptx-engine/src/table-grid.ts'),
      '@mifolio/pptx-engine/identity': resolve(here, '../pptx-engine/src/identity.ts'),
      '@mifolio/pptx-engine/background-promote': resolve(
        here,
        '../pptx-engine/src/background-promote.ts',
      ),
      '@mifolio/pptx-engine/chart-subkind': resolve(here, '../pptx-engine/src/chart-subkind.ts'),
      '@mifolio/pptx-engine/chart-workbook': resolve(
        here,
        '../pptx-engine/src/chart-workbook.ts',
      ),
      '@mifolio/pptx-engine/chartex-build': resolve(here, '../pptx-engine/src/chartex-build.ts'),
      '@mifolio/pptx-engine': resolve(here, '../pptx-engine/src/index.ts'),
      '@mifolio/pptx-render': resolve(here, '../pptx-render/src/index.ts'),
      '@mifolio/docx-engine/math': resolve(here, '../docx-engine/src/math.ts'),
    },
  },
  test: {
    include: ['tests/**/*.test.ts'],
    environment: 'node',
  },
})
