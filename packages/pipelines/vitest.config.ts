import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { defineConfig } from 'vitest/config'

const here = dirname(fileURLToPath(import.meta.url))

export default defineConfig({
  resolve: {
    alias: {
      '@mifolio/pptx-engine/table-grid': resolve(here, '../pptx-engine/src/table-grid.ts'),
      '@mifolio/pptx-engine/identity': resolve(here, '../pptx-engine/src/identity.ts'),
      '@mifolio/pptx-engine/background-promote': resolve(
        here,
        '../pptx-engine/src/background-promote.ts',
      ),
      '@mifolio/pptx-engine/chart-subkind': resolve(here, '../pptx-engine/src/chart-subkind.ts'),
      '@mifolio/pptx-engine/custgeom': resolve(here, '../pptx-engine/src/custgeom.ts'),
      '@mifolio/pptx-engine': resolve(here, '../pptx-engine/src/index.ts'),
      '@mifolio/pptx-render/preset-geometry': resolve(
        here,
        '../pptx-render/src/preset-geometry.ts',
      ),
      '@mifolio/pptx-render': resolve(here, '../pptx-render/src/index.ts'),
    },
  },
  test: {
    include: ['tests/**/*.test.ts'],
    environment: 'node',
  },
})
