import { dirname, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { defineConfig } from 'vitest/config'

const here = dirname(fileURLToPath(import.meta.url))

export default defineConfig({
  // Pin resolution to this repo's workspace sources (matches tsconfig paths)
  resolve: {
    alias: {
      // Subpath before the bare name: string aliases are prefix replacements
      '@mifolio/pptx-engine/table-grid': resolve(
        here,
        '../../packages/pptx-engine/src/table-grid.ts',
      ),
      '@mifolio/pptx-engine/identity': resolve(
        here,
        '../../packages/pptx-engine/src/identity.ts',
      ),
      '@mifolio/pptx-engine/named-action': resolve(
        here,
        '../../packages/pptx-engine/src/named-action.ts',
      ),
      '@mifolio/pptx-engine/transition-kinds': resolve(
        here,
        '../../packages/pptx-engine/src/transition-kinds.ts',
      ),
      '@mifolio/pptx-engine/background-promote': resolve(
        here,
        '../../packages/pptx-engine/src/background-promote.ts',
      ),
      '@mifolio/pptx-engine/chart-subkind': resolve(
        here,
        '../../packages/pptx-engine/src/chart-subkind.ts',
      ),
      '@mifolio/pptx-engine/custgeom': resolve(
        here,
        '../../packages/pptx-engine/src/custgeom.ts',
      ),
      '@mifolio/pptx-engine/model3d': resolve(here, '../../packages/pptx-engine/src/model3d.ts'),
      '@mifolio/pptx-engine/anim-presets': resolve(
        here,
        '../../packages/pptx-engine/src/anim-presets.ts',
      ),
      '@mifolio/pptx-engine/anim-behaviors': resolve(
        here,
        '../../packages/pptx-engine/src/anim-behaviors.ts',
      ),
      '@mifolio/pptx-engine/chart-workbook': resolve(
        here,
        '../../packages/pptx-engine/src/chart-workbook.ts',
      ),
      '@mifolio/pptx-engine/chartex-build': resolve(
        here,
        '../../packages/pptx-engine/src/chartex-build.ts',
      ),
      '@mifolio/pptx-engine': resolve(here, '../../packages/pptx-engine/src/index.ts'),
      '@mifolio/pptx-ops/op-docs': resolve(here, '../../packages/pptx-ops/src/op-docs.ts'),
      '@mifolio/pptx-ops/font-size': resolve(here, '../../packages/pptx-ops/src/font-size.ts'),
      '@mifolio/pptx-ops': resolve(here, '../../packages/pptx-ops/src/index.ts'),
      '@mifolio/pptx-render/preset-geometry': resolve(
        here,
        '../../packages/pptx-render/src/preset-geometry.ts',
      ),
      '@mifolio/pptx-render': resolve(here, '../../packages/pptx-render/src/index.ts'),
      '@mifolio/pipelines/slides/layout-audit': resolve(
        here,
        '../../packages/pipelines/src/slides/layout-audit.ts',
      ),
      '@mifolio/pipelines/slides/design-parts': resolve(
        here,
        '../../packages/pipelines/src/slides/design-parts.ts',
      ),
      '@mifolio/pipelines/slides/prompts': resolve(
        here,
        '../../packages/pipelines/src/slides/prompts.ts',
      ),
      '@mifolio/pipelines/slides/page-patch': resolve(
        here,
        '../../packages/pipelines/src/slides/page-patch.ts',
      ),
      '@mifolio/pipelines/slides/deck-style': resolve(
        here,
        '../../packages/pipelines/src/slides/deck-style.ts',
      ),
      '@mifolio/pipelines/slides/font-resolve': resolve(
        here,
        '../../packages/pipelines/src/slides/font-resolve.ts',
      ),
      '@mifolio/pipelines/slides/outline': resolve(
        here,
        '../../packages/pipelines/src/slides/outline.ts',
      ),
      '@mifolio/pipelines/slides': resolve(here, '../../packages/pipelines/src/slides/index.ts'),
      '@mifolio/docx-engine/metafile': resolve(
        here,
        '../../packages/docx-engine/src/metafile.ts',
      ),
    },
  },
  test: {
    include: ['tests/**/*.test.ts'],
    environment: 'jsdom',
    testTimeout: 20000,
  },
})
