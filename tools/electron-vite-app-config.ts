import { defineConfig, type UserConfig } from 'electron-vite'
import { mergeConfig, type UserConfig as ViteConfig } from 'vite'

/**
 * electron-vite ships every bundle unminified. Each renderer holds its own copy
 * of its script source, so that size is paid once per open tab; the ASCII
 * charset also stops the bundled locale strings from making V8 keep the whole
 * copy as UTF-16. CSS is left as authored.
 */
const RELEASE: ViteConfig = {
  build: { minify: 'esbuild', cssMinify: false },
  esbuild: { charset: 'ascii' },
}

function minified(config: UserConfig): UserConfig {
  const result: Record<string, unknown> = { ...config }
  for (const part of ['main', 'preload', 'renderer'] as const) {
    const section = config[part]
    if (section) result[part] = mergeConfig(section, RELEASE)
  }
  return result
}

/**
 * `defineConfig` for the apps: release builds are minified, dev builds (which
 * also compile main and preload through this file) stay readable.
 */
export function defineAppConfig(config: UserConfig) {
  return defineConfig(({ mode }) => (mode === 'production' ? minified(config) : config))
}
