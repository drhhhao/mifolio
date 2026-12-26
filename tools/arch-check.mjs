#!/usr/bin/env node
// Lightweight architecture inventory, impact analysis, and doc-drift guard.
// Modes: --inventory | --snapshot [--out <path>] | --impact [--snapshot <path>] [--range <ref>] [--json] | --check [--strict]
import { createHash } from 'node:crypto'
import { existsSync, mkdirSync, readdirSync, readFileSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, posix, relative } from 'node:path'
import { spawnSync } from 'node:child_process'

// ---- Compact Architecture Config (<= 60 lines) ----
const CONFIG = {
  inventoryPath: 'docs/architecture/generated/inventory.md',
  docLineLimits: {
    'AGENTS.md': 120,
    'docs/architecture/README.md': 150,
    'docs/architecture/features.md': 300,
  },
  domainDocLineLimit: 300,
  hostMegaFiles: {
    'apps/shell/src/main/index.ts': [9158, 30],
    'apps/shell/src/main/tab-manager.ts': [1573, 30],
    'apps/shell/src/main/workspace-sidebar.ts': [1150, 40],
    'apps/shell/src/renderer/src/Home.tsx': [2932, 40],
    'apps/docs/src/renderer/App.tsx': [15537, 80],
    'apps/sheets/src/renderer/App.tsx': [7166, 80],
    'apps/slides/src/renderer/App.tsx': [8394, 80],
    'apps/pdf/src/renderer/App.tsx': [12312, 80],
    'apps/markdown/src/renderer/App.tsx': [1849, 60],
    'apps/html/src/renderer/App.tsx': [1939, 60],
    'apps/whiteboard/src/renderer/App.tsx': [3060, 60],
  },
  grandfatheredBoundaryExceptions: [
    'apps/markdown/src/renderer/App.tsx -> apps/docs/src/renderer/word-count',
    'apps/markdown/src/renderer/components/icons.tsx -> apps/docs/src/renderer/components/icons',
    'apps/html/src/renderer/components/icons.tsx -> apps/docs/src/renderer/components/icons',
  ],
  domainRoutes: {
    'sync-cli-mcp':
      /^(apps\/shell\/src\/main\/(external-sync|open-documents|control-|mcp\/)|packages\/cli\/|packages\/electron-utils\/src\/(disk-watch|external-sync-bus))/,
    'editor-contract':
      /^(apps\/shell\/src\/main\/(sidebar-motion|sidebar-page-flip|tab-view-state|ui-scale|crash-recovery-registry)|packages\/ui\/src\/(sidebar-motion|view-state|storage-follow|external-change-diff|ExternalReloadToast|tokens\.css))/,
    shell: /^apps\/shell\//,
    'packages-build':
      /^(packages\/|tools\/electron-vite-app-config\.ts|apps\/[^/]+\/(electron\.vite\.config\.ts|electron-builder\.cjs|package\.json))/,
  },
  regressionMap: [
    [/sidebar/, 'obsidian-sidebar-hot-reload sidebar-smooth-toggle'],
    [/detached-windows|DetachedStrip|tab-drag|TabBar/, 'tab-tear-off-dock tab-context-actions'],
    [/detached-windows|DetachedStrip/, 'shell-quit-with-detached-window'],
    [/external-|disk-watch|open-documents/, 'external-sync-real-user external-ai-change-review'],
    [/mcp\/|control-(server|handlers)|packages\/cli\//, 'cli-control mcp-read-pdf'],
    [/tokens\.css|theme|check-theme-colors/, 'theme-pipeline theme-visual'],
    [/builtin-ai|SettingsModal|Home\.tsx/, 'builtin-ai-offloaded shell-home-tab-stays'],
    [/apps\/markdown\/.*(graph|wiki)/i, 'markdown-graph-workspace markdown-tab'],
    [/^apps\/docs\//, 'req008-docs'],
    [/^apps\/sheets\//, 'req008-sheets'],
    [/^apps\/slides\//, 'req008-slides'],
    [/^apps\/pdf\//, 'pdf-blank-page pdf-fit-zoom'],
    [/^apps\/html\//, 'html-tab'],
    [/^apps\/whiteboard\//, 'whiteboard-auto-save'],
  ],
  tier1RedlinePaths: [
    /^packages\/ui\/src\/(sidebar-motion|view-state|storage-follow|builtin-ai|tokens\.css)/,
    /^packages\/electron-utils\/src\/(disk-watch|external-sync-bus|builtin-ai|path-grants|navigation-guard|context-menu|drop-open)\.ts$/,
    /^apps\/shell\/src\/main\/(open-documents|external-sync|control-server|control-handlers|tab-view-state|sidebar-page-flip|sidebar-motion|tab-manager|detached-windows)\.ts$/,
    /^apps\/shell\/(electron\.vite\.config\.ts|electron-builder\.cjs)$/,
    /^packages\/cli\/src\/gui\.ts$/,
  ],
}

const EDITOR_APPS = ['docs', 'sheets', 'slides', 'pdf', 'markdown', 'html', 'whiteboard']
const EDITOR_APP_SET = new Set(EDITOR_APPS)
const IGNORED_DIRS = new Set([
  'node_modules',
  'out',
  'dist',
  'release',
  '.git',
  'test-results',
  'target',
  'coverage',
])
const NODE_BUILTINS = new Set([
  'electron',
  'fs',
  'path',
  'os',
  'net',
  'http',
  'https',
  'child_process',
  'crypto',
  'stream',
  'util',
  'url',
  'zlib',
  'worker_threads',
  'events',
  'buffer',
])
const CODE_EXT_RE = /\.(ts|tsx|mjs|cjs|js)$/
const IMPORT_SPEC_RE = /(?:from\s+|import\s*\(\s*|require\s*\(\s*|import\s+)['"]([^'"]+)['"]/g
const CONTRACT_PATTERNS = [
  { label: 'executeJavaScript', re: /\.executeJavaScript\??\s*\(/ },
  { label: 'Symbol.for', re: /Symbol\.for\(/ },
  { label: 'window.__mifolio*', re: /__mifolio[A-Za-z0-9_]+/ },
  {
    label: 'open-documents.json / control.json',
    re: /open-documents\.json|publishOpenDocuments|control\.json/,
  },
  { label: 'ipcMain.handle/on', re: /ipcMain\.(handle|on)\(/ },
  { label: 'ipcRenderer.invoke/send', re: /ipcRenderer\.(invoke|send)\(/ },
  {
    label: 'localStorage / useStorageFollow',
    re: /localStorage\.(getItem|setItem|removeItem)|\buseStorageFollow\b/,
  },
  { label: 'BUILTIN_AI_ENABLED', re: /\bBUILTIN_AI_ENABLED\b/ },
]

function git(args, { allowFailure = false, cwd } = {}) {
  const res = spawnSync('git', ['-c', 'core.quotepath=false', ...args], {
    cwd,
    encoding: 'utf8',
    maxBuffer: 256 * 1024 * 1024,
    stdio: ['ignore', 'pipe', 'pipe'],
  })
  if (res.error) throw res.error
  if (res.status !== 0 && !allowFailure) {
    throw new Error(`git ${args.join(' ')} failed: ${res.stderr.trim()}`)
  }
  return res
}

const REPO_ROOT = git(['rev-parse', '--show-toplevel']).stdout.trim().replace(/\\/g, '/')

function normPath(p) {
  return p.replace(/\\/g, '/')
}

function walkFiles(relDir, filterFn, out = []) {
  const absDir = join(REPO_ROOT, relDir)
  if (!existsSync(absDir)) return out
  for (const entry of readdirSync(absDir, { withFileTypes: true }).sort((a, b) =>
    a.name.localeCompare(b.name),
  )) {
    if (IGNORED_DIRS.has(entry.name)) continue
    const rel = normPath(join(relDir, entry.name))
    if (entry.isDirectory()) walkFiles(rel, filterFn, out)
    else if (!filterFn || filterFn(rel)) out.push(rel)
  }
  return out
}

function readText(relPath) {
  return readFileSync(join(REPO_ROOT, relPath), 'utf8')
}

function countLines(relPath) {
  const full = join(REPO_ROOT, relPath)
  if (!existsSync(full) || statSync(full).isDirectory()) return 0
  const txt = readFileSync(full, 'utf8')
  if (!txt) return 0
  return txt.replace(/\r\n/g, '\n').replace(/\n$/, '').split('\n').length
}

function isCommentOrTypeLine(line) {
  const t = line.trim()
  return (
    t.startsWith('//') ||
    t.startsWith('*') ||
    t.startsWith('/*') ||
    t.startsWith('*/') ||
    /^\w+\??\s*\([^)]*\)\s*:\s*Promise</.test(t)
  )
}

function sha256File(relPath) {
  const full = join(REPO_ROOT, relPath)
  if (!existsSync(full) || statSync(full).isDirectory()) return null
  return createHash('sha256').update(readFileSync(full)).digest('hex')
}

function defaultSnapshotPath() {
  const repoHash = createHash('sha1').update(REPO_ROOT.toLowerCase()).digest('hex').slice(0, 12)
  return join(tmpdir(), `mifolio-arch-snapshot-${repoHash}.json`)
}

function countFileContractSignals(relPath) {
  if (!/^(apps|packages)\//.test(relPath) || !CODE_EXT_RE.test(relPath)) return {}
  if (relPath.includes('/tests/') || relPath.includes('.test.')) return {}
  const full = join(REPO_ROOT, relPath)
  if (!existsSync(full) || statSync(full).isDirectory()) return {}
  const counts = {}
  for (const line of readText(relPath).split(/\r?\n/)) {
    if (isCommentOrTypeLine(line)) continue
    for (const pat of CONTRACT_PATTERNS) {
      if (pat.re.test(line)) counts[pat.label] = (counts[pat.label] ?? 0) + 1
    }
  }
  return counts
}

// ---- Scanners ----

function scanWorkspaceDependencies() {
  const rows = []
  for (const root of ['apps', 'packages']) {
    const abs = join(REPO_ROOT, root)
    if (!existsSync(abs)) continue
    for (const dir of readdirSync(abs).sort()) {
      const pkgRel = `${root}/${dir}/package.json`
      if (!existsSync(join(REPO_ROOT, pkgRel))) continue
      const pkg = JSON.parse(readText(pkgRel))
      const deps = Object.keys(pkg.dependencies ?? {})
        .filter((d) => d.startsWith('@mifolio/'))
        .sort()
      const devDeps = Object.keys(pkg.devDependencies ?? {})
        .filter((d) => d.startsWith('@mifolio/'))
        .sort()
      rows.push({ path: `${root}/${dir}`, name: pkg.name ?? dir, deps, devDeps })
    }
  }
  return rows
}

function scanBoundaryViolations(fileFilter = null) {
  const violations = []
  const allowed = new Set(CONFIG.grandfatheredBoundaryExceptions)

  const uiFiles = walkFiles('packages/ui/src', (f) => CODE_EXT_RE.test(f))
  for (const f of uiFiles) {
    if (fileFilter && !fileFilter.has(f)) continue
    const lines = readText(f).split(/\r?\n/)
    lines.forEach((line, idx) => {
      if (isCommentOrTypeLine(line)) return
      if (/^\s*import\s+type\b/.test(line)) return
      for (const m of line.matchAll(IMPORT_SPEC_RE)) {
        const spec = m[1]
        if (spec.startsWith('node:') || spec.startsWith('electron/') || NODE_BUILTINS.has(spec)) {
          violations.push(
            `${f}:${idx + 1} imports main-process/Node API (${spec}) inside packages/ui`,
          )
        }
      }
    })
  }

  for (const app of EDITOR_APPS) {
    const appFiles = walkFiles(`apps/${app}/src`, (f) => CODE_EXT_RE.test(f))
    for (const f of appFiles) {
      if (fileFilter && !fileFilter.has(f)) continue
      const lines = readText(f).split(/\r?\n/)
      lines.forEach((line, idx) => {
        if (isCommentOrTypeLine(line)) return
        for (const m of line.matchAll(IMPORT_SPEC_RE)) {
          const spec = m[1]
          if (spec === '@mifolio/shell' || spec.startsWith('@mifolio/shell/')) {
            violations.push(`${f}:${idx + 1} editor directly imports ${spec}`)
            continue
          }
          if (spec.startsWith('@mifolio/')) {
            const target = spec.split('/')[1]
            if (EDITOR_APP_SET.has(target) && target !== app) {
              violations.push(`${f}:${idx + 1} editor directly imports sibling package ${spec}`)
            }
            continue
          }
          if (!spec.startsWith('.')) continue
          const resolved = posix.normalize(posix.join(posix.dirname(f), spec))
          if (resolved.startsWith('apps/shell/')) {
            violations.push(`${f}:${idx + 1} editor directly imports apps/shell (${resolved})`)
            continue
          }
          const sibMatch = resolved.match(
            /^apps\/(docs|sheets|slides|pdf|markdown|html|whiteboard)\//,
          )
          if (sibMatch && sibMatch[1] !== app) {
            const sig = `${f} -> ${resolved}`
            if (!allowed.has(sig)) {
              violations.push(
                `${f}:${idx + 1} editor directly imports sibling editor apps/${sibMatch[1]} (${resolved})`,
              )
            }
          }
        }
      })
    }
  }
  return violations
}

function scanIpcInventory() {
  const mainFiles = [
    ...walkFiles('apps/shell/src/main', (f) => CODE_EXT_RE.test(f)),
    ...EDITOR_APPS.flatMap((a) => walkFiles(`apps/${a}/src/main`, (f) => CODE_EXT_RE.test(f))),
  ]
  const mainEntries = []
  for (const f of mainFiles) {
    const txt = readText(f)
    const handles = new Set()
    const ons = new Set()
    for (const m of txt.matchAll(
      /ipcMain\.handle\(\s*(['"`][^'"`]+['"`]|[A-Za-z0-9_]+\.[A-Za-z0-9_]+|[A-Za-z0-9_]+)/g,
    )) {
      handles.add(m[1].replace(/^['"`]|['"`]$/g, ''))
    }
    for (const m of txt.matchAll(
      /ipcMain\.on\(\s*(['"`][^'"`]+['"`]|[A-Za-z0-9_]+\.[A-Za-z0-9_]+|[A-Za-z0-9_]+)/g,
    )) {
      ons.add(m[1].replace(/^['"`]|['"`]$/g, ''))
    }
    if (handles.size > 0 || ons.size > 0) {
      mainEntries.push({ file: f, handles: [...handles].sort(), ons: [...ons].sort() })
    }
  }

  const rendererFiles = [
    ...walkFiles('apps/shell/src/preload', (f) => CODE_EXT_RE.test(f)),
    ...EDITOR_APPS.flatMap((a) => walkFiles(`apps/${a}/src/preload`, (f) => CODE_EXT_RE.test(f))),
    ...walkFiles('packages/electron-utils/src', (f) => CODE_EXT_RE.test(f)),
  ]
  const invokeEntries = []
  for (const f of rendererFiles) {
    const txt = readText(f)
    const invokes = new Set()
    const sends = new Set()
    for (const m of txt.matchAll(
      /ipcRenderer\.invoke\(\s*(['"`][^'"`]+['"`]|[A-Za-z0-9_]+\.[A-Za-z0-9_]+|[A-Za-z0-9_]+)/g,
    )) {
      invokes.add(m[1].replace(/^['"`]|['"`]$/g, ''))
    }
    for (const m of txt.matchAll(
      /ipcRenderer\.send\(\s*(['"`][^'"`]+['"`]|[A-Za-z0-9_]+\.[A-Za-z0-9_]+|[A-Za-z0-9_]+)/g,
    )) {
      sends.add(m[1].replace(/^['"`]|['"`]$/g, ''))
    }
    if (invokes.size > 0 || sends.size > 0) {
      invokeEntries.push({ file: f, invokes: [...invokes].sort(), sends: [...sends].sort() })
    }
  }

  return { mainEntries, invokeEntries }
}

function scanImplicitContracts() {
  const srcFiles = [
    ...walkFiles(
      'apps',
      (f) => CODE_EXT_RE.test(f) && !f.includes('/tests/') && !f.includes('.test.'),
    ),
    ...walkFiles(
      'packages',
      (f) => CODE_EXT_RE.test(f) && !f.includes('/tests/') && !f.includes('.test.'),
    ),
  ]
  const execJs = []
  const symbols = []
  const windowHooks = []
  const localStorageFiles = []
  const storageFollowFiles = []
  const openDocRefs = []

  for (const f of srcFiles) {
    const txt = readText(f)
    const lines = txt.split(/\r?\n/)
    let hasLocalStorage = false
    let hasStorageFollow = false
    let hasOpenDocs = false

    lines.forEach((line, idx) => {
      if (isCommentOrTypeLine(line)) return
      if (/\.executeJavaScript\??\s*\(/.test(line)) {
        execJs.push({ file: f, line: idx + 1, snippet: line.trim().slice(0, 96) })
      }
      for (const symMatch of line.matchAll(/Symbol\.for\((['"`][^'"`]+['"`])\)/g)) {
        symbols.push({ file: f, line: idx + 1, key: symMatch[1].slice(1, -1) })
      }
      const hookMatch = line.match(/__mifolio[A-Za-z0-9_]+/g)
      if (hookMatch) {
        for (const h of new Set(hookMatch)) {
          windowHooks.push({ file: f, line: idx + 1, hook: h })
        }
      }
      if (/localStorage\.(getItem|setItem|removeItem)/.test(line)) hasLocalStorage = true
      if (/\buseStorageFollow\b/.test(line)) hasStorageFollow = true
      if (
        /open-documents\.json|OPEN_DOCUMENTS_FILE|publishOpenDocuments|guiOpenDocuments|control\.json|CONTROL_FILE/.test(
          line,
        )
      ) {
        hasOpenDocs = true
      }
    })
    if (hasLocalStorage) localStorageFiles.push(f)
    if (hasStorageFollow) storageFollowFiles.push(f)
    if (hasOpenDocs) openDocRefs.push(f)
  }

  return {
    execJs,
    symbols,
    windowHooks,
    localStorageFiles: [...new Set(localStorageFiles)].sort(),
    storageFollowFiles: [...new Set(storageFollowFiles)].sort(),
    openDocRefs: [...new Set(openDocRefs)].sort(),
  }
}

function scanCapabilityMatrix() {
  const caps = [
    {
      key: 'hotReload',
      label: 'External Hot-Reload',
      re: /emitExternalSyncEvent|registerExternalSyncHandlers|createDocumentDiskWatcher/,
    },
    {
      key: 'diffReview',
      label: 'AI Change Review',
      re: /computeExternalChangeDiff|external-change-review|externalChangeReview/,
    },
    { key: 'viewState', label: 'Tab Sleep ViewState', re: /publishViewState|__mifolioViewState/ },
    { key: 'cliControl', label: 'CLI Control', re: /__mifolioControl/ },
    { key: 'sidebarMotion', label: 'Sidebar Glide', re: /registerSidebarMotionTarget/ },
    { key: 'storageFollow', label: 'Cross-Tab Prefs', re: /\buseStorageFollow\b/ },
    {
      key: 'crashRecovery',
      label: 'Crash Recovery',
      re: /crash-recovery|__mifolioCrashRecovery|registerCrashRecovery/,
    },
    { key: 'headlessPdf', label: 'PDF Export', re: /exportPdfHeadless|headless-export|printToPDF/ },
    { key: 'builtinAiGate', label: 'BUILTIN_AI_ENABLED', re: /\bBUILTIN_AI_ENABLED\b/ },
  ]
  const matrix = []
  for (const app of EDITOR_APPS) {
    const files = walkFiles(`apps/${app}/src`, (f) => CODE_EXT_RE.test(f))
    const row = { app, caps: {} }
    for (const cap of caps) {
      row.caps[cap.key] = files.some((f) => cap.re.test(readText(f)))
    }
    matrix.push(row)
  }
  return { caps, matrix }
}

// ---- Inventory Generator ----

function buildInventoryMarkdown() {
  const wsDeps = scanWorkspaceDependencies()
  const boundaryViolations = scanBoundaryViolations()
  const { mainEntries, invokeEntries } = scanIpcInventory()
  const contracts = scanImplicitContracts()
  const { caps, matrix } = scanCapabilityMatrix()

  const lines = []
  lines.push('<!-- AUTO-GENERATED by tools/arch-check.mjs --inventory. DO NOT HAND-EDIT. -->')
  lines.push('# Mifolio Architecture Inventory (Generated)')
  lines.push('')
  lines.push(
    '> 本文件由 `node tools/arch-check.mjs --inventory` 扫描真实代码库自动生成，严禁手改。',
  )
  lines.push('')

  // 1. Capability x 7-Apps Matrix
  lines.push('## 1. Capability × 7-Apps 矩阵')
  lines.push('')
  lines.push(`| App | ${caps.map((c) => c.label).join(' | ')} |`)
  lines.push(`| :--- | ${caps.map(() => ':---:').join(' | ')} |`)
  for (const row of matrix) {
    lines.push(
      `| \`${row.app}\` | ${caps.map((c) => (row.caps[c.key] ? 'YES' : '—')).join(' | ')} |`,
    )
  }
  lines.push('')

  // 2. Host Mega-Files Line Counts
  lines.push('## 2. 宿主与巨型入口文件行数基线')
  lines.push('')
  lines.push('| 文件路径 | 当前行数 | 基线 | 警戒增量阈值 | 状态 |')
  lines.push('| :--- | ---: | ---: | ---: | :---: |')
  for (const [file, [baseline, warnDelta]] of Object.entries(CONFIG.hostMegaFiles)) {
    const cur = countLines(file)
    const delta = cur - baseline
    const status =
      delta > warnDelta ? `WARN (+${delta})` : delta >= 0 ? `OK (+${delta})` : `OK (${delta})`
    lines.push(`| \`${file}\` | ${cur} | ${baseline} | +${warnDelta} | ${status} |`)
  }
  lines.push('')

  // 3. Implicit Host <-> Editor Contracts
  lines.push('## 3. 隐式契约清单（`Symbol.for` / `window.__mifolio*` / `executeJavaScript`）')
  lines.push('')
  lines.push('### 3.1 `Symbol.for` 全局注册键')
  lines.push('')
  lines.push('| Symbol Key | 定义/引用位置 |')
  lines.push('| :--- | :--- |')
  const symByKey = new Map()
  for (const s of contracts.symbols) {
    if (!symByKey.has(s.key)) symByKey.set(s.key, new Set())
    symByKey.get(s.key).add(`\`${s.file}\``)
  }
  for (const [key, files] of [...symByKey.entries()].sort((a, b) => a[0].localeCompare(b[0]))) {
    lines.push(`| \`Symbol.for('${key}')\` | ${[...files].sort().join(', ')} |`)
  }
  lines.push('')

  lines.push('### 3.2 `window.__mifolio*` 渲染层挂载点')
  lines.push('')
  lines.push('| Global Hook | 定义/调用文件 |')
  lines.push('| :--- | :--- |')
  const hooksByName = new Map()
  for (const h of contracts.windowHooks) {
    if (!hooksByName.has(h.hook)) hooksByName.set(h.hook, new Set())
    hooksByName.get(h.hook).add(`\`${h.file}\``)
  }
  for (const [hook, files] of [...hooksByName.entries()].sort((a, b) => a[0].localeCompare(b[0]))) {
    lines.push(`| \`window.${hook}\` | ${[...files].sort().join(', ')} |`)
  }
  lines.push('')

  lines.push('### 3.3 `webContents.executeJavaScript` 调用点')
  lines.push('')
  lines.push('| 文件 | 调用次数 |')
  lines.push('| :--- | ---: |')
  const execByFile = new Map()
  for (const e of contracts.execJs) {
    execByFile.set(e.file, (execByFile.get(e.file) ?? 0) + 1)
  }
  for (const [f, count] of [...execByFile.entries()].sort((a, b) => a[0].localeCompare(b[0]))) {
    lines.push(`| \`${f}\` | ${count} |`)
  }
  lines.push('')

  // 4. Cross-Process & Storage Contracts
  lines.push('## 4. 跨进程文件契约与 `localStorage` 契约')
  lines.push('')
  lines.push(
    `- **\`open-documents.json\` / \`control.json\` 相关文件（${contracts.openDocRefs.length}）**：${contracts.openDocRefs.map((f) => `\`${f}\``).join(', ')}`,
  )
  lines.push(
    `- **跨标签页偏好同步（\`useStorageFollow\`，${contracts.storageFollowFiles.length} 个文件）**：${contracts.storageFollowFiles.map((f) => `\`${f}\``).join(', ')}`,
  )
  lines.push(
    `- **读写 \`localStorage\` 的源码文件总数**：${contracts.localStorageFiles.length} 个（主要集中在各编辑器偏好模块与 \`packages/ui/src/QatBar.tsx\`、\`packages/ui/src/auto-save-pref.ts\`、\`packages/ui/src/ribbon-collapse.tsx\`）`,
  )
  lines.push('')

  // 5. IPC Inventory Summary (Main handle/on + Preload/Renderer invoke/send)
  lines.push('## 5. IPC 注册与调用清单（`ipcMain.handle/on` & `ipcRenderer.invoke/send`）')
  lines.push('')
  lines.push('### 5.1 主进程注册（`ipcMain.handle` / `ipcMain.on`）')
  lines.push('')
  const totalHandles = mainEntries.reduce((acc, r) => acc + r.handles.length, 0)
  const totalOns = mainEntries.reduce((acc, r) => acc + r.ons.length, 0)
  lines.push(
    `共扫描到 ${mainEntries.length} 个主进程文件，注册 ${totalHandles} 个 \`ipcMain.handle\` 与 ${totalOns} 个 \`ipcMain.on\`。`,
  )
  lines.push('')
  lines.push('| 文件 | `handle` 数 | `on` 数 | 代表通道（前 6 项） |')
  lines.push('| :--- | ---: | ---: | :--- |')
  for (const row of mainEntries) {
    const sample = [...row.handles, ...row.ons]
      .slice(0, 6)
      .map((c) => `\`${c}\``)
      .join(', ')
    lines.push(`| \`${row.file}\` | ${row.handles.length} | ${row.ons.length} | ${sample || '—'} |`)
  }
  lines.push('')

  lines.push('### 5.2 预加载 / 渲染层调用（`ipcRenderer.invoke` / `ipcRenderer.send`）')
  lines.push('')
  const totalInvokes = invokeEntries.reduce((acc, r) => acc + r.invokes.length, 0)
  const totalSends = invokeEntries.reduce((acc, r) => acc + r.sends.length, 0)
  lines.push(
    `共扫描到 ${invokeEntries.length} 个预加载/共享调用文件，发起 ${totalInvokes} 个 \`ipcRenderer.invoke\` 与 ${totalSends} 个 \`ipcRenderer.send\`。`,
  )
  lines.push('')
  lines.push('| 文件 | `invoke` 数 | `send` 数 | 代表通道（前 6 项） |')
  lines.push('| :--- | ---: | ---: | :--- |')
  for (const row of invokeEntries) {
    const sample = [...row.invokes, ...row.sends]
      .slice(0, 6)
      .map((c) => `\`${c}\``)
      .join(', ')
    lines.push(
      `| \`${row.file}\` | ${row.invokes.length} | ${row.sends.length} | ${sample || '—'} |`,
    )
  }
  lines.push('')

  // 6. Cross-Package Dependencies & Boundary Check
  lines.push('## 6. 工作区跨包依赖与边界检查')
  lines.push('')
  lines.push(
    `- **边界检查结果**：${boundaryViolations.length === 0 ? 'PASS（0 新增违规；`packages/ui` 零 Electron/Node 导入，7 个编辑器零反向依赖 `apps/shell`）' : `FAIL（${boundaryViolations.length} 项违规）`}`,
  )
  if (CONFIG.grandfatheredBoundaryExceptions.length > 0) {
    lines.push(
      `- **已知历史遗留例外（禁止新增，共 ${CONFIG.grandfatheredBoundaryExceptions.length} 处）**：${CONFIG.grandfatheredBoundaryExceptions.map((e) => `\`${e}\``).join(', ')}`,
    )
  }
  for (const v of boundaryViolations) {
    lines.push(`  - VIOLATION: \`${v}\``)
  }
  lines.push('')
  lines.push('| 工作区目录 | 包名 | 依赖的 `@mifolio/*` 工作区包（含 bundled devDeps） |')
  lines.push('| :--- | :--- | :--- |')
  for (const row of wsDeps) {
    const allDeps = [...new Set([...row.deps, ...row.devDeps])].sort()
    const depsStr =
      allDeps.length > 0 ? allDeps.map((d) => `\`${d.replace('@mifolio/', '')}\``).join(', ') : '—'
    lines.push(`| \`${row.path}\` | \`${row.name}\` | ${depsStr} |`)
  }
  lines.push('')

  return lines.join('\n')
}

// ---- Snapshot Mode ----

function getWorkingTreeDirtyFiles() {
  const statusOut = git(['status', '--porcelain=v1', '-uall', '-z']).stdout
  const entries = statusOut.split('\0').filter(Boolean)
  const files = []
  for (let i = 0; i < entries.length; i++) {
    const entry = entries[i]
    const code = entry.slice(0, 2)
    let filePath = entry.slice(3)
    if (code.includes('R') || code.includes('C')) {
      // Rename/copy entry consumes the next NUL-separated path (original path)
      i++
    }
    filePath = normPath(filePath)
    if (filePath.endsWith('/')) continue
    files.push({ code, path: filePath })
  }
  return files
}

function runSnapshot(outPath) {
  const target = outPath || defaultSnapshotPath()
  const dirty = getWorkingTreeDirtyFiles()
  const hashes = {}
  const files = {}
  for (const item of dirty) {
    const hash = sha256File(item.path)
    hashes[item.path] = hash
    files[item.path] = {
      hash,
      lines: countLines(item.path),
      signals: countFileContractSignals(item.path),
    }
  }
  const head = git(['rev-parse', 'HEAD']).stdout.trim()
  const payload = {
    repoRoot: REPO_ROOT,
    head,
    createdAt: new Date().toISOString(),
    fileCount: dirty.length,
    hashes,
    files,
  }
  mkdirSync(dirname(target), { recursive: true })
  writeFileSync(target, JSON.stringify(payload, null, 2) + '\n', 'utf8')
  console.log(
    `arch-check --snapshot: saved ${dirty.length} dirty/untracked file hashes to ${target}`,
  )
}

// ---- Impact Mode ----

function parseNumstatZ(output) {
  const stats = new Map()
  const tokens = output.split('\0')
  for (let i = 0; i < tokens.length; i++) {
    const tok = tokens[i]
    if (!tok) continue
    const parts = tok.split('\t')
    if (parts.length < 3) continue
    const added = parts[0] === '-' ? 0 : Number(parts[0]) || 0
    const deleted = parts[1] === '-' ? 0 : Number(parts[1]) || 0
    let file
    if (parts[2] === '') {
      // Rename or copy: next two NUL-separated entries are oldPath, newPath
      const oldPath = tokens[i + 1] || ''
      const newPath = tokens[i + 2] || ''
      i += 2
      file = normPath(newPath || oldPath)
    } else {
      file = normPath(parts.slice(2).join('\t'))
    }
    if (!file) continue
    stats.set(file, { added, deleted, net: added - deleted })
  }
  return stats
}

function filterDiffAddedLinesByFiles(rawDiff, allowedFiles) {
  const kept = []
  let currentFile = null
  for (const line of rawDiff.split(/\r?\n/)) {
    if (line.startsWith('diff --git ')) {
      currentFile = null
      continue
    }
    if (line.startsWith('+++ b/')) {
      const p = normPath(line.slice(6).replace(/\t$/, ''))
      currentFile = allowedFiles.has(p) ? p : null
      continue
    }
    if (currentFile && line.startsWith('+') && !line.startsWith('+++')) {
      kept.push(line.slice(1))
    }
  }
  return kept
}

function collectImpactData({ snapshotPath, range }) {
  let changedFiles
  let numstat = new Map()
  let diffAddedLines = []
  const preDirtyChanged = new Map()
  let modeLabel = 'working-tree (HEAD vs workspace)'

  if (range) {
    modeLabel = `git range (${range})`
    numstat = parseNumstatZ(git(['diff', '--numstat', '-z', range]).stdout)
    changedFiles = [...numstat.keys()].sort()
    const rawDiff = git(['diff', '-U0', range]).stdout
    diffAddedLines = rawDiff
      .split(/\r?\n/)
      .filter((l) => l.startsWith('+') && !l.startsWith('+++'))
      .map((l) => l.slice(1))
  } else {
    const dirty = getWorkingTreeDirtyFiles()
    let snapshot = null
    if (snapshotPath) {
      if (!existsSync(snapshotPath)) {
        throw new Error(`Snapshot file not found: ${snapshotPath}`)
      }
      snapshot = JSON.parse(readFileSync(snapshotPath, 'utf8'))
      modeLabel = `working-tree since snapshot (${snapshotPath})`
    }

    const nsHead = parseNumstatZ(git(['diff', '--numstat', '-z', 'HEAD']).stdout)
    const filtered = []
    const freshDiffFilter = new Set()

    for (const item of dirty) {
      if (snapshot) {
        const curHash = sha256File(item.path)
        const hasSnap = Object.prototype.hasOwnProperty.call(snapshot.hashes ?? {}, item.path)
        if (hasSnap && snapshot.hashes[item.path] === curHash) {
          continue
        }
        filtered.push(item.path)
        const snapMeta = snapshot.files?.[item.path]
        if (hasSnap && snapMeta) {
          const delta = countLines(item.path) - (snapMeta.lines ?? 0)
          numstat.set(item.path, {
            added: Math.max(0, delta),
            deleted: Math.max(0, -delta),
            net: delta,
          })
          preDirtyChanged.set(item.path, snapMeta.signals ?? {})
          continue
        }
      } else {
        filtered.push(item.path)
      }

      if (nsHead.has(item.path)) {
        numstat.set(item.path, nsHead.get(item.path))
        freshDiffFilter.add(item.path)
      } else {
        const lc = countLines(item.path)
        numstat.set(item.path, { added: lc, deleted: 0, net: lc })
      }
    }

    changedFiles = [...new Set(filtered)].sort()
    if (freshDiffFilter.size > 0) {
      const rawDiff = git(['diff', '-U0', 'HEAD']).stdout
      diffAddedLines = filterDiffAddedLinesByFiles(rawDiff, freshDiffFilter)
    }
  }

  // Group by workspace
  const workspaces = new Map()
  for (const f of changedFiles) {
    const parts = f.split('/')
    const ws = parts[0] === 'apps' || parts[0] === 'packages' ? `${parts[0]}/${parts[1]}` : parts[0]
    workspaces.set(ws, (workspaces.get(ws) ?? 0) + 1)
  }

  // Touched domains
  const touchedDomains = new Set()
  for (const f of changedFiles) {
    for (const [slug, re] of Object.entries(CONFIG.domainRoutes)) {
      if (re.test(f)) touchedDomains.add(`docs/architecture/domains/${slug}.md`)
    }
  }

  // Host mega-file deltas
  const hostDeltas = []
  for (const [hostFile, [, warnDelta]] of Object.entries(CONFIG.hostMegaFiles)) {
    if (numstat.has(hostFile)) {
      const st = numstat.get(hostFile)
      hostDeltas.push({
        file: hostFile,
        added: st.added,
        deleted: st.deleted,
        net: st.net,
        warnDelta,
        exceeded: st.net > warnDelta,
      })
    }
  }

  // Tier-1 redline hits
  const redlineHits = changedFiles.filter((f) => CONFIG.tier1RedlinePaths.some((re) => re.test(f)))

  // Implicit contract signals in diff or new files
  const contractSignals = new Set()
  for (const line of diffAddedLines) {
    if (isCommentOrTypeLine(line)) continue
    for (const pat of CONTRACT_PATTERNS) {
      if (pat.re.test(line)) contractSignals.add(pat.label)
    }
  }
  for (const [file, prevSignals] of preDirtyChanged.entries()) {
    const curSignals = countFileContractSignals(file)
    for (const [label, count] of Object.entries(curSignals)) {
      if (count > (prevSignals[label] ?? 0)) contractSignals.add(label)
    }
  }
  if (!range) {
    const nsHeadKeys = new Set(
      parseNumstatZ(git(['diff', '--numstat', '-z', 'HEAD']).stdout).keys(),
    )
    for (const f of changedFiles) {
      if (preDirtyChanged.has(f) || nsHeadKeys.has(f)) continue
      const sigs = countFileContractSignals(f)
      for (const label of Object.keys(sigs)) {
        contractSignals.add(`${label} (new file ${f})`)
      }
    }
  }

  // Boundary violations (skip live-tree scan in historical --range mode; scope to changed files under --snapshot)
  const changedSet = new Set(changedFiles)
  const boundaryViolations = range
    ? []
    : snapshotPath
      ? changedFiles.length > 0
        ? scanBoundaryViolations(changedSet)
        : []
      : scanBoundaryViolations()

  // Objective minimum requirement tier
  const prodFiles = changedFiles.filter(
    (f) => /^(apps|packages)\//.test(f) && !f.includes('/tests/') && !f.includes('.test.'),
  )
  const prodWorkspaces = [...workspaces.keys()].filter((w) => /^(apps|packages)\//.test(w))
  const totalNetLines = prodFiles.reduce((acc, f) => acc + Math.abs(numstat.get(f)?.net ?? 0), 0)
  const tierReasons = []
  let minTier = 'L0'

  if (redlineHits.length > 0) {
    minTier = 'L2'
    tierReasons.push(`touched ${redlineHits.length} Tier-1 redline file(s)`)
  }
  if (prodWorkspaces.length >= 3) {
    minTier = 'L2'
    tierReasons.push(`spans ${prodWorkspaces.length} workspaces (${prodWorkspaces.join(', ')})`)
  }
  if (prodFiles.length >= 20) {
    minTier = 'L2'
    tierReasons.push(`touches ${prodFiles.length} production files (>= 20)`)
  }
  if (changedFiles.some((f) => /^(apps|packages)\/[^/]+\/package\.json$/.test(f))) {
    minTier = 'L2'
    tierReasons.push('modifies workspace package.json dependency/export boundary')
  }
  if (
    minTier === 'L0' &&
    (prodFiles.length > 3 || totalNetLines > 80 || contractSignals.size > 0)
  ) {
    minTier = 'L1'
    if (prodFiles.length > 3) tierReasons.push(`touches ${prodFiles.length} production files (> 3)`)
    if (totalNetLines > 80) tierReasons.push(`net production line delta ${totalNetLines} (> 80)`)
    if (contractSignals.size > 0) tierReasons.push(`touches implicit/IPC contract signals`)
  }
  if (tierReasons.length === 0) {
    tierReasons.push('small isolated or docs/test-only change')
  }

  // Recommended regression tests
  const recommendedE2e = new Set()
  for (const f of changedFiles) {
    for (const [re, specs] of CONFIG.regressionMap) {
      if (re.test(f)) {
        for (const t of specs.split(' ')) recommendedE2e.add(`e2e/${t}.spec.ts`)
      }
    }
  }

  // Numbered Warnings for Review 2
  const warnings = []
  for (const v of boundaryViolations) {
    warnings.push(`Boundary violation: ${v}`)
  }
  for (const h of hostDeltas) {
    if (h.exceeded) {
      warnings.push(
        `Host mega-file growth: ${h.file} net +${h.net} lines (threshold +${h.warnDelta}) — extract into dedicated module`,
      )
    }
  }
  if (redlineHits.length > 0) {
    warnings.push(
      `Tier-1 redline file(s) modified (${redlineHits.slice(0, 5).join(', ')}${redlineHits.length > 5 ? ', ...' : ''}) — independent read-only subagent review required`,
    )
  }
  if (contractSignals.size > 0) {
    warnings.push(
      `Implicit/IPC contract surface touched (${[...contractSignals].join(', ')}) — verify both producer & consumer and sync docs/architecture/domains/editor-contract.md or sync-cli-mcp.md`,
    )
  }
  for (const dom of [...touchedDomains].sort()) {
    if (prodFiles.length > 0 && !changedSet.has(dom)) {
      warnings.push(
        `Domain code changed without updating ${dom} — verify whether architecture facts drifted`,
      )
    }
  }
  if (prodFiles.length > 3 && !changedSet.has('docs/architecture/features.md')) {
    warnings.push(
      'Cross-file production change without updating docs/architecture/features.md — check whether feature map or regression links changed',
    )
  }
  if (!range && changedFiles.length > 0) {
    const invFull = join(REPO_ROOT, CONFIG.inventoryPath)
    if (existsSync(invFull)) {
      const freshInv = buildInventoryMarkdown()
      const currentInv = readFileSync(invFull, 'utf8').replace(/\r\n/g, '\n')
      if (freshInv !== currentInv) {
        warnings.push(
          `${CONFIG.inventoryPath} is stale — run \`node tools/arch-check.mjs --inventory\``,
        )
      }
    } else {
      warnings.push(
        `${CONFIG.inventoryPath} is missing — run \`node tools/arch-check.mjs --inventory\``,
      )
    }
  }

  return {
    mode: modeLabel,
    changedFileCount: changedFiles.length,
    prodFileCount: prodFiles.length,
    workspaces: Object.fromEntries([...workspaces.entries()].sort((a, b) => b[1] - a[1])),
    touchedDomains: [...touchedDomains].sort(),
    minTier,
    tierReasons,
    hostDeltas,
    redlineHits,
    contractSignals: [...contractSignals].sort(),
    boundaryViolations,
    recommendedE2e: [...recommendedE2e].sort(),
    warnings,
  }
}

function printImpactReport(report) {
  console.log('=== Architecture Impact Report ===')
  console.log(`Scope: ${report.mode}`)
  console.log(
    `Changed files: ${report.changedFileCount} (production code: ${report.prodFileCount})`,
  )
  console.log(`Minimum Requirement Tier: ${report.minTier} (${report.tierReasons.join('; ')})`)
  console.log('')
  console.log('Workspaces:')
  const wsEntries = Object.entries(report.workspaces)
  if (wsEntries.length === 0) console.log('  (none)')
  else {
    for (const [ws, count] of wsEntries) console.log(`  - ${ws}: ${count} file(s)`)
  }
  console.log('')
  console.log('Touched Architecture Domains:')
  if (report.touchedDomains.length === 0) console.log('  (none)')
  else {
    for (const d of report.touchedDomains) console.log(`  - ${d}`)
  }
  console.log('')
  console.log('Host Mega-File Deltas:')
  if (report.hostDeltas.length === 0) console.log('  (none touched)')
  else {
    for (const h of report.hostDeltas) {
      const tag = h.exceeded ? 'EXCEEDED' : 'OK'
      console.log(
        `  - ${h.file}: +${h.added}/-${h.deleted} (net ${h.net >= 0 ? '+' : ''}${h.net}, threshold +${h.warnDelta}) [${tag}]`,
      )
    }
  }
  console.log('')
  console.log('Implicit / IPC Contract Signals:')
  if (report.contractSignals.length === 0) console.log('  (none detected)')
  else {
    for (const s of report.contractSignals) console.log(`  - ${s}`)
  }
  console.log('')
  console.log('Recommended Regression E2E:')
  if (report.recommendedE2e.length === 0) console.log('  (none mapped)')
  else {
    for (const t of report.recommendedE2e)
      console.log(`  - npx playwright test --config e2e/playwright.config.ts ${t}`)
  }
  console.log('')
  console.log(`Review 2 Warnings (${report.warnings.length}):`)
  if (report.warnings.length === 0) {
    console.log('  (none)')
  } else {
    report.warnings.forEach((w, idx) => {
      console.log(`  [W${idx + 1}] ${w}`)
    })
  }
}

// ---- Check Mode ----

function extractBacktickedRepoPaths(mdText) {
  const refs = new Set()
  const re = /`([^`\r\n]+)`/g
  let m
  while ((m = re.exec(mdText)) !== null) {
    const token = m[1].trim()
    if (
      !token ||
      token.includes(' ') ||
      token.includes('*') ||
      token.includes('<') ||
      token.includes('>')
    )
      continue
    const clean = token.split('#')[0]
    if (
      /^(apps|packages|tools|docs|e2e)\/[A-Za-z0-9._/@-]+$/.test(clean) ||
      /^(AGENTS|CLAUDE|README)\.md$/.test(clean)
    ) {
      refs.add(clean)
    }
  }
  return [...refs].sort()
}

function extractSymbolRefs(mdText) {
  const refs = []
  const re =
    /`((?:apps|packages|tools)\/[A-Za-z0-9._/-]+\.(?:ts|tsx|mjs|cjs|js))#([A-Za-z0-9_$]+)`/g
  let m
  while ((m = re.exec(mdText)) !== null) {
    refs.push({ file: m[1], symbol: m[2] })
  }
  return refs
}

function runCheck({ strict }) {
  const warnings = []

  // 1. Inventory freshness
  const invFull = join(REPO_ROOT, CONFIG.inventoryPath)
  if (!existsSync(invFull)) {
    warnings.push(`Missing generated inventory: ${CONFIG.inventoryPath} (run --inventory)`)
  } else {
    const expected = buildInventoryMarkdown()
    const actual = readFileSync(invFull, 'utf8').replace(/\r\n/g, '\n')
    if (expected !== actual) {
      warnings.push(
        `Stale generated inventory: ${CONFIG.inventoryPath} differs from current codebase (run --inventory)`,
      )
    }
  }

  // 2. Line-count budgets
  const allDocLimits = {
    ...CONFIG.docLineLimits,
    ...Object.fromEntries(
      Object.keys(CONFIG.domainRoutes).map((slug) => [
        `docs/architecture/domains/${slug}.md`,
        CONFIG.domainDocLineLimit,
      ]),
    ),
  }
  for (const [docPath, maxLines] of Object.entries(allDocLimits)) {
    const full = join(REPO_ROOT, docPath)
    if (!existsSync(full)) {
      warnings.push(`Missing required architecture doc: ${docPath}`)
      continue
    }
    const lc = countLines(docPath)
    if (lc > maxLines) {
      warnings.push(`Doc line budget exceeded: ${docPath} is ${lc} lines (limit <= ${maxLines})`)
    }
  }

  // 3. Backticked path & symbol reference verification
  const docFiles = [
    'AGENTS.md',
    'CLAUDE.md',
    'docs/requirements/README.md',
    ...walkFiles('docs/architecture', (f) => f.endsWith('.md') && !f.endsWith('/inventory.md')),
  ].filter((f) => existsSync(join(REPO_ROOT, f)))

  for (const docFile of docFiles) {
    const text = readText(docFile)
    for (const refPath of extractBacktickedRepoPaths(text)) {
      if (!existsSync(join(REPO_ROOT, refPath))) {
        warnings.push(`Broken path reference in ${docFile}: \`${refPath}\` does not exist`)
      }
    }
    for (const { file, symbol } of extractSymbolRefs(text)) {
      if (!existsSync(join(REPO_ROOT, file))) continue
      const content = readText(file)
      if (!content.includes(symbol)) {
        warnings.push(`Broken symbol reference in ${docFile}: \`${file}#${symbol}\` not found`)
      }
    }
  }

  // 4. Boundary rules
  for (const v of scanBoundaryViolations()) {
    warnings.push(`Boundary violation: ${v}`)
  }

  if (warnings.length === 0) {
    console.log('arch-check: OK (0 warnings)')
    return 0
  }

  const label = strict ? 'FAIL' : 'ADVISORY WARNINGS'
  console.warn(`arch-check: ${label} (${warnings.length})`)
  warnings.forEach((w, idx) => console.warn(`  [C${idx + 1}] ${w}`))
  return strict ? 1 : 0
}

// ---- CLI Dispatch ----

function printUsage() {
  console.error(
    'Usage: node tools/arch-check.mjs <--inventory | --snapshot [--out <path>] | --impact [--snapshot <path>] [--range <git-range>] [--json] | --check [--strict]>',
  )
}

function main() {
  const args = process.argv.slice(2)
  const cmd = args.shift()
  if (!cmd) {
    printUsage()
    process.exit(2)
  }

  if (cmd === '--inventory') {
    const md = buildInventoryMarkdown()
    const target = join(REPO_ROOT, CONFIG.inventoryPath)
    mkdirSync(dirname(target), { recursive: true })
    writeFileSync(target, md, 'utf8')
    console.log(`arch-check --inventory: wrote ${relative(REPO_ROOT, target).replace(/\\/g, '/')}`)
    return
  }

  if (cmd === '--snapshot') {
    let outPath = ''
    while (args.length > 0) {
      const a = args.shift()
      if (a === '--out') outPath = args.shift() || ''
      else {
        console.error(`Unexpected argument: ${a}`)
        process.exit(2)
      }
    }
    runSnapshot(outPath)
    return
  }

  if (cmd === '--impact') {
    let snapshotPath = ''
    let range = ''
    let asJson = false
    while (args.length > 0) {
      const a = args.shift()
      if (a === '--snapshot') snapshotPath = args.shift() || ''
      else if (a === '--range') range = args.shift() || ''
      else if (a === '--json') asJson = true
      else {
        console.error(`Unexpected argument: ${a}`)
        process.exit(2)
      }
    }
    const report = collectImpactData({ snapshotPath, range })
    if (asJson) console.log(JSON.stringify(report, null, 2))
    else printImpactReport(report)
    return
  }

  if (cmd === '--check') {
    const strict = args.includes('--strict')
    const unknown = args.filter((a) => a !== '--strict')
    if (unknown.length > 0) {
      console.error(`Unexpected argument: ${unknown[0]}`)
      process.exit(2)
    }
    process.exit(runCheck({ strict }))
  }

  printUsage()
  process.exit(2)
}

main()
