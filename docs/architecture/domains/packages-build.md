# 共享包、格式引擎与构建打包领域架构（Packages & Build）

> 覆盖范围：`packages/*`（25 个工作区包）、`apps/sheets/native/`（Rust 原生引擎）、`tools/`（构建与静态门禁脚本）、`apps/shell/electron-builder.cjs`。
> 实时跨包依赖矩阵见 [`docs/architecture/generated/inventory.md`](../generated/inventory.md) §6。

---

## 1. 工作区四层依赖拓扑

```text
Layer 4: apps/shell             （唯一打包宿主；汇集 7 个编辑器主进程 + CLI + MCP）
              │
Layer 3: apps/{docs,sheets,slides,pdf,markdown,html,whiteboard}
              │                 （互相隔离；严禁反向依赖 shell 或横向直引）
Layer 2: packages/ui            （纯渲染层内核：设计 Token / 共享组件 / 动效 / Diff）
         packages/electron-utils（纯主进程内核：磁盘监听 / 同步总线 / 菜单 / 安全护栏）
         packages/cli           （离线文档 CLI & 控制客户端）
              │
Layer 1: 格式引擎与基础库        （docx-engine / pptx-* / xlsx-gateway / *2docx / i18n / font-metrics / zip-gate 等）
```

### 1.1 关键边界规则

- **`packages/ui`（渲染层红线）**：严禁导入 `electron` 或 `node:*` 模块（当前 0 违规，由 `tools/arch-check.mjs --check` 自动核查）。负责承载全部跨编辑器共享渲染逻辑：
  - 主题与 Plan A 阻尼动效基础层：`tokens.css`、`motion.css`（在 `packages/ui/package.json` 的 `exports` 中新增 `./motion.css`，并由 `tokens.css` 与 `src/index.ts` 自动引入）、`use-presence.ts`（`usePresence` / `DEFAULT_EXIT_MS`）、`spring-indicator.ts`（`SPRING_PRESETS` / `useSpringActiveGlide` / `useSpringHoverTrack`）、`popover-clamp.ts`（包内共享视口边界钳制，供 `Dropdown`、`ColorPicker`、`QatBar`、`CommandSearchBox`、`RibbonEdgeScroll` 复用）；
  - 跨进程/跨标签契约与共享组件：`sidebar-motion.ts`、`view-state.ts`、`storage-follow.ts`、`external-change-diff.ts`、`ExternalReloadToast.tsx`、`FindPanel`、`ColorPicker`、`QatBar`、`MiniToolbar`、`KeyTips`、`RibbonCollapse`（含 `RibbonToggleButton`）、`RibbonEdgeScroll`、`CommandSearchBox`。
- **`packages/electron-utils`（主进程共享层）**：承载不依赖 `apps/shell` 的 Electron 主进程工具（`disk-watch.ts`、`external-sync-bus.ts`、`vault-root.ts`、`ooxml-encryption.ts`、`context-menu.ts`、`drop-open.ts`、`navigation-guard.ts`、`path-grants.ts`、`print-window.ts`、`safe-remote-url.ts`）。
- **历史遗留例外（禁止新增，共 3 处）**：`apps/markdown/src/renderer/App.tsx` 引用 `apps/docs/src/renderer/word-count.ts`，以及 `apps/markdown/src/renderer/components/icons.tsx` 与 `apps/html/src/renderer/components/icons.tsx` 复用 `apps/docs/src/renderer/components/icons.tsx`；`arch-check.mjs` 已按路径归一化登记为 grandfathered 例外，后续任何新增编辑器间直引都会立即触发边界违规；共享组件与图标应逐步下沉到 `packages/ui` 或 `packages/i18n`。

---

## 2. 格式引擎、原生 Rust Sidecar 与国际化

| 类别                  | 包 / 目录                                                                                                                       | 核心职责与注意事项                                                                                                                                                              |
| :-------------------- | :------------------------------------------------------------------------------------------------------------------------------ | :------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| **Word / OOXML 引擎** | `packages/docx-engine`, `packages/font-metrics`, `packages/zip-gate`                                                            | `.docx` 无损往返读写（只重写变更部分）；受 `check:inline-rules`、`check:page-cut-readers`、`check:table-layout-rules`、`check:font-rules`、`check:word-truths` 多项精度护栏约束 |
| **Sheets Rust 引擎**  | `packages/xlsx-gateway`, `apps/sheets/native/xlsx-engine`, `apps/sheets/native/win-clipboard-helper`                            | `xlsx-sidecar.exe`（公式/透视表/流式 patch/大表引擎）+ Windows 专属 `win-clipboard-helper.exe`（EMF 剪贴板增强）；跨平台打包路径由 `apps/shell/electron-builder.cjs` 强校验     |
| **Slides 引擎与渲染** | `packages/pptx-engine`, `packages/pptx-ops`, `packages/pptx-render`, `packages/pipelines`                                       | `.pptx` 结构操作与画布渲染；操作日志规范见 `docs/slides-op-journal.md`                                                                                                          |
| **格式转换管道**      | `packages/pdf2docx`, `html2docx`, `doc2docx`, `hwp2docx`, `odf2ooxml`, `ppt2pptx`, `compound-file`, `file-parse`, `vsdx-reader` | 本地离线多格式互转与 Visio `.vsdx` 导入；供 GUI 与 `packages/cli` 共用                                                                                                          |
| **国际化（23 语种）** | `packages/i18n` + 各 app `src/renderer/i18n/`                                                                                   | 大词典按语种分片：`i18n/strings-<domain>.ts` 聚合 `i18n/<domain>/<lang>.ts`，以 `zh.ts` 定义键集，其余语种用 `satisfies Record<keyof typeof zh, string>` 在编译期抓漏键/多余键  |

---

## 3. 休眠态内置 AI 包（`BUILTIN_AI_ENABLED = false`）

- **编译期开关**：`packages/ui/src/builtin-ai.ts` 与 `packages/electron-utils/src/builtin-ai.ts` 均导出 `export const BUILTIN_AI_ENABLED = false`。
- **静默冻结的包**：`packages/agent-core`、`packages/ai-provider`、`packages/ai-search`、`packages/project-store`。
- **为何保留在仓库中**：
  - `docx-engine` / `pptx-engine` / `ui` / `cli` 仍有部分纯类型或非聊天工具函数复用其中模块；直接物理删除需要大范围拆解依赖。
  - 编译期 `false` 已保证摇树剔除壳与 7 个编辑器中的所有内置 AI 面板、菜单、登录与云端后台（实测产物瘦身 ~10.9 MB）。
- **硬约束**：严禁重新启用内置 AI 入口或引入 Genspark 登录/云端依赖；同时确保任何减载改动不影响 `packages/cli`、本地 MCP 服务（`127.0.0.1:3093`）、PDF 原生涂黑/OCR 与「设置 → 集成」页。

---

## 4. 构建、开发与打包高频踩坑

1. **改了 `apps/*/src/main` 必须重编 `@mifolio/shell`**
   - `apps/shell/electron.vite.config.ts` 直接把各编辑器的 TS 主进程源码打包进壳主进程，不编 shell 时改动静默不生效。
2. **Preload 过期导致渲染层白屏**
   - 开发模式前会自动跑 `predev`（`tools/build-stale-preloads.mjs`），但手动修改 preload 后需确保重新构建。
3. **新增工作区依赖必须同步 `externalizeDepsPlugin` 的 `exclude`**
   - 若某 app 在 `package.json` 的 `dependencies` 中新增了 `@mifolio/*` 包却未加入打包排除列表，打包后的安装包会在启动时因找不到未构建的 TS 源码而崩溃。
4. **Release 压缩策略（`tools/electron-vite-app-config.ts`）**
   - 生产模式对 main/preload/renderer 统一启用 `esbuild` 压缩与 `charset: 'ascii'`（防止多语种字符串让 V8 把整包源码升格为 UTF-16，节省每个渲染器标签页内存）；CSS 保持原样不压缩。
5. **Windows 打包关键陷阱（`apps/shell/electron-builder.cjs`）**
   - `WIN_SIDECAR`（`xlsx-sidecar.exe`）在 `beforePack` 强校验存在，缺失即中止，避免打出「表格全死」的安装包。
   - Windows ARM64（`MIFOLIO_WIN_ARM64=1`）自动设置 `ELECTRON_BUILDER_7Z_FILTER=BCJ`，绕过 Nsis7z 无法解包 ARM64 过滤器导致静默漏解 `Mifolio.exe` 的坑。
   - 未注入 `MIFOLIO_GA4_*` / `MIFOLIO_UPDATE_URL` / `MIFOLIO_GSK_APP_ID` 时，本地源构建默认零上报、零自动更新、零外部代理头。
6. **Electron 宿主终端启动开发版**
   - 在 Mirasim / Antigravity / VS Code 等 Electron 内置终端中运行 `npm run dev` 或 Playwright E2E 前，必须清除环境变量 `ELECTRON_RUN_AS_NODE`（PowerShell：`Remove-Item Env:ELECTRON_RUN_AS_NODE -ErrorAction SilentlyContinue`）。

---

## 5. 静态门禁命令速查（`package.json`）

| 命令                                                                                                    | 守卫目标                                                    |
| :------------------------------------------------------------------------------------------------------ | :---------------------------------------------------------- |
| `npm run arch:check` / `arch:impact` / `arch:inventory`                                                 | 架构清单新鲜度、路径/符号引用、边界规则、变更影响面分析     |
| `npm run check:theme-colors`                                                                            | 渲染层 CSS 禁止新增硬编码颜色 + `tokens.css` 三态键对齐     |
| `npm run check:docs-commands`                                                                           | Docs Ribbon/右键控件必须走 `runCommand` 统一总线            |
| `npm run check:english-comments`                                                                        | Diff 级拦截新增代码中的中文注释（允许中文文档与历史旧注释） |
| `npm run check:inline-rules` / `page-cut-readers` / `table-layout-rules` / `font-rules` / `word-truths` | Docs 排版与 Word 保真规则守护                               |
| `npm run format:check` / `npm run lint` / `npm run typecheck` / `npm run test`                          | Prettier、ESLint、全工作区 TS 类型检查与 Vitest 单测        |
