# Mifolio 架构总览（Architecture Map）

> 本目录是 Mifolio 的架构真相源。独立演进（不再同步上游 `origin`），核心目标是**控耦合、明契约、防回归、可长期维护**。
> 实时代码事实清单见自动生成文件 [`docs/architecture/generated/inventory.md`](./generated/inventory.md)（严禁手改，由 `node tools/arch-check.mjs --inventory` 生成）。

---

## 1. 进程与运行拓扑

```text
+-----------------------------------------------------------------------------+
|  Electron Main Process（由 apps/shell/electron.vite.config.ts 打包为单产物）    |
|  - apps/shell/src/main/index.ts（壳生命周期、窗口、IPC 总线、菜单）            |
|  - TabManager / DetachedWindows / WorkspaceSidebar / SystemTray / Splash    |
|  - ExternalSync / OpenDocuments / ControlServer / McpServer (:3093)         |
|  - 静态打包并托管全部 7 个编辑器的 apps/*/src/main/*-main.ts                   |
+-------------------+-------------------------+-------------------------------+
                    | IPC / executeJavaScript | Local HTTP / Named Pipe / JSON
        +-----------+-----------+             +---------------+
        v                       v                             v
+---------------+   +-----------------------+   +-----------------------------+
| Shell Renderer|   | 7 Editor Renderers    |   | 外部进程与原生引擎           |
| AppFrame      |   | WebContentsView(盖在  |   | - packages/cli (mifolio CLI)|
| TabBar        |   | 壳 DOM 之上) / 独立窗  |   | - 外部 AI Agent (MCP :3093) |
| Sidebar / Home|   | docs/sheets/slides/   |   | - xlsx-sidecar.exe (Rust)   |
| + 5 轻量弹窗页|   | pdf/markdown/html/wb  |   | - win-clipboard-helper.exe  |
+---------------+   +-----------------------+   +-----------------------------+
```

- **单主进程编译合并**：7 个编辑器的 `src/main/*-main.ts` 直接被 `apps/shell` 导入并打进壳主进程；改了任意编辑器主进程代码，必须重编 `@mifolio/shell` 才会生效。
- **多渲染进程隔离**：每个打开的文档标签页是独立的 `WebContentsView`（每页约 150–300 MB），通过休眠策略（`tab-hibernation.ts`）与预热池（`tab-manager.ts`）控制内存与首开速度。
- **本地优先 + 外部 AI 协同**：内置 AI 由 `BUILTIN_AI_ENABLED = false` 编译期关闭；外部 AI 通过 `mifolio` CLI、本地 MCP 服务（`127.0.0.1:3093`）或直接写磁盘文件驱动 7 格式实时热更新。

---

## 2. 按任务选读路由表

动代码前，按本次改动范围**只读对应的 1–2 篇分册**，不必全读：

| 你要改什么                                                        | 先读文档                                                     | 必查自动清单 / 护栏                                         |
| :---------------------------------------------------------------- | :----------------------------------------------------------- | :---------------------------------------------------------- |
| 不知道某功能在哪实现 / 中英文术语对照                             | [`features.md`](./features.md)                               | `node tools/arch-check.mjs --impact`                        |
| 窗口、标签页、休眠/预热、分离拖拽、侧栏、托盘、启动开屏           | [`domains/shell.md`](./domains/shell.md)                     | `e2e/tab-tear-off-dock.spec.ts` 等                          |
| 跨编辑器隐式契约（滑动/保位/CLI 跳转/跨 tab 偏好/AI 高亮/主题）   | [`domains/editor-contract.md`](./domains/editor-contract.md) | [`generated/inventory.md`](./generated/inventory.md) §1、§3 |
| 外部热更新、冲突条、`open-documents.json`、CLI 控制通道、MCP 服务 | [`domains/sync-cli-mcp.md`](./domains/sync-cli-mcp.md)       | `e2e/external-sync-real-user.spec.ts`                       |
| `packages/*` 跨包边界、Rust Sidecar、内建 AI 开关、构建打包、i18n | [`domains/packages-build.md`](./domains/packages-build.md)   | [`generated/inventory.md`](./generated/inventory.md) §6     |

---

## 3. Tier-1 架构红线（触碰即升级 L2 + 独立只读审查）

以下 7 条红线直接保护核心稳定性与耦合边界；任何改动触及红线时，**必须按 L2 流程建需求卡并在提交前走独立只读子代理 Review**：

1. **`packages/ui` 严禁引入 Electron / Node 运行时依赖**
   - 原因：`packages/ui` 被全部 8 个渲染进程共享打包，引入主进程或 `node:*` API 会直接破坏 renderer bundle 与跨环境单测。
2. **编辑器之间严禁互相直引，且严禁反向导入 `apps/shell`**
   - 原因：壳通过 `tab-manager.ts` 与 `packages/electron-utils/src/external-sync-bus.ts` 单向协调编辑器；反向依赖或横向互引会造成循环打包与隐蔽耦合（现有 3 处历史遗留：`markdown` 引用 `docs` 的 `word-count` 与 `icons`、`html` 引用 `docs` 的 `icons`，登记在 `arch-check.mjs` 中禁止扩增）。
3. **禁止继续膨胀巨型宿主文件**
   - 原因：`apps/shell/src/main/index.ts`（9,100+ 行）、`apps/shell/src/renderer/src/Home.tsx`（2,900+ 行）与各编辑器 `App.tsx`（最高 15,500+ 行）已经极重；新能力必须在独立模块封装，宿主只留薄胶水注册（壳宿主净增 >30–40 行、编辑器 `App.tsx` 净增 >60–80 行即触发 `arch-check --impact` 告警）。
4. **`WebContentsView` 层级铁律不可破坏**
   - 原因：文档标签页是原生 `WebContentsView`，永远绘制在壳 HTML DOM 之上。跨边界浮层必须使用独立弹窗 `BrowserWindow` 或原生 `Menu.popup()`；全局快捷键必须在主进程 `before-input-event` 拦截；启动开屏/遮罩必须同步调用 `TabManager.setCovered()`。
5. **隐式契约变更必须双端核对并同步文档**
   - 原因：`Symbol.for('mifolio.*')`、`window.__mifolioViewState`、`window.__mifolioControl`、`webContents.executeJavaScript`、`open-documents.json`、`control.json` 与 `useStorageFollow` 绕过了 TypeScript 跨进程编译期类型检查，只改一端会静默失效。
6. **主题 token 与文档内容绝对隔离；外部 AI 审阅高亮严禁写入持久化输出**
   - 原因：UI 壳颜色必须走 `packages/ui/src/tokens.css` 语义变量（`npm run check:theme-colors`）；文档内容与保存/导出/打印产物必须与明暗主题及外部 AI 改动装饰完全解耦。
7. **`BUILTIN_AI_ENABLED = false` 与外部 CLI/MCP 桥接互不误伤**
   - 原因：内置 AI 模块处于编译期静默冻结状态，任何清理或重构不得破坏 `mifolio` CLI、本地 MCP 服务（`127.0.0.1:3093`）、PDF 原生涂黑/OCR 及设置「集成」页。

---

## 4. 架构护栏常用命令

```powershell
node tools/arch-check.mjs --inventory   # 重新生成 docs/architecture/generated/inventory.md
node tools/arch-check.mjs --snapshot    # 在临时目录记录当前脏工作区哈希基线（零修改工作区）
node tools/arch-check.mjs --impact      # 分析当前改动的影响域、最低需求等级、告警与建议 E2E
node tools/arch-check.mjs --check       # 离线核对 inventory 新鲜度、文档路径/符号引用、行数预算与边界
```
