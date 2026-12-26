# Shell 主壳领域架构（Windows / Tabs / Sidebar / Tray）

> 覆盖目录：`apps/shell/`（主进程 `src/main/`、预加载 `src/preload/`、共享契约 `src/shared/`、壳渲染层 `src/renderer/`）。
> 核心原则：**`apps/shell/src/main/index.ts`（9,158 行）与 `Home.tsx`（2,932 行）只做薄注册与组装，新功能严禁塞入，必须独立模块封装。**

---

## 1. 窗口模型与多入口预加载

`apps/shell/electron.vite.config.ts` 将壳拆为 **1 个主进程包 + 6 个 preload 入口 + 6 个 renderer HTML 页面**：

| 页面 / Preload                                  | 对应主进程模块                                       | 用途与层级理由                                                                                                                 |
| :---------------------------------------------- | :--------------------------------------------------- | :----------------------------------------------------------------------------------------------------------------------------- |
| `index.html` + `preload/index.ts`               | `index.ts`, `tab-manager.ts`, `workspace-sidebar.ts` | 主壳窗口（`AppFrame` / `TabBar` / `WorkspaceSidebar` / `Home`），以及 `?mode=detached` 模式下的分离窗口顶栏（`DetachedStrip`） |
| `new-menu.html` + `preload/new-menu.ts`         | `new-menu-popup.ts`                                  | 新建文档动效浮窗（独立 `BrowserWindow`，防止被 `WebContentsView` 遮挡）                                                        |
| `vault-menu.html` + `preload/vault-menu.ts`     | `vault-menu-popup.ts`                                | 工作区切换浮窗（同上，越过 `WebContentsView` 层级）                                                                            |
| `tray-menu.html` + `preload/tray-menu.ts`       | `tray-menu-popup.ts`                                 | 系统托盘 Scheme-A 自定义菜单窗口                                                                                               |
| `pdf-password.html` + `preload/pdf-password.ts` | `pdf-password-dialog.ts`                             | PDF 密码输入模态窗口                                                                                                           |
| `update.html` + `preload/update.ts`             | `update-window.ts`                                   | 强引导自动更新弹窗                                                                                                             |

**`WebContentsView` 层级铁律**：

- 文档标签页作为子 `WebContentsView` 挂在主 `BrowserWindow` 上，**永远覆盖壳 DOM**。
- 因此：任何需盖过文档区的浮层必须走独立 `BrowserWindow` 或原生 `Menu.popup()`；编辑器聚焦时也要生效的壳快捷键（`Ctrl+\`、`Ctrl+Shift+F`、`Ctrl+Shift+O` 等）必须在主进程挂载到 `WebContents` 的 `before-input-event` 统一拦截。

---

## 2. `TabManager`：标签生命周期、预热池与休眠保位

核心文件：`apps/shell/src/main/tab-manager.ts`（1,573 行）、`tab-hibernation.ts`、`tab-view-state.ts`、`tab-lifecycle.ts`、`tab-document-actions.ts`、`ui-scale.ts`。

### 2.1 视图布局与缩放边界

- `TabManager` 负责维护所有 `TabRecord`（`home` 无子视图，隐藏所有编辑器视图即露出壳自身的 `Home.tsx`）。
- 文档区几何边界由 `computeScaledContentBounds`（`apps/shell/src/main/ui-scale.ts`）统一扣除：顶栏高度 + 左侧栏占宽（`workspace-sidebar.ts`）+ 外部冲突条高度（`external-sync.ts#getTopBannerHeightPx`），并按全局 `uiScale` 折算。
- 当启动开屏或全屏壳遮罩处于激活态时，通过 `TabManager.setCovered()` 临时隐藏活跃 `WebContentsView`，防止文档视图刺穿壳动画。

### 2.2 空闲预热池（Prewarm Spare Pool）

- 每个空闲编辑器渲染器常驻内存可观（实测 Docs ~105 MB、Sheets ~140 MB、Markdown ~45 MB）。
- 因此默认配置 `DEFAULT_PREWARMED = 'markdown'`（环境变量 `MIFOLIO_PREWARM=markdown,docs,sheets` 可在测试或特殊场景扩开），最多保留 `MAX_SPARE_VIEWS = 3` 个空闲槽位，延时预热并在消耗后补充（`SPARE_REPLENISH_MS = 1500`）。

### 2.3 标签休眠与阅读位置恢复

- 策略纯函数位于 `apps/shell/src/main/tab-hibernation.ts#pickTabsToSleep`：
  - `DEFAULT_MAX_LIVE_TABS = 3`（当前页 + 最近 2 页免休眠）；
  - `DEFAULT_IDLE_MS = 5 * 60_000`（后台满 5 分钟）；
  - `SLEEP_SWEEP_INTERVAL_MS = 60_000`（每分钟巡检）；
  - `MEMORY_BUDGET_SHARE = 0.3`（总进程内存超物理内存 30% 时忽略空闲时长，每次巡检回收最老 1 个候选页）。
- **免休眠保护**：活跃页、已固定（`pinned`）、脏未保存、存在活跃外部 AI 审阅高亮（`hasActiveExternalReview`）或近期被 CLI/MCP 访问过的标签不参与休眠。
- **保位闭环**：休眠前 `tab-view-state.ts#captureViewState`（2s 超时保护）调用渲染层 `window.__mifolioViewState.capture()` 存下视口状态并销毁 `webContents`；用户切回重建视图后 `restoreViewState` 轮询调用 `hook.restore()`；若用户通过 CLI `goto` 显式跳转，`dropViewState` 立即丢弃旧位置。

---

## 3. 分离窗口与拖拽回停靠（Detached Windows）

核心文件：`apps/shell/src/main/detached-windows.ts`、`apps/shell/src/shared/tab-drag-geometry.ts`、`apps/shell/src/renderer/src/DetachedStrip.tsx`、`apps/shell/src/renderer/src/TabBar.tsx`。

- **统一外壳**：拖出或「在新窗口打开」后，独立 `BrowserWindow` 加载壳渲染器 `?mode=detached`，复用壳的 `DetachedStrip` 顶栏（菜单、文档标签抓手、关闭、「回到主窗口」按钮 + 系统标题栏覆盖按钮），并将原 `WebContentsView` 无损过户到独立窗（`DetachedTab`），保持文档编辑态与撤销栈不丢。
- **拖拽防膨胀**：高分屏小数缩放下反复 `setPosition` 会每帧把窗口宽度向上取整拉大 1px；必须用固定尺寸的 `setBounds` 且仅在坐标真实变化时驱动。
- **Windows 释放停靠与防崩溃约束**：
  - 接近主窗顶栏时进入两段视觉反馈：靠近亮虚线槽 + 窗体淡至 85%；进入顶栏区打开真实标签占位「松开以停靠」+ 窗体淡至 12% 幽灵态；离开立即复原。
  - **禁止在 `moved` 事件回调里同步销毁窗口**（会导致 Electron 崩溃），必须延后到下一个 event-loop turn 执行 dock 与销毁。
  - **防误判**：首次 `will-move` 记录拖拽起点（且 `will-move` 仅由用户手动拖拽触发，程序移动不触发，避免程序移动后窗体卡在 85% 半透明）；若 `moved` 落回起点说明用户按 `Esc` 取消拖拽，不触发停靠。
  - 现状边界：macOS / Linux 尚未迁移至释放停靠，仍保留停留停靠且 Linux 无透明渐变。

---

## 4. 常驻左侧工作区栏与丝滑折叠动效

核心文件：`apps/shell/src/main/workspace-sidebar.ts`（1,150 行）、`sidebar-motion.ts`、`sidebar-page-flip.ts`、`folder-roots.ts`、`folder-tree.ts`、`file-index/`、`apps/shell/src/shared/sidebar-api.ts`、`apps/shell/src/renderer/src/sidebar/`（含 `tree-state.ts`）。

- **结构与文件树状态机**：最左 44px 固定 `RibbonBar` + 可折叠/拖宽面板（Files / Search SQLite FTS5 / Bookmarks / QuickSwitcher）。多工作区根目录持久化在 `folderRoots`（通过 `@mifolio/electron-utils` `FOLDER_ROOTS_KEY` 共享给 Markdown vault 解析）。文件树展开态持久化于 `workspaceSidebar.expandedDirs`，由纯函数模块 `apps/shell/src/renderer/src/sidebar/tree-state.ts` 治理：
  - `parsePersistedExpandedDirs` 读取 `localStorage` 时按 `normalizePathKey` 统一归一化路径，消除 Windows 大小写/分隔符差异造成的重复键；
  - `collectVisibleDirsToLoad` 从当前可见根自顶向下遍历，父目录列表到达后立即级联加载嵌套已展开子目录，且不预加载折叠祖先或非活跃工作区下的子树；
  - `resolveToggleDirTransition` 在目录被标记已展开但尚未加载列表且无在途请求时，首次点击改为补载并展示而非静默切换为折叠；
  - `FilesPanel.tsx` 通过 `FolderAccordion`（`0fr ↔ 1fr` 懒挂载双向折叠，双 rAF 起帧）与 `useSpringActiveGlide` / `useSpringHoverTrack` 实现平滑展开与指示器滑移。
- **丝滑折叠协同（Plan A 阻尼曲线）**：
  - 统一时序由 `apps/shell/src/shared/sidebar-api.ts` 定义：`SIDEBAR_EASING = 'cubic-bezier(0.22, 1, 0.36, 1)'`、`SIDEBAR_EXPAND_MS = 240`、`SIDEBAR_COLLAPSE_MS = 200`（通过 `sidebarTransitionDurationMs(open)` 分发，兼容导出 `SIDEBAR_TRANSITION_MS = SIDEBAR_EXPAND_MS`）。
  - **文档标签模式**：折叠/展开侧栏时，壳不能直接硬改 `WebContentsView` bounds（会导致编辑器视口回弹与闪烁）。主进程由 `sidebar-motion.ts`（内置 Newton-Raphson + 二分精确曲线求解器 `evaluateCubicBezier` / `easeDamped`，与 CSS `--ease-damped` 100% 锁相）编排，经 `sidebar-page-flip.ts`（共用 `SIDEBAR_EASING`）调用编辑器挂载在 `window[Symbol.for('mifolio.sidebarMotion')]` 的 GPU 合成层锁与滑移动画，与壳 CSS 淡出/展开严格同频。详细契约见 [`editor-contract.md`](./editor-contract.md)。
  - **Home 视图模式**：由 `apps/shell/src/renderer/src/AppFrame.tsx`（`homeSqueezing`）在同帧同步过渡 `.ws-panel-clip` 宽度与 `.app-frame-content` `margin-inline-start`（相同 `sidebarTransitionDurationMs` 与 `SIDEBAR_EASING`），使侧栏边框紧贴 Home 内容平滑挤压，消除空白缝隙且支持中途反向打断。

---

## 5. 系统托盘常驻、关闭守卫与启动开屏

- **系统托盘**（`system-tray.ts`、`tray-menu-popup.ts`、`window-close-guard.ts`、`apps/shell/src/renderer/src/tray-menu.tsx`）：
  - 开启托盘常驻时，点击主窗口关闭按钮由 `window-close-guard.ts` 拦截为隐藏主窗，保留后台托盘图标与 MCP/热更新能力；真正退出才触发全量脏文档保存确认与 `clearOpenDocuments`。
  - 右键托盘图标弹出自绘 `tray-menu.html` 窗口（支持主题、快捷新建、恢复窗口、退出）。
- **启动开屏**（`splash-gate.ts`、`apps/shell/src/renderer/src/splash/splash.ts`）：
  - 纯 SVG + rAF + 3 张切层 WebP（~77 KB），约 2.9s，任意点击/按键跳过，尊重 `prefers-reduced-motion`。
  - 仅在真实冷启动打开可见窗口时播放一次；reload、二次实例唤起、托盘恢复、静默进托盘与 E2E 运行均跳过；带主进程 watchdog 防止渲染器未确认导致 `setCovered` 永久锁死文档视图。

---

## 6. 变更壳模块时的常见坑与必跑校验

1. **不要往 `index.ts` / `tab-manager.ts` 堆业务逻辑**：先建独立 `src/main/<feature>.ts` + `src/shared/<feature>-api.ts`，在 `index.ts` 只留初始化调用。
2. **改了 `src/preload/*.ts` 必须重编预加载**（`npm run predev` 或 `npm run build -w @mifolio/shell`），否则渲染层静默白屏或报 `undefined`。
3. **改了几何/缩进/顶栏高度**：同步核对 `ui-scale.ts`、`tab-manager.ts`、`external-sync.ts` 与 `sidebar-motion.ts` 四处联动。
4. **必跑验证**：`npm run typecheck -w @mifolio/shell`、`npm run test -w @mifolio/shell`，以及 `arch-check --impact` 推荐的对应 `e2e/*.spec.ts`。
