# 宿主 ↔ 编辑器契约领域架构（Editor Contracts）

> 覆盖范围：壳进程与 7 个编辑器渲染层之间的所有**隐式运行时契约**、跨标签页状态契约、主题与命令总线规范。
> 实时契约扫描清单（精确到每个文件与调用点）见 [`docs/architecture/generated/inventory.md`](../generated/inventory.md) §1、§3、§4。

---

## 1. 为什么存在隐式契约（以及为什么它们是 Tier-1 红线）

Mifolio 有 7 个独立编辑器渲染进程（`docs` / `sheets` / `slides` / `pdf` / `markdown` / `html` / `whiteboard`），每个编辑器拥有各自的 `preload/index.ts`。为了让壳在不膨胀 7 套 preload 接口的前提下统一调度跨编辑器能力，部分高频壳动作采用 **`webContents.executeJavaScript` + `window` 全局钩子 / `Symbol.for` 注册表**。

**核心风险**：这些契约跨越进程边界且通过字符串代码执行，**TypeScript 编译器无法检查两端签名是否漂移**。改动任意一端必须同时核对另一端并跑实机 E2E。

---

## 2. 六大跨进程 / 跨标签页核心契约

### 2.1 侧栏折叠与内容区同步滑移（`Symbol.for('mifolio.sidebarMotion')`）

- **壳端调用方**：`apps/shell/src/main/sidebar-page-flip.ts` + `apps/shell/src/main/sidebar-motion.ts`（共用 `apps/shell/src/shared/sidebar-api.ts` 的 `SIDEBAR_EASING = 'cubic-bezier(0.22, 1, 0.36, 1)'` 与 `sidebarTransitionDurationMs`，展开 240ms / 收起 200ms；`sidebar-motion.ts` 用 `evaluateCubicBezier` / `easeDamped` 与 CSS `--ease-damped` 锁相）
- **共享运行时**：`packages/ui/src/sidebar-motion.ts`（导出 `SIDEBAR_MOTION_KEY` 与 `registerSidebarMotionTarget`）
- **接入方（5/7）**：`docs`、`slides`、`pdf`、`markdown`、`html`（`sheets` 与 `whiteboard` 暂未接入，壳检测到 `rt` 不存在时自动安全降级为直接切换 bounds）。
- **架构约束**：壳永远不硬编码编辑器的 DOM 选择器或 fit-zoom 算法；每个编辑器通过 `registerSidebarMotionTarget` 自行声明滚动容器、缩放冻结回调与居中偏移计算；`sidebar-page-flip.ts` 经 `executeJavaScript` 调用 `SidebarMotionRuntime` 的 10 个方法并透传 `SIDEBAR_EASING`，两端签名必须严格一致。
- **动效时序**：收起时先 `armCollapseLock` 冻结 `ResizeObserver`/fit-zoom → 改 bounds → `startCollapseGlide` 滑移 → `armCollapseCommitClear` 释放；展开时先 `prepareExpand` 预提升 GPU 合成层避免第 1 帧回弹 → `startPreparedExpand` → 结束清理。

### 2.2 标签休眠阅读位置保持（`window.__mifolioViewState`）

- **壳端调用方**：`apps/shell/src/main/tab-view-state.ts`（`captureViewState` / `holdViewState` / `restoreViewState` / `dropViewState`）
- **共享注册器**：`packages/ui/src/view-state.ts#publishViewState`
- **接入方（6/7）**：`docs`、`sheets`、`slides`、`markdown`、`html`、`whiteboard`（`pdf` 当前未接入）。
- **架构约束**：壳对 `ViewState` 载荷完全不透明（仅视为 `object` 透传）；`capture` 带 2s 超时防卡死休眠巡检；若发生显式 `goto` 跳转（如 CLI `mifolio open --page`），`control-handlers.ts` 必须调用 `dropViewState(wc)`，防止旧阅读位置覆盖用户的显式跳转。

### 2.3 CLI 控制与定位钩子（`window.__mifolioControl`）

- **壳端调用方**：`apps/shell/src/main/control-handlers.ts`（`controlHandler`、`gotoTabTarget`）
- **协议定义**：`packages/cli/src/control-protocol.ts`
- **接入方（4/7）**：`docs`（`--block`）、`sheets`（`--range`）、`slides`（`--slide`）、`pdf`（`--page`）。
- **行为契约**：渲染器尚未加载完文档时返回 `{ status: 'not_ready' }`，壳按 250ms 间隔轮询直至就绪或 20s 超时；支持 `cmd: 'goto'` 与 `cmd: 'selection'`，严禁在此通道开放写文件或任意代码执行。

### 2.4 全局 UI 缩放（`--ui-scale`）

- **壳端注入方**：`apps/shell/src/main/ui-scale.ts` 通过 `executeJavaScript` 向壳与全部活跃/新创建 `WebContentsView` 写入 `document.documentElement.style.setProperty('--ui-scale', factor)`，并同步修正 `computeScaledContentBounds`。
- **渲染层约定**：顶栏、侧栏、弹层等壳级尺寸需尊重 `--ui-scale`，避免高分屏缩放下 `WebContentsView` 顶部留缝或遮盖顶栏。

### 2.5 跨标签页偏好同步（`localStorage` + `useStorageFollow`）

- **共享 Hook**：`packages/ui/src/storage-follow.ts#useStorageFollow`
- **接入方（5/7）**：`docs`、`sheets`、`slides`、`pdf`、`markdown` 及共享组件 `packages/ui/src/QatBar.tsx`（全仓共 49 个文件读写 `localStorage`）。
- **核心约束**：
  1. 同一编辑器的多个标签页同源共享 `localStorage`，`window` 的 `storage` 事件只会广播到**其他**标签页，不会触发写入页自身。
  2. **禁止在 `useEffect` 里把 React state 无条件写回 `localStorage`**——否则刚同步来的其他 tab 修改会被旧 state 反向覆盖（参见 `266ab0d8` 修复）。必须仅在用户交互事件处理函数里写 `localStorage`（例外：主壳单实例独占键如 `workspaceSidebar.expandedDirs` 位于 `apps/shell/src/renderer/src/sidebar/WorkspaceSidebar.tsx`，不走跨标签 `useStorageFollow`，仍须用 `hasPersistedInitRef` 跳过首帧回写，并通过 `apps/shell/src/renderer/src/sidebar/tree-state.ts#parsePersistedExpandedDirs` 归一化键名）。
  3. Ribbon 折叠状态刻意保持**按窗口独立**，不走跨标签同步。

### 2.6 外部 AI 改动高亮审阅（Docs / Markdown）

- **共享核心**：`packages/ui/src/external-change-diff.ts`（块对齐 + token 级 diff）+ `packages/ui/src/ExternalReloadToast.tsx`（「AI 有过改动 | 我知道了」持久胶囊）
- **编辑器实现**：`apps/docs/src/renderer/editor/external-change-review.ts`、`apps/markdown/src/renderer/editor/externalChangeReview.ts` + `PlainTextEditor.tsx`
- **休眠联动**：激活审阅态时通过 `packages/electron-utils/src/external-sync-bus.ts#emitExternalReviewChanged` 通知壳，防止标签页在审阅期间被休眠清空高亮。
- **绝对边界**：高亮属于纯视图装饰（ProseMirror Decoration / Source Overlay），**严禁污染保存（`.docx`/`.md`）、HTML 导出或打印输出**（见 `apps/docs/src/renderer/html-export.ts`、`apps/markdown/src/renderer/export/printHtml.ts`）。

---

## 3. 进程内 `Symbol.for` 单例守卫（`@mifolio/electron-utils`）

为防止壳与编辑器主进程在同一个 `WebContents` 或进程内重复安装监听，`packages/electron-utils` 使用进程级 `Symbol.for` 幂等标记：

- `Symbol.for('mifolio.context-menu-installed')` / `Symbol.for('mifolio.context-menu-interceptors')`（`packages/electron-utils/src/context-menu.ts`）
- `Symbol.for('mifolio.drop-open-installed')`（`packages/electron-utils/src/drop-open.ts`）
- `Symbol.for('mifolio.navigation-guard-installed')`（`packages/electron-utils/src/navigation-guard.ts`）
- `Symbol.for('mifolio.shared-path-grants')`（`packages/electron-utils/src/path-grants.ts`：跨主进程模块共享用户授权读写路径白名单）

---

## 4. 跨编辑器 UI 规范、动效原语与弹层契约

1. **主题与动效 Token 强约束**（详规则见 `CLAUDE.md`）：
   - 所有 UI 壳颜色与动效曲线必须使用 `packages/ui/src/tokens.css` 语义变量（含 Plan A 阻尼动效变量 `--dur-micro` / `--dur-fast` / `--dur-pop` / `--dur-expand` / `--dur-modal` / `--dur-exit`、`--ease-damped` / `--ease-spring-pop` / `--ease-spring-knob` / `--ease-exit`、`--pop-*` / `--modal-scale-from` / `--motion-press-scale`）；新增 token 必须同时写入 `:root`、`[data-theme='dark']`、`@media (prefers-color-scheme: dark)` 三处，由 `npm run check:theme-colors` 校验。
   - `tokens.css` 与 `packages/ui/src/index.ts` 自动引入 `packages/ui/src/motion.css`（零原始色值）；条件挂载的弹层/弹窗/Toast 统一经 `packages/ui/src/use-presence.ts#usePresence` 保持 `data-state="closing"` 完成 140ms 退场后再卸载，滑动指示器经 `packages/ui/src/spring-indicator.ts`（`useSpringActiveGlide` / `useSpringHoverTrack`）驱动，全链路必须尊重 `prefers-reduced-motion: reduce`。
   - 文档内容颜色（纸张底色、单元格填充、幻灯片、PDF 位图、导出样式）绝不引用壳 token；暗色纸面（Dark Page）仅作屏幕显示层重映射，绝不影响保存/打印。
2. **CSS 包含块（Containing Block）铁律（防 `position: fixed` 弹层裁切）**：
   - **严禁在任何承载 `position: fixed` 下拉菜单/色板/弹窗的祖先容器稳态上设置 `backdrop-filter`、`filter`、`transform`、`will-change: transform` 或 `contain: layout`**（最早源于 Ribbon 40px 顶栏 `backdrop-filter` 裁切，见 `3c7588ca`）。
   - 具体落实：`[data-ribbon-body]`（`packages/ui/src/ribbon-collapse.css`）的 peek 进场动画必须用 `animation-fill-mode: backwards` 并在稳态落回 `transform: none`；侧栏平滑挤压抽屉 `.ui-motion-drawer` / `.ui-motion-drawer-y`（`packages/ui/src/motion.css`）仅设 `contain: style`，内层 `.ui-motion-drawer-inner` 打开稳态强制 `transform: none`；`MiniToolbar`（`packages/ui/src/mini-toolbar.css`）将毛玻璃 `backdrop-filter` 下沉到 `::before` 伪元素避免困住子级色板/下拉。
3. **弹层视口边界钳制（Viewport Clamp）与 Z-Index 分层契约**：
   - Chromium 对 CSS `position-anchor` 弹层按未滚动布局空间求值后再叠加 `-scrollLeft`/`-scrollTop`，可把可滚动 Ribbon 或侧栏内的 `position: fixed` 弹层推出视口。统一由 `packages/ui/src/popover-clamp.ts`（`clampFixedPopover` / `clampAbsolutePopoverX` / `useFixedPopoverClamp` / `useAbsolutePopoverClampX`，供 `Dropdown`、`ColorPicker`、`QatBar`、`CommandSearchBox`、`RibbonEdgeScroll` 复用）在 `marginLeft`/`marginRight` 与 `marginTop`/`marginBottom` 上做像素钳制（自动探测 `flip-inline`/`flip-block` 的右/底锚定边），**严禁写入 `transform`** 以免覆盖进退场关键帧或创建新包含块。
   - 浮层层级统一对齐 `tokens.css` 的 `--z-popover`（200）/ `--z-modal`（600）/ `--z-tooltip`（800）；Ribbon 内部常驻控件（如 `.ribbon-collapse-btn` `z-index: 5`）必须严格低于弹层层级。
4. **Docs 统一命令总线**：
   - Docs 菜单栏、Ribbon、右键菜单共享 `apps/docs/src/shared/commands.ts` + `apps/docs/src/renderer/commands/menu-commands.ts`（`runCommand(id, payload)`），禁止控件直接操作编辑器内核；校验脚本：`npm run check:docs-commands`。
5. **i18n Hook 陷阱**：
   - `useI18n()` 返回的 `t` 函数非引用稳定，**严禁放入 `useEffect`/`useMemo`/`useCallback` 依赖数组**。

---

## 5. Capability × 7-Apps 覆盖现状速览

精确矩阵由 `node tools/arch-check.mjs --inventory` 自动生成并维护在 [`generated/inventory.md`](../generated/inventory.md) §1。核心差异：

- **全 7 格式全覆盖**：External Hot-Reload、PDF Export。
- **部分覆盖（按格式语义差异）**：
  - `AI Change Review`：`docs`、`markdown`（后续若扩至其他格式，必须复用 `packages/ui/src/external-change-diff.ts` 并保持视图层隔离）。
  - `CLI Control`：`docs`、`sheets`、`slides`、`pdf`。
  - `Sidebar Glide`：`docs`、`slides`、`pdf`、`markdown`、`html`（`sheets` 与 `whiteboard` 缺省降级）。
  - `Tab Sleep ViewState`：除 `pdf` 外 6 格式均接入。
  - `Cross-Tab Prefs`：`docs`、`sheets`、`slides`、`pdf`、`markdown`（5 格式）。
  - `Crash Recovery`：`docs`、`sheets`、`slides`（3 个重型 OOXML 格式）。
