# REQ-015：侧栏丝滑淡入淡出与编辑器内容同步滑移

- **等级**：`L1`（历史回填）
- **状态**：`已完成`（`0.14.6`）
- **关联提交**：`717398e2`（2026-12-26）、`d308174e`（2026-12-26）
- **涉及架构分册**：`docs/architecture/domains/shell.md`、`docs/architecture/domains/editor-contract.md`

## 1. 背景与目标

1. 解决展开/收起左侧常驻工作区栏时 `WebContentsView` 瞬切 bounds 导致的文档跳动、fit-zoom 闪烁与第 1 帧回弹，实现侧栏淡入淡出与编辑器内容区 GPU 同步滑移。
2. 清理 Docs / Sheets / HTML 全 23 语种状态栏与提示文案中残余的内置 AI 面板引用。

- **非目标**：不让壳硬编码各编辑器的 DOM 选择器或缩放计算；Sheets 与 Whiteboard 暂不接入内容区滑移（安全降级为直接切换 bounds）。

## 2. 关键实现与改动范围

- **共享动效运行时**：新增 `packages/ui/src/sidebar-motion.ts`，将编辑器自注册运行时挂载于不可枚举的 `window[Symbol.for('mifolio.sidebarMotion')]`（导出 `SIDEBAR_MOTION_KEY` / `registerSidebarMotionTarget`）。
- **壳端编排与桥接**：新增 `apps/shell/src/main/sidebar-motion.ts` 与 `apps/shell/src/main/sidebar-page-flip.ts`，联动 `tab-manager.ts`、`workspace-sidebar.ts`、`AppFrame.tsx` 与 `WorkspaceSidebar.tsx`，按「锁 zoom/预提 GPU 层 → 改 bounds → 同步滑移 → 释放清理」时序协同。
- **编辑器接入（5/7）**：`apps/docs`、`apps/slides`、`apps/pdf`、`apps/markdown`、`apps/html` 各自注册自身滚动与居中契约（`apps/html` 同时补充 preview inspector 协同）。
- **残留文案清理（`d308174e`）**：清理 Docs / Sheets / HTML 共 69 个语种分片文件中的内置 AI 面板提示语。

## 3. 验收标准（回填）

- **AC-1**：展开与收起左侧工作区栏时，壳侧栏淡入淡出与已接入的 5 个编辑器内容区同步滑移，无起帧回弹、无 fit-zoom 抖动。
- **AC-2**：未注册 `sidebarMotion` 运行时的编辑器（Sheets / Whiteboard）自动无报错降级。
- **AC-3**：Docs / Sheets / HTML 全语种提示语不再残留内置 AI 面板入口文案。

## 4. Review 1 / Review 2（历史提交验证留档）

- **验证证据（来自提交记录）**：`packages/ui/tests/sidebar-motion.test.ts`、`packages/ui/tests/ribbon-fit-motion.test.ts`、`apps/shell/tests/workspace-sidebar.test.ts`、`e2e/sidebar-smooth-toggle.spec.ts`（773 行实机 E2E）。
- **架构同步**：`Symbol.for('mifolio.sidebarMotion')` 契约与 5/7 接入现状已写入 `docs/architecture/domains/editor-contract.md`、`docs/architecture/domains/shell.md` 与 `docs/architecture/generated/inventory.md` §1、§3。
