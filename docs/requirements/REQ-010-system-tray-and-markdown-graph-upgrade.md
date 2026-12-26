# REQ-010：系统托盘常驻与 Markdown 关系图谱引擎升级

- **等级**：`L1`（历史回填）
- **状态**：`已完成`（`0.14.4`）
- **关联提交**：`c8e45ae0`（2026-12-24）
- **涉及架构分册**：`docs/architecture/domains/shell.md`、`docs/architecture/domains/sync-cli-mcp.md`

## 1. 背景与目标

1. 支持应用常驻系统托盘：关闭主窗口时可选最小化隐藏到托盘继续保持后台与外部 AI 协同，提供自绘 Scheme-A 托盘右键弹窗菜单。
2. 全面升级 Markdown 关系图谱：替换旧简易布局（`graph-layout.ts`）为独立物理力导向渲染引擎与图谱分析模块（社区聚类、筛选、配色表与交互能力）。

- **非目标**：不引入外部第三方图谱渲染库；不改变 Markdown 源文件磁盘格式。

## 2. 关键实现与改动范围

- **系统托盘模块**：新增 `apps/shell/src/main/system-tray.ts`、`tray-menu-popup.ts`、`window-close-guard.ts`、`apps/shell/src/preload/tray-menu.ts`、`apps/shell/src/shared/tray-menu-api.ts`、`apps/shell/src/renderer/src/tray-menu.tsx`（及 `tray-menu.html` / `tray-menu.css`），并在 `apps/shell/electron.vite.config.ts` 注册独立 preload/renderer 入口，在 `SettingsModal.tsx` 增加托盘常驻开关。
- **Markdown 图谱引擎**：新增 `apps/markdown/src/renderer/components/graph-engine.ts`、`graph-analysis.ts`、`graph-colors.ts`，大幅升级 `GraphView.tsx`，移除旧 `graph-layout.ts`。

## 3. 验收标准（回填）

- **AC-1**：开启托盘常驻后点击关闭主窗隐藏至系统托盘，点击/右键托盘图标可恢复主窗、快捷新建或彻底退出。
- **AC-2**：`window-close-guard.ts` 在真正退出时仍执行脏文档关闭确认，不丢未保存修改。
- **AC-3**：Markdown 关系图谱支持升级后的物理仿真、图分析指标与明暗主题配色表（无内联硬编码壳色）。

## 4. Review 1 / Review 2（历史提交验证留档）

- **验证证据（来自提交记录）**：`apps/shell/tests/system-tray.test.ts`、`apps/shell/tests/window-close-guard.test.ts`、`apps/markdown/tests/graph-analysis.test.ts`、`apps/markdown/tests/graph-view.test.ts`。
- **架构同步**：独立 `tray-menu` preload/HTML 入口与托盘生命周期已写入 `docs/architecture/domains/shell.md`；图谱模块分工已写入 `docs/architecture/domains/sync-cli-mcp.md` 与 `docs/architecture/features.md`。
