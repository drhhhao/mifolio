# REQ-014：分离窗口复用壳顶栏与 Windows 释放停靠

- **等级**：`L1`（历史回填）
- **状态**：`已完成`（`0.14.5`）
- **关联提交**：`a55e4668`（2026-12-25）、`2b3c5f9e`（2026-12-25）
- **涉及架构分册**：`docs/architecture/domains/shell.md`

## 1. 背景与目标

1. 让拖出或“在新窗口打开”的独立文档窗口不再显示原生厚重标题栏/菜单栏，而是复用壳自身标签条风格（`?mode=detached` + `DetachedStrip`），视觉与主窗口完全一致。
2. 修复高分屏小数缩放下拖拽窗口每帧变宽 1px、停留即误吞回、以及 `moved` 回调内同步销毁窗口崩溃等问题；改用两段式反馈 + 松手再停靠，并拦截 Windows 按 `Esc` 取消拖拽与程序化移动导致的误停靠/卡半透明。

- **非目标**：macOS 与 Linux 的释放停靠及窗口透明度渐变暂未迁移，后续单独立项处理。

## 2. 关键实现与改动范围

- 新增 `apps/shell/src/renderer/src/DetachedStrip.tsx`，在 `main.tsx` 支持 `?mode=detached` 渲染模式，并在 `TabBar.tsx` / `tabbar.css` 实现两段式停靠槽位动画（靠近 85% 淡出 + 虚线槽，进入顶栏 12% 幽灵态 + “松开以停靠”占位标签）。
- 升级 `apps/shell/src/main/detached-windows.ts` 与 `apps/shell/src/shared/tab-drag-geometry.ts`：
  - 拖拽使用固定尺寸 `setBounds` 且仅在坐标变化时移动，消除缩放取整膨胀；
  - 停靠销毁推迟到下一个 event-loop turn；
  - Windows 首次 `will-move` 记录拖拽起点（区分用户手动拖拽与程序移动），`moved` 落回起点识别为 `Esc` 取消拖拽，不执行停靠并立即复原透明度。

## 3. 验收标准（回填）

- **AC-1**：分离窗口显示壳风格标签条（菜单、抓手、关闭、回到主窗口 + 系统标题栏按钮），且无损保留原文档视图状态。
- **AC-2**：Windows 下拖回主窗顶栏呈现两段式反馈，悬停不误吞，松手后平滑停靠回主窗且无崩溃。
- **AC-3**：拖拽中按 `Esc` 取消不会触发停靠；程序发起的窗口移动不会令窗体卡在 85% 半透明状态。

## 4. Review 1 / Review 2（历史提交验证留档）

- **验证证据（来自提交记录）**：`apps/shell/tests/detached-windows.test.ts`、`apps/shell/tests/tab-drag-geometry.test.ts`、`e2e/tab-tear-off-dock.spec.ts`、`e2e/shell-quit-with-detached-window.spec.ts`。
- **架构同步**：分离窗口架构、Windows `will-move`/`moved` 防护与跨平台现状边界已写入 `docs/architecture/domains/shell.md`。
