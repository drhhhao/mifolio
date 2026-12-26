# REQ-012：冷启动开屏动画与 `TabManager` 遮罩守卫

- **等级**：`L1`（历史回填）
- **状态**：`已完成`（`0.14.5`）
- **关联提交**：`e230e36e`（2026-12-24）
- **涉及架构分册**：`docs/architecture/domains/shell.md`

## 1. 背景与目标

为 Mifolio 真实冷启动打造轻量化、无第三方动画库的开屏动画（底座升起 → 书本翻页展开 → 一笔绘出 Mifolio 字标 → 淡出过渡到主界面，约 2.9s），同时严格保证不会在 reload、二次实例唤起、托盘恢复或 E2E 测试中误弹，且绝不因渲染器异常永久挡住文档。

- **非目标**：不引入 Lottie / GSAP 等重型动画依赖；不在静默进托盘启动时播放。

## 2. 关键实现与改动范围

- **主进程准入与守卫**：新增 `apps/shell/src/main/splash-gate.ts` 判定单进程仅播放一次的冷启动条件，并配合 `apps/shell/src/main/tab-manager.ts` 新增 `setCovered` 临时遮蔽恢复的文档 `WebContentsView`（附超时 watchdog 兜底解盖）。
- **前端动画实现**：新增 `apps/shell/src/renderer/src/splash/splash.ts`、`splash-data.ts`、`splash.css` 与 3 张切层 WebP（共 77 KB）；先以近零透明度预栅格化防首帧卡顿，任意点击/按键立即跳过，`prefers-reduced-motion` 降级为静态淡出。

## 3. 验收标准（回填）

- **AC-1**：仅在真实冷启动打开可见主窗时播放一次；刷新、重建窗口、二次实例激活、托盘恢复、静默进托盘与 E2E 环境均跳过。
- **AC-2**：播放期间已恢复的文档 `WebContentsView` 不刺穿开屏遮罩；播放完成或被跳过后立即恢复可见。
- **AC-3**：渲染器未认领或未汇报完成时，主进程 watchdog 仍能自动解除 `setCovered`，防止界面锁死。

## 4. Review 1 / Review 2（历史提交验证留档）

- **验证证据（来自提交记录）**：`apps/shell/tests/splash-gate.test.ts`、`apps/shell/tests/tab-manager.test.ts`。
- **架构同步**：`splash-gate.ts` 与 `TabManager.setCovered` 层级保护机制已写入 `docs/architecture/domains/shell.md` 与 `docs/architecture/features.md`。
