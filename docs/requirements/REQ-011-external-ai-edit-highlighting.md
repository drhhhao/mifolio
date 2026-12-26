# REQ-011：外部 AI 改写后的 Docs / Markdown 改动高亮审阅

- **等级**：`L1`（历史回填）
- **状态**：`已完成`（`0.14.4`）
- **关联提交**：`a350af9a`（2026-12-24）
- **涉及架构分册**：`docs/architecture/domains/editor-contract.md`、`docs/architecture/domains/sync-cli-mcp.md`

## 1. 背景与目标

当外部 AI / CLI 改写磁盘文件触发 Clean 热重载后，用户希望一眼看清 AI 具体改了哪些词句与段落，同时能随时一键清除高亮且不影响原始文档内容。

- **非目标**：本阶段仅覆盖 Docs（`.docx`）与 Markdown（`.md`，含 WYSIWYG 与源码视图），暂不扩至 Sheets / Slides / PDF / HTML / Whiteboard；不把 AI 高亮变成 Word 修订（Track Changes）或持久化标记。

## 2. 关键实现与改动范围

- **共享 Diff 与审阅胶囊**：在 `packages/ui/src/external-change-diff.ts` 实现块对齐 + token 级 diff；扩展 `packages/ui/src/ExternalReloadToast.tsx` 展示持久「AI 有过改动 | 我知道了」胶囊；在 `packages/ui/src/tokens.css` 增加亮暗主题审阅色 token。
- **编辑器视图层装饰**：新增 `apps/docs/src/renderer/editor/external-change-review.ts` 与 `apps/markdown/src/renderer/editor/externalChangeReview.ts`（及 `PlainTextEditor.tsx` 源码视图高亮），并在导出/打印链路确保剥离装饰。
- **休眠防丢失联动**：在 `packages/electron-utils/src/external-sync-bus.ts` 新增 `emitExternalReviewChanged` / `hasActiveExternalReview`，通知 `apps/shell/src/main/tab-manager.ts` 在审阅高亮活跃期免休眠该标签页。

## 3. 验收标准（回填）

- **AC-1**：外部连续多次改写 `.docx` 或 `.md` 后，自动重载并展示累计净差异高亮（新增/修改/删除）与审阅提示胶囊。
- **AC-2**：点击「我知道了」后高亮与删除标记全部消失，且不影响文档原本的 `<mark>` 或 Word 原生高亮。
- **AC-3**：审阅高亮绝不写入 `.docx`/`.md` 保存结果、HTML 导出或打印输出。

## 4. Review 1 / Review 2（历史提交验证留档）

- **验证证据（来自提交记录）**：`packages/ui/tests/external-change-diff.test.ts`、`packages/ui/tests/external-reload-toast.test.ts`、`apps/docs/tests/external-change-review.test.ts`、`apps/markdown/tests/external-change-review.test.ts`、`e2e/external-ai-change-review.spec.ts`（345 行实机 E2E）。
- **架构同步**：审阅装饰隔离边界与免休眠总线联动已写入 `docs/architecture/domains/editor-contract.md` 与 `docs/architecture/domains/shell.md`。
