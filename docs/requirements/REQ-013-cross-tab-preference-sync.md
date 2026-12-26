# REQ-013：同应用跨标签页偏好设置实时同步（`useStorageFollow`）

- **等级**：`L1`（历史回填）
- **状态**：`已完成`（`0.14.5`）
- **关联提交**：`266ab0d8`（2026-12-25）
- **涉及架构分册**：`docs/architecture/domains/editor-contract.md`

## 1. 背景与目标

同一编辑器的多个标签页同源共享 `localStorage`，但过去各标签页只在初始化时读一次 React state，导致在一个标签页修改视图/拼写/夜间模式/QAT 等偏好后，已打开的其他标签页无法同步生效，甚至部分 `useEffect` 还会把旧 state 反向写回覆盖新设置。

- **非目标**：Ribbon 折叠态刻意保持按窗口独立，不纳入跨标签同步；不改变未接入跨标签偏好的 HTML / Whiteboard 独立逻辑。

## 2. 关键实现与改动范围

- 在 `packages/ui/src/storage-follow.ts` 新增共享 Hook `useStorageFollow(keys, onChange)`，监听 `window` 的 `storage` 事件并过滤关注键集合。
- 接入 5 个编辑器与共享组件：`apps/docs/src/renderer/App.tsx`（及批注模式、字体替换、样式区、隐藏空白、Zotero 自动刷新等子模块）、`apps/sheets/src/renderer/App.tsx`（含十字高亮、拼写、状态栏统计）、`apps/slides/src/renderer/App.tsx`（含参考线网格）、`apps/pdf/src/renderer/App.tsx`（夜间模式）、`apps/markdown/src/renderer/App.tsx`（拼写检查）及 `packages/ui/src/QatBar.tsx`。
- 将拼写检查、修订选项等写入点从 `useEffect` 迁回用户交互处理器，根除旧标签页回写覆盖新值的竞态。

## 3. 验收标准（回填）

- **AC-1**：在同应用的一个标签页切换偏好设置后，已打开的其他标签页实时同步更新 UI 状态，无需重载。
- **AC-2**：其他标签页同步读入新值时，不会触发反向写回把刚改过的偏好覆盖回旧值。
- **AC-3**：Ribbon 折叠状态保持按窗口独立，不随其他标签页折叠/展开。

## 4. Review 1 / Review 2（历史提交验证留档）

- **验证证据（来自提交记录）**：`packages/ui/tests/storage-follow.test.ts`、`apps/docs/tests/whitespace-pref.test.ts`。
- **架构同步**：`useStorageFollow` 契约与“禁止在 `useEffect` 写回 `localStorage`”约束已写入 `docs/architecture/domains/editor-contract.md`，并在 `docs/architecture/generated/inventory.md` §1、§4 自动追踪。
