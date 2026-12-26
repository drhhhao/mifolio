# REQ-009：Ribbon 菜单越界修复与 Markdown 工作区 Vault 解析

- **等级**：`L1`（历史回填）
- **状态**：`已完成`（`0.14.2`–`0.14.3`）
- **关联提交**：`3c7588ca`（2026-12-23）、`d15fed21`（2026-12-23）
- **涉及架构分册**：`docs/architecture/domains/editor-contract.md`、`docs/architecture/domains/sync-cli-mcp.md`

## 1. 背景与目标

1. 浮起卡片式 Ribbon 曾为 40px 顶栏添加 `backdrop-filter`，意外创建了 `position: fixed` 包含块，导致 Docs / HTML / Markdown / PDF / Sheets / Slides 的工具栏下拉菜单被 40px Ribbon 裁切甚至不可见。
2. Markdown 双链解析、反向链接、标签、补全、图片嵌入与关系图谱此前始终绑定默认保存目录作为 vault，导致存放在侧栏其他工作区目录中的笔记图谱为空、无反链与无标签。

- **非目标**：不改变折叠态 Ribbon Peek 的不透明覆层样式；不调整单库 400 节点上限数值。

## 2. 关键实现与改动范围

- 移除 6 个编辑器 `styles.css` 顶栏无效 `backdrop-filter`，折叠态 `packages/ui/src/ribbon-collapse.css` 改用不透明表面色。
- 在 `packages/electron-utils/src/vault-root.ts` 新增共享 `configuredVaultRoot` / `pickVaultRoot`：按包含笔记的最内层工作区根（默认保存目录或侧栏 `folderRoots`）定位 vault，否则退回笔记自身目录；未保存笔记沿用默认保存目录。
- `apps/markdown/src/main/wiki-index.ts` 在超过 400 节点截断时优先保留带双向连边的笔记，先丢弃孤立节点。

## 3. 验收标准（回填）

- **AC-1**：Ribbon 下拉菜单（段落样式、Markdown 主题/纸张菜单等）不再被 40px 顶栏裁切，且指针下方命中菜单本身。
- **AC-2**：位于侧栏任意工作区目录的 Markdown 笔记可正常解析双链、反链、标签与关系图谱。
- **AC-3**：超过 400 节点的仓库截断图谱时优先保留有连边节点而非孤立节点。

## 4. Review 1 / Review 2（历史提交验证留档）

- **验证证据（来自提交记录）**：
  - `e2e/markdown-theme-picker.spec.ts` 增强指针命中检查（`3c7588ca`）；
  - `packages/electron-utils/tests/vault-root.test.ts`、`apps/markdown/tests/wiki-index.test.ts` 与 `e2e/markdown-graph-workspace.spec.ts`（`d15fed21`）。
- **架构同步**：`backdrop-filter` 裁切陷阱已写入 `docs/architecture/domains/editor-contract.md`；`pickVaultRoot` 与 400 节点策略已写入 `docs/architecture/domains/sync-cli-mcp.md`。
