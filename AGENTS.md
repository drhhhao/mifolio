# AGENTS.md — Mifolio AI 协同开发总入口（唯一规范真相源）

> Mifolio 已独立演进（不再同步上游 `origin`）。本文件约束所有在此仓库工作的 AI 代理与人类贡献者：先看架构边界、锁定需求验收标准，再写代码，最后完成双闭环复核（Review 1 + Review 2）。主题色、Docs 命令总线与构建细节同时见 `CLAUDE.md`。

---

## 1. 架构文档速查路由（改代码前只读相关 1–2 篇）

| 改动领域                                                                                 | 必读文档                                       |
| :--------------------------------------------------------------------------------------- | :--------------------------------------------- |
| 架构总览、进程拓扑、Tier-1 架构红线                                                      | `docs/architecture/README.md`                  |
| 功能实现链路索引、中文说法 ↔ 代码符号速查                                                | `docs/architecture/features.md`                |
| 主壳窗口、Tab 预热/休眠、分离拖拽、侧栏、托盘、开屏                                      | `docs/architecture/domains/shell.md`           |
| 宿主↔编辑器隐式契约（`Symbol.for`/`__mifolio*`/`executeJavaScript`/跨 tab 偏好/AI 高亮） | `docs/architecture/domains/editor-contract.md` |
| 7 格式外部热更新、冲突条、`open-documents.json`、CLI、本地 MCP (`:3093`)                 | `docs/architecture/domains/sync-cli-mcp.md`    |
| `packages/*` 跨包边界、Rust Sidecar、`BUILTIN_AI_ENABLED`、构建打包                      | `docs/architecture/domains/packages-build.md`  |
| 自动生成的实时代码事实清单（严禁手改）                                                   | `docs/architecture/generated/inventory.md`     |

---

## 2. 需求分级（L0 / L1 / L2）

开工前按改动规模确定需求等级；最终不得低于 `node tools/arch-check.mjs --impact` 判定的客观最低等级：

| 等级   | 适用范围                                                                                                                                          | 必须产出的文档与复核                                                                                                       |
| :----- | :------------------------------------------------------------------------------------------------------------------------------------------------ | :------------------------------------------------------------------------------------------------------------------------- |
| **L0** | ≤3 个文件的局部修 bug / 文案 / 单测 / 纯文档，且**不触碰**隐式契约、跨包边界、宿主巨文件膨胀与 Tier-1 红线                                        | 无需建需求卡；提交前仍需自查验收点并跑相关单测与静态门禁                                                                   |
| **L1** | 常规功能 / 1–2 个工作区改动 / 新增独立模块、IPC 或 UI 交互（未触碰 Tier-1 红线）                                                                  | 在 `docs/requirements/` 建轻量需求卡（见 `docs/requirements/README.md`），锁定 AC 与非目标，提交前完成 Review 1 + Review 2 |
| **L2** | 触碰任意 **Tier-1 红线**（隐式契约、`packages/ui` 或跨包边界、宿主巨文件重构、打包配置、`BUILTIN_AI_ENABLED`），或跨 ≥3 个工作区 / ≥20 个生产文件 | 建完整需求卡 + 架构影响预评估；提交前完成 Review 1 + Review 2 + **独立只读子代理审查（不继承历史对话上下文）**             |

> 私有草稿与设计效果图放 gitignored 的 `界面打板/`，不要混入 `docs/requirements/`。

---

## 3. 动代码前的 3 步对齐（Pre-Coding Gate）

1. **读架构，不盲改**：按第 1 节路由表读对应分册，核查是否涉及 `WebContentsView` 层级、隐式契约、主题 token 或宿主文件膨胀。
2. **锁定需求卡与 AC（L1/L2）**：写清「要解决的问题」「非目标（Non-Goals）」「拟改动白名单」与**逐条可验证的验收标准（AC-1, AC-2, ...）**；涉及界面样式/布局改动时先做打板确认。
3. **脏工作区零干扰**：若仓库已有未提交改动，先执行 `node tools/arch-check.mjs --snapshot` 记录基线哈希（写到系统临时目录，不碰工作区），后续用 `--impact --snapshot <path>` 精准隔离本次影响。

---

## 4. 提交前双闭环复核（Review 1 + Review 2）

### Review 1：需求兑现核查（严禁水过）

1. **逐条原样复述 AC**：将需求卡里的每条 AC 原文抄入 Review 1（禁止改写、合并或弱化条款）。
2. **真实执行证据**：每条 AC 必须附**实际执行过的命令/测试输出或实机 E2E 结果**（标明通过/失败/未测）；禁止用“代码看着对了”替代运行验证。
3. **遗漏与非目标核查**：显式检查是否漏做边界条件（空态/错误态/亮暗主题/缩放/多标签），以及是否误改了 Non-Goals 或顺手重构了无关模块。

### Review 2：架构耦合与文档同步核查

1. **必跑影响分析**：执行 `node tools/arch-check.mjs --impact`（必要时加 `--snapshot` 或 `--range`）。
2. **逐条回应编号告警**：工具输出的每一条 `[W1]`, `[W2]`, ... 必须在 Review 2 中**逐号回应**（说明已修复、已更新对应文档，或给出明确豁免理由），禁止跳过或忽略。
3. **同步架构文档与自动清单**：
   - 功能链路/术语/E2E 有变化 → 更新 `docs/architecture/features.md`；
   - 模块职责/契约/红线有变化 → 更新对应 `docs/architecture/domains/*.md`；
   - 依赖/IPC/隐式契约/文件行数有变化 → 重新运行 `node tools/arch-check.mjs --inventory`；
   - 最后运行 `node tools/arch-check.mjs --check` 确认无漂移、无死链、未超行数预算。
4. **L2 / Tier-1 红线强制独立复核**：若需求为 L2 或命中 Tier-1 红线，必须拉起一个**不带当前会话历史上下文的只读子代理**，仅基于需求卡 AC、git diff 与 `docs/architecture/` 独立挑刺并记录结论。

---

## 5. 代码规范与常用门禁

- **注释语言**：代码注释保持英文（`npm run check:english-comments` 仅拦截本次新增代码中的中文注释）；`AGENTS.md`、`README.md`、`docs/architecture/`、`docs/requirements/` 使用中文说明 + 英文原始路径/符号。
- **常用本地门禁**（注：仓库已移除上游 GitHub CI，全部门禁在本地执行）：
  ```powershell
  npm run arch:check              # 架构文档与边界护栏
  npm run check:theme-colors      # 主题语义 token 与三态键对齐
  npm run check:docs-commands     # Docs 命令总线校验
  npm run check:english-comments  # 新增代码英文注释校验
  npm run format:check            # Prettier 变更文件格式检查
  npm run lint:changed            # ESLint 变更文件增量检查
  npm run lint                    # ESLint 全仓检查
  ```
- **Electron 终端提示**：在 Electron 宿主终端运行 `npm run dev` 或 Playwright E2E 前，先清除 `ELECTRON_RUN_AS_NODE`。
