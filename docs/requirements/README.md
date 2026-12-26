# Mifolio 需求台账与双闭环复核（Requirements）

> 本目录是主仓库内受 Git 版本管理的**轻量需求卡与 Review 1 / Review 2 留档区**（方案 A）。
>
> - 设计效果图、草稿与私密记录仍放在 `.gitignore` 忽略的 `界面打板/`，不要提交进本目录。
> - 历史早期需求 `REQ-001`–`REQ-008` 归档于本机旧台账 `dev-docs/REQUIREMENTS.md`；新体系自 `REQ-009`（`0.14.2`–`0.14.6` 回填）起统一在主仓维护。
> - 完整分级规则与开发流程见根目录 [`AGENTS.md`](../../AGENTS.md)。

---

## 1. 需求索引总表

| ID          | 标题                                                           | 等级 |       版本 / 状态        | 关联提交               | 文档                                                                 |
| :---------- | :------------------------------------------------------------- | :--: | :----------------------: | :--------------------- | :------------------------------------------------------------------- |
| **REQ-009** | Ribbon 菜单越界修复与 Markdown 工作区 Vault 解析               |  L1  | `0.14.2`–`0.14.3` 已完成 | `3c7588ca`, `d15fed21` | [`REQ-009`](./REQ-009-markdown-workspace-vault-and-ribbon-escape.md) |
| **REQ-010** | 系统托盘常驻（自定义菜单）与 Markdown 关系图谱引擎升级         |  L1  |     `0.14.4` 已完成      | `c8e45ae0`             | [`REQ-010`](./REQ-010-system-tray-and-markdown-graph-upgrade.md)     |
| **REQ-011** | 外部 AI 改写后的 Docs / Markdown 改动高亮审阅                  |  L1  |     `0.14.4` 已完成      | `a350af9a`             | [`REQ-011`](./REQ-011-external-ai-edit-highlighting.md)              |
| **REQ-012** | 冷启动开屏动画（书本翻页 + 笔迹 Logo 与守卫）                  |  L1  |     `0.14.5` 已完成      | `e230e36e`             | [`REQ-012`](./REQ-012-launch-splash.md)                              |
| **REQ-013** | 同应用跨标签页偏好设置实时同步（`useStorageFollow`）           |  L1  |     `0.14.5` 已完成      | `266ab0d8`             | [`REQ-013`](./REQ-013-cross-tab-preference-sync.md)                  |
| **REQ-014** | 分离窗口复用壳顶栏与 Windows 释放停靠（含 Esc/程序移动防误判） |  L1  |     `0.14.5` 已完成      | `a55e4668`, `2b3c5f9e` | [`REQ-014`](./REQ-014-detached-windows-strip-and-dock.md)            |
| **REQ-015** | 侧栏丝滑淡入淡出与编辑器内容同步滑移（及内置 AI 提示清理）     |  L1  |     `0.14.6` 已完成      | `717398e2`, `d308174e` | [`REQ-015`](./REQ-015-silky-sidebar-fade-and-glide.md)               |
| **REQ-016** | 全应用阻尼动效体系、侧栏树修复与弹层包含块/视口防裁切加固      |  L2  |          已完成          | `205af579`             | [`REQ-016`](./REQ-016-ux-motion-and-popover-hardening.md)            |

---

## 2. 防走过场规则（Anti-Gaming Rules）

1. **AC 锁定后不可偷偷改写**：Review 1 必须逐字原样复述需求卡里的每条 `AC-N`，禁止合并、弱化或事后改成“实际做出来的样子”。
2. **证据必须来自真实执行**：每条 AC 需贴真实执行的命令、单测/E2E 结果或可复现操作验证；禁止写“经代码审查确认没问题”充当验收证据。未测的项必须诚实标 `未测` 并说明原因。
3. **Review 2 必须逐号清零告警**：必须粘贴 `node tools/arch-check.mjs --impact` 输出的所有 `[W1]`, `[W2]`, ... 编号告警，逐条写明处理结果或明确豁免理由。
4. **L2 / Tier-1 红线必须独立盲审**：触碰 `docs/architecture/README.md` §3 红线或被 `--impact` 判为 `L2` 时，必须由**无历史对话上下文的只读子代理**独立复核 diff、AC 与架构影响。

---

## 3. L1 / L2 需求卡标准模板（新建需求时复制）

```markdown
# REQ-XXX：<简明中文标题>

- **等级**：`L1` / `L2`（开工预估；最终不低于 `arch-check --impact` 判定）
- **状态**：`对齐中` / `开发中` / `已完成`
- **关联提交**：`<待填>`
- **涉及架构分册**：`docs/architecture/domains/<domain>.md`

## 1. 背景与目标

- 要解决什么问题：
- 明确非目标（Non-Goals）：

## 2. 架构影响预评估与改动白名单（开工前填写）

- 是否触碰 Tier-1 红线（隐式契约 / `packages/ui` / 宿主巨文件 / 打包 / `BUILTIN_AI_ENABLED`）：是 / 否
- 拟改动路径白名单：

## 3. 验收标准（AC，开工前锁定）

- **AC-1**：...
- **AC-2**：...

## 4. Review 1：需求兑现核查（提交前填写）

| AC   | 原文复述 | 真实执行证据（命令 / 测试 / E2E 结果） | 结论 |
| :--- | :------- | :------------------------------------- | :--: |
| AC-1 | ...      | `npm run ...` -> PASS                  | PASS |

- **遗漏与非目标自查**：是否覆盖边界态/亮暗主题/缩放，是否未误改 Non-Goals。

## 5. Review 2：架构耦合与文档同步（提交前填写）

- **`arch-check --impact` 判定**：最低等级 `L?`；逐号回应告警：
  - `[W1]` ...
- **架构文档同步**：`features.md` / `domains/*.md` / `generated/inventory.md` / `arch-check --check` 结果。
- **独立只读子代理审查（仅 L2 / Tier-1 红线必填）**：审查结论与遗留风险。
```
