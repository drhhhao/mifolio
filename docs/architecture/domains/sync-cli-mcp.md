# 外部热更新、CLI 与 MCP 协同领域架构（Sync / CLI / MCP）

> 覆盖范围：全 7 格式外部文件热更新、冲突保护、`open-documents.json`、`mifolio` CLI 控制通道、本地 MCP 服务（`127.0.0.1:3093`）与 Markdown 工作区 Vault 解析。

---

## 1. 全 7 格式外部 AI 实时热更新链路

```text
外部 AI / CLI / 脚本写盘
        │
        ▼
packages/electron-utils/src/disk-watch.ts（500ms watchFile 轮询 + 180ms settle 防抖）
        │
        ▼
各编辑器 apps/*/src/main/*-main.ts（屏蔽自写 beginOwnWrite/endOwnWrite；判 Clean/Dirty）
        ├── Clean ──► 自动静默重载 + 保持视口（Docs/Markdown 额外计算 AI Change Review 高亮）
        └── Dirty ──► 保留本地编辑，不静默覆盖
        │
        ▼
packages/electron-utils/src/external-sync-bus.ts（进程内解耦事件总线，零循环依赖）
        │
        ▼
apps/shell/src/main/external-sync.ts#installExternalSync
        ├── 驱动壳顶部 36px 冲突条（ExternalSyncBanner.tsx：重新加载 / 保留我的）
        ├── 驱动侧栏文件树 5 分钟 AI 更新徽记（WorkspaceSidebar）
        └── 触发 republishOpenDocuments() 刷新 userData/open-documents.json
```

### 1.1 关键设计细节

- **为什么用轮询 `fs.watchFile` 而非 `fs.watch`**：Office 工具与原子写入普遍采用「写临时文件 + rename 替换」，`fs.watch` 在跨平台下容易丢事件或断柄；`createDocumentDiskWatcher` 使用 500ms 轮询 + 180ms settle 防抖，避免 `.docx`/`.xlsx`/`.pptx`/`.pdf` 多分片二进制写入中途读到半截文件。
- **自写屏蔽与冲突基线**：编辑器自己保存前必须调用 `beginOwnWrite()`，写完后 `endOwnWrite(path)` 刷新 baseline；外部改动触发后不更新 baseline，直到渲染器显式 `acknowledge()`，防止用户在冲突期间直接按 `Ctrl+S` 悄悄覆盖外部版本。瞬态读取失败调用 `resetReported()` 在下一轮重试。
- **零循环依赖总线**：`external-sync-bus.ts` 位于 `@mifolio/electron-utils`，7 个编辑器向总线注册 `registerExternalSyncHandlers(wcId, { reloadFromDisk, keepMine })` 并派发 `emitExternalSyncEvent` / `emitDocumentDirtyChanged` / `emitExternalReviewChanged`；壳作为唯一消费方监听总线，从而编辑器永远无需依赖 `apps/shell`。
- **分离窗口联动**：`installExternalSync` 同时接入 `tabManager` 与 `detached`（`ExternalSyncDetachedHost`），确保拖出到独立窗口的文档同样具备冲突条与 `dirtyPaths` 上报。

---

## 2. `open-documents.json` 跨进程保护契约

- **写入方**：`apps/shell/src/main/open-documents.ts#publishOpenDocuments`（每次标签切换、开关、脏状态防抖 50ms 变化时原子写入 `userData/open-documents.json`，退出时 `clearOpenDocuments` 删除）。
- **读取方**：`packages/cli/src/gui.ts#guiOpenDocuments` 与 `assertNotOpenInGui`（扫描 `Mifolio`、`Mifolio-Dev`、`Mifolio Dev` 三类 profile 目录，或环境变量 `MIFOLIO_USER_DATA`）。
- **JSON 结构契约**：
  ```json
  {
    "pid": 12345,
    "updatedAt": "2026-12-26T00:00:00.000Z",
    "paths": ["/abs/a.docx"],
    "hotReloadSupported": true,
    "dirtyPaths": ["/abs/dirty.docx"]
  }
  ```
- **放行与拦截规则**：
  1. 若 `pid` 进程已不存在（崩溃残留），CLI 自动忽略该注册表。
  2. 若 `hotReloadSupported === true` 且存在 `dirtyPaths`：CLI **放行对 Clean 已打开文件的原地写入**（写完由 GUI 自动静默热更），**仅拦截 `dirtyPaths` 中的未保存文件**（除非调用方显式传 `--force`，写入后 GUI 弹冲突条）。
  3. 向下兼容：若无 `hotReloadSupported`，退化为拦截全部 `paths`。
- **路径归一化**：Windows 侧两端均经 `realpath` + `.toLowerCase()` 归一化，防止大小写或符号链接导致误放行/误拦截。

---

## 3. CLI 本地控制通道（`control.json` + Named Pipe / Unix Socket）

- **服务端**：`apps/shell/src/main/control-server.ts#startControlServer` + `apps/shell/src/main/control-handlers.ts#controlHandler`。
- **客户端**：`packages/cli/src/control.ts` + 共享协议 `packages/cli/src/control-protocol.ts`。
- **传输与鉴权**：
  - Windows 使用命名管道 `\\.\pipe\mifolio-control-<sha1(userData).slice(0,16)>`；POSIX 使用 `userData/control.sock`（权限 0600）。
  - 启动时生成随机 token 写入 `userData/control.json`（0600），请求包必须携带 `token` 并经 `timingSafeEqual` 校验；单连接单请求、64 KB 上限。
- **能力边界**：仅开放只读定位与读选区两类命令（`cmd: 'open'` 含 `--slide`/`--block`/`--range`/`--page`，以及 `cmd: 'selection'`），绝不在控制通道执行写盘或任意脚本。

---

## 4. 本地 MCP 服务（`127.0.0.1:3093`）

核心目录：`apps/shell/src/main/mcp/`。

- **服务内核**：`apps/shell/src/main/mcp/mcp-server.ts#McpServerService`
  - 运行在 Electron 主进程内（应用启动且用户在 Settings「集成」页开启后监听 `127.0.0.1:3093`，`DEFAULT_MCP_PORT = 3093`，仅绑定回环地址）。
  - 纯 `node:http` 实现，同时兼容新版 **Streamable HTTP（`/mcp`）** 与旧版 **SSE（`/sse` + `/messages`）** 双传输；请求体上限 32 MB；通过 `toolsFactory` 按客户端会话隔离工具实例，避免多 Agent 并发抢占同一个可见编辑会话。
- **工具集与渲染层桥接**：
  - 工具定义：`apps/shell/src/main/mcp/tools/`（`document-tools.ts`、`sheets-tools.ts`、`slides-tools.ts`、`pdf-tools.ts`、`whiteboard-tools.ts`、`open-documents-tools.ts`、`session-tools.ts`、`formats.ts`）。
  - GUI 实时编辑桥：`docs-bridge.ts`、`sheets-bridge.ts`、`slides-bridge.ts`、`whiteboard-bridge.ts`、`open-documents-bridge.ts`（通过 `docs:mcp-ready/result`、`sheets:mcp-ready/result` 等主进程 IPC 与活跃编辑器协作）。
  - 离线文档引擎执行：`cli-runner.ts` + `headless-cli.ts` 复用 `packages/cli` 的文档操作管道。

---

## 5. Markdown 工作区 Vault 解析与关系图谱

- **Vault 定位规则**：`packages/electron-utils/src/vault-root.ts#pickVaultRoot`
  - 双链解析、反向链接、标签、补全、跨目录图片嵌入与关系图谱均按**包含当前笔记的最内层工作区根目录**（默认保存目录或侧栏 `folderRoots`）作为 vault；若笔记不在任何工作区内，则退回笔记所在目录；未保存草稿使用默认保存目录。
- **400 节点图谱截断策略**（`apps/markdown/src/main/wiki-index.ts`）：当仓库超过 400 篇笔记时，优先保留带双向连接关系的笔记，先裁剪孤立节点，避免关系图谱丢失边。
- **图谱前端引擎**：`apps/markdown/src/renderer/components/GraphView.tsx` + `graph-engine.ts` + `graph-analysis.ts` + `graph-colors.ts`（纯前端物理布局与分析，色彩走独立画布常量表 `graph-colors.ts`）。

---

## 6. 变更本领域时的必查点

1. 修改 `open-documents.json` 字段或路径规则时，**必须同时检查 `apps/shell/src/main/open-documents.ts` 与 `packages/cli/src/gui.ts`**。
2. 修改热更新状态流时，检查 `disk-watch.ts`、`external-sync-bus.ts`、`external-sync.ts` 与 7 个 `*-main.ts` 是否一致处理 Clean/Dirty 与自写屏蔽。
3. 必跑回归：`e2e/external-sync-real-user.spec.ts`、`e2e/external-ai-change-review.spec.ts`、`e2e/cli-control.spec.ts`、`e2e/mcp-read-pdf.spec.ts`、`e2e/markdown-graph-workspace.spec.ts`。
