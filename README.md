<p align="center">
  <picture>
    <source srcset="docs/assets/readme/hero-dark.webp" media="(prefers-color-scheme: dark)">
    <img src="docs/assets/readme/hero.webp" alt="Mifolio：左侧是常驻的工作区文件树，右侧是一篇带双链、表格和流程图的 Markdown 笔记" width="100%">
  </picture>
</p>

<h1 align="center">Mifolio</h1>

<p align="center"><b>本地优先的办公套件 + 知识库工作区，AI 留在外面。</b><br>
Word、Excel、PowerPoint、PDF、Markdown 都在一个窗口里打开；<br>
你的 AI 代理（Claude Code、Codex、Cursor……）直接改文件，编辑器实时刷新。</p>

<p align="center">
  <a href="LICENSE"><img src="https://img.shields.io/github/license/drhhhao/mifolio" alt="License: Apache-2.0"></a>
  <a href="https://github.com/drhhhao/mifolio/releases/latest"><img src="https://img.shields.io/github/v/release/drhhhao/mifolio" alt="Latest release"></a>
  <img src="https://img.shields.io/badge/platform-Windows-0078D4" alt="Platform: Windows">
</p>

<p align="center">
  <a href="#下载安装"><b>下载</b></a> ·
  <a href="#接上你的-ai-代理"><b>接 AI 代理</b></a> ·
  <a href="#七个编辑器"><b>编辑器</b></a> ·
  <a href="#从源码构建"><b>构建</b></a> ·
  <a href="#与上游的关系"><b>与上游</b></a>
</p>

---

## 为什么是 Mifolio

大多数「AI 办公」软件把一个聊天框塞进编辑器。Mifolio 反过来：**编辑器只管把文件打开、编好、存对；AI 用你自己挑的代理，在外面干活。**

- **AI 改文件，窗口里立刻看到。** 七种格式统一监听磁盘。外部改写时，没改动的标签页静默刷新、停在原来的位置；有未保存修改的标签页弹出冲突条，由你选「重新加载」还是「保留我的」，绝不悄悄覆盖。
- **像 Obsidian 一样管文件夹。** 左侧常驻工作区栏：多个文件夹并列、文件树、全文搜索、书签、快速跳转，打开任何文档都在。Markdown 支持 `[[双链]]`、反向链接和关系图谱。
- **真正的 Office 文件。** 原生读写 `.docx` / `.xlsx` / `.pptx`，只重写你改过的部分，其余字节原样保留，拿回 Word / Excel / PowerPoint 照常打开。
- **Office 的手感。** 功能区、快捷键、交互都对齐 Microsoft 365，上手不用重新学。
- **轻。** 没有内置 AI、没有账号、没有云端后台。空闲标签页 5 分钟后自动休眠、最多保留 3 个活跃页，唤醒时回到原来的阅读位置。
- **全在本机。** 打开、编辑、保存、格式转换（含 PDF 转 Word/Excel/PPT、扫描件 OCR）都在本地完成；本仓库发布的安装包不带统计密钥，不上报任何数据。

## 工作方式

```mermaid
flowchart LR
    A["你的 AI 代理<br/>Claude Code · Codex · Cursor …"] -->|"mifolio 命令行 / MCP<br/>或直接写文件"| B[("工作区文件夹<br/>.md .docx .xlsx .pptx .pdf …")]
    B -->|磁盘监听| C["Mifolio"]
    C --> D["没有未保存修改<br/>静默刷新，位置不跳"]
    C --> E["有未保存修改<br/>冲突条：二选一"]
    C --> F["侧栏文件树<br/>标出刚被改过的文件"]
```

一个典型的用法：在 Mifolio 里打开你的笔记库和报告，旁边开一个终端跑 Claude Code，让它「把第三章按审稿意见改一遍」「把实验数据整理成表格」——改完的结果直接出现在你正看着的窗口里。

<table>
<tr>
<td width="50%"><img src="docs/assets/readme/docs-hot-reload.webp" alt="代理用 mifolio 命令行改了开题报告.docx，打开着的文档标题立刻变成第二稿，文件树里出现「已更新」徽记，右下角提示已自动更新"></td>
<td width="50%"><img src="docs/assets/readme/conflict.webp" alt="笔记有未保存的修改时外部又改了文件，顶部出现冲突条：保留我的编辑 / 换成最新版本，文件树标出冲突"></td>
</tr>
<tr>
<td><b>静默刷新</b> — 代理用 <code>mifolio docs apply</code> 改了正开着的 <code>.docx</code>，标题马上变成「第二稿」，文件树标出「已更新」。</td>
<td><b>冲突保护</b> — 你还有没保存的修改时，外部改动不会覆盖它，由你选「保留我的编辑」还是「换成最新版本」。</td>
</tr>
</table>

## 七个编辑器

| 应用         | 格式           | 亮点                                                                       |
| ------------ | -------------- | -------------------------------------------------------------------------- |
| **文档**     | `.docx`        | 按 Word 的版式排版分页；样式、批注、修订、公式、页眉页脚原样往返；邮件合并 |
| **表格**     | `.xlsx` `.csv` | Rust 引擎；公式、数据透视表、切片器、条件格式、图表                        |
| **演示**     | `.pptx`        | 母版与版式、智能参考线、无损裁剪、放映与录制旁白                           |
| **PDF**      | `.pdf`         | 在页面内直接改文字；本地转 Word / Excel / PowerPoint，扫描件走系统 OCR     |
| **Markdown** | `.md`          | 块编辑器，存回纯 `.md`；双链、反向链接、图谱、Mermaid、数学公式            |
| **HTML**     | `.html`        | 所见即所得 + 源码视图；本地导出 PDF 和可编辑的 Word                        |
| **白板**     | `.whiteboard`  | 流程图、架构图、思维导图；导入 Visio / draw.io / Excalidraw / Mermaid      |

老格式也能开：`.doc` `.xls` `.ppt`、OpenDocument（`.odt` `.ods` `.odp`）和韩文 `.hwp`，会在本地转成一份 Office 新格式副本再打开，原文件不动。

<table>
<tr>
<td width="50%"><img src="docs/assets/readme/docs.webp" alt="文档编辑器打开开题报告.docx，Word 风格的功能区"></td>
<td width="50%"><img src="docs/assets/readme/sheets.webp" alt="表格编辑器打开观测数据.xlsx，带公式、条件颜色和折线图"></td>
</tr>
<tr>
<td width="50%"><img src="docs/assets/readme/slides.webp" alt="演示编辑器打开组会汇报.pptx"></td>
<td width="50%"><img src="docs/assets/readme/graph.webp" alt="Markdown 关系图谱，显示整个库的笔记链接"></td>
</tr>
</table>

## 工作区栏

| 操作                                | 快捷键             |
| ----------------------------------- | ------------------ |
| 显示 / 隐藏侧栏                     | `Ctrl + \`         |
| 全文搜索（文件名 + 正文，支持中文） | `Ctrl + Shift + F` |
| 快速跳转到文件                      | `Ctrl + Shift + O` |

文件树里可以新建、重命名、拖动、复制文件，右键切换或移除工作区；书签按分组收藏常用文件。被外部 AI 改过的文件会在树里短暂高亮。

<table>
<tr>
<td width="50%"><img src="docs/assets/readme/search.webp" alt="全文搜索「绿地」，命中 Markdown、pptx、docx、xlsx 的正文，按文件分组并高亮"></td>
<td width="50%"><img src="docs/assets/readme/md-hot-reload.webp" alt="外部代理在笔记里补了一段并勾掉一项待办，笔记当场刷新，文件树标出已更新"></td>
</tr>
<tr>
<td><b>全文搜索</b> — 一次搜遍笔记、Word、PPT、Excel 的正文，本地索引。</td>
<td><b>看得见的改动</b> — 代理补写笔记，打开着的页面当场刷新。</td>
</tr>
</table>

## 接上你的 AI 代理

Mifolio 自带 `mifolio` 命令行（Windows 安装时自动加入 PATH）和一份代理技能（skill），代理用它读写真正的 Office 文件，而不是生成一段 Markdown 让你自己粘。

**方式一：装技能**（Claude Code、Codex、Cursor、Gemini CLI、GitHub Copilot、OpenCode、Windsurf）

在 **设置 → 集成** 里勾选本机找到的代理，一键写入；或者：

```bash
npx skills add drhhhao/mifolio
```

**方式二：接 MCP**（任何支持 MCP 的客户端，不需要开终端权限）

```bash
claude mcp add --transport stdio mifolio -- mifolio mcp
```

```jsonc
// Cursor、Claude Desktop 等
{ "mcpServers": { "mifolio": { "command": "mifolio", "args": ["mcp"] } } }
```

**直接用命令行**

```bash
mifolio info report.docx --json                 # 看结构：标题、段落、工作表、幻灯片
mifolio docs read report.docx --range 0-9 --json # 读内容，再用 docs apply 原地修改
mifolio convert paper.pdf --to docx              # 本地格式转换
mifolio create --type xlsx --from data.json --out data.xlsx   # "=SUM(B2:B9)" 保持为活公式
mifolio render report.docx --out shots/          # 每页渲染成 PNG，让代理自己检查
mifolio open report.docx                         # 在 Mifolio 里打开
```

修改是原子的：任何一步被拒绝，文件保持原样并返回说明。命令行本身不调用任何模型，思考交给代理，构建和检查交给 Mifolio。完整命令见 [packages/cli/README.md](packages/cli/README.md)。

截图里的示例库是虚构的研究课题，Office 文件全部由 `mifolio` 命令行生成。

## 下载安装

| 平台            | 要求              | 下载                                                               |
| --------------- | ----------------- | ------------------------------------------------------------------ |
| **Windows** x64 | Windows 10 及以上 | [最新版安装包](https://github.com/drhhhao/mifolio/releases/latest) |
| macOS / Linux   | —                 | 暂未提供安装包，可[从源码构建](#从源码构建)                        |

- 安装包**没有代码签名**，首次运行 Windows SmartScreen 会提示「未知发布者」，点「更多信息 → 仍要运行」即可；开启了「智能应用控制」的电脑可能会直接拦截。
- 应用内自动更新，更新源就是本仓库的 Releases。

## 从源码构建

需要 Node.js 和 Rust 工具链（表格的 `.xlsx` 引擎要用 `cargo`）。

```bash
npm install
npm run dev          # 开发模式启动全部编辑器和外壳
npm test             # 单元测试
npm run typecheck    # 全仓类型检查
npm run dist:win     # 打包 Windows 安装包（另有 dist:mac / dist:linux）
```

各个包的结构说明见 [CONTRIBUTING.md](CONTRIBUTING.md)。

## 与上游的关系

Mifolio 基于 [GenOffice](https://github.com/genspark-ai/genoffice)（Apache-2.0）二次开发，保留了它的文档引擎、格式保真和命令行 / MCP，主要改动：

- **去掉了全部内置 AI**：AI 侧栏、按钮、Genspark 登录、模型与媒体设置、云端项目都已移除并从打包中剔除，改为只通过命令行和 MCP 对接外部代理。
- **新增**：Obsidian 风格常驻工作区栏、七种格式的外部修改实时刷新与冲突保护、对标 Microsoft 365 的功能区和操作手感、界面缩放、低内存（标签页休眠、按需预热）。

## 许可证

[Apache License 2.0](LICENSE)，`ee/` 目录除外（见 [ee/LICENSE](ee/LICENSE)）。第三方组件及其许可见 [NOTICE](NOTICE)。

GenOffice 与 Genspark 的名称和标志属于 Mainfunc, Inc.，本项目与其无隶属关系。
