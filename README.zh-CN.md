# AGY Office

> 在 Antigravity 右侧面板直接预览 **Excel / Word / PowerPoint**，支持**改完自动刷新**与**人机双写（选区即对话上下文）**。

简体中文 | [English](./README.md)

[![License](https://img.shields.io/badge/License-Apache--2.0-blue.svg)](./LICENSE)
[![Node](https://img.shields.io/badge/Node.js-20%2B-339933.svg)](https://nodejs.org/)
[![Platform](https://img.shields.io/badge/Platform-macOS%20%7C%20Windows%20%7C%20Linux-slate.svg)](#安装方式)

---

## 这个插件解决什么问题？

Antigravity 默认无法直接预览 Excel、Word、PowerPoint，日常用 AI 改办公文档时，绕不开三个反复卡顿的痛点：

1. **端内不能看，改完还要反复关开本地 Office / WPS**
   - 原本看效果必须切去打开本地 Office 或 WPS；每次让 Antigravity 改完文件后，已经打开的 WPS/Office 不会自动刷新，只能关掉文档再重新打开，改一轮切一次窗口。
   - **AGY Office 的做法**：直接在 Antigravity 右侧栏原生预览三类文档。AI 一保存，右侧视图立刻自动刷新，全程不切窗口、不重开外部软件。

2. **外部改与 AI 改彼此不同步，容易版本冲突**
   - 在本地 Office / WPS 里手动改了内容，状态不会同步给 Antigravity，两边各自基于旧版本编辑很容易覆盖冲突。
   - **AGY Office 的做法**：Excel 端内（基于 Univer Canvas 引擎）支持**直接双击编辑、粘贴、清空与撤销，改完约 200 ms 自动增量写回原 `.xlsx`**（支持 `Cmd/Ctrl+S` 立即保存，失焦或切换对话自动提交落盘），与 AI 修改共用同一份最新文件、互不覆盖；同时预览打开期间自动监听文件变更，外部 Office/WPS 保存后右侧也会实时同步。

3. **高频的“局部选中让 AI 改”全靠截图和口头描述，慢还不准**
   - 改文档最常见的操作其实是改局部——重排几行编号、把这几段缩写成一句话、改某一页的标题。过去只能截屏发图，或者手打行列号、复制原文去指位置，费时且容易改错位置。
   - **AGY Office 的做法（人机双写）**：在右侧预览里直接选中目标内容，输入框顶部自动挂出对应选区胶囊，把精确坐标与原文直接交给大模型，不用截图、不用报位置：
     - **Excel**：框选任意单元格或区域 → 出现绿色胶囊（`工作表!A2:B4` + 列头与单元格值/公式）→ 直接说*“编号重排”*。
     - **Word**：鼠标划选任意句子或跨多段正文 → 出现蓝色胶囊（精确段落起止号 + 所属章节标题）→ 直接说*“压缩成一句话”*。
     - **PowerPoint**：勾选单页或多页幻灯片（如 `第 11 页`、`第 2, 4 页`）→ 出现橙色胶囊（该页正文与演讲者备注）→ 直接说*“这一页标题改成 XXX”*。

---

## 性能突破

为了让“**选中 → AI 改稿 → 刷新展示**”真正达到日常高频可用的速度，AGY Office 在前后端和 AI 工具链上做了全链路优化：

| 环节 | 传统做法的瓶颈 | AGY Office 的优化方案 | 实测表现 |
| :--- | :--- | :--- | :--- |
| **常驻开销** | 后台常驻端口 + 定时轮询磁盘 | **按需懒启停**：无预览时 **0 监听端口、0 watcher、0 定时器**；打开即启，关闭最后标签 15 秒后自动释放 | 空闲 0 CPU / 0 端口 |
| **首次打开** | 单一大包加载全部重型引擎 | **按格式独立拆包**：PPT 仅 ~11 KB、Word ~184 KB，仅打开 Excel 时才按需加载 Univer；Word 元数据与文件流并行拉取 | Word 实测 ~120 ms 打开 |
| **选区定位** | 文本模糊查找易误命中上方表格 | **DOM 级 1:1 段落映射**：直接按选区 Range 定位真实段落起止索引，彻底排除无关表格干扰 | 25 ms 精确生成选区胶囊 |
| **AI 改稿** | AI 解包读 XML → 手写脚本 → 回读验证，动辄 5 轮耗时 50–60 秒 | **内置无损改稿 CLI (`office-edit.mjs`) + 极简插件规则 (`rules/AGENTS.md`)**：1 条命令一步完成多段重写/合并（自动保留原字体、字号、段距与 `**加粗**`、内置 `xml:space="preserve"`、保护表格与图片）、Excel 批量改格、PPT 批量改字；未改动的图片媒体零重压 | AI 决策 5 轮 → **1 轮直达**；3.8 MB 带图 Word 多段重写落盘 **~169 ms** |
| **改完刷新** | 全量重转整个文件 + 页面整页白屏重绘 | **分格式增量刷新**：`office-edit.mjs` 直连本地接口零延迟推 SSE（绕开系统代理）；Excel 原地单元格 diff patch 零闪屏；Word 零拷贝直出并保持滚动位置；PPT 按 XML 哈希仅重绘改动单页 + 邻页后台预热 | Word 刷新 **~130 ms**；Excel 增量刷新 **~220 ms**；PPT 单页改绘从 8 s+ 降至 **~1.6 s** |

---

## 功能一览

| 文件类型 | 渲染引擎 | 人机双写联动内容 | 开箱即用（零 Python） | 可选增强（装 LibreOffice + Poppler） |
| :--- | :--- | :--- | :---: | :--- |
| **Excel**（`.xlsx` / `.xlsm` / `.xls` / `.xlsb` / `.ods`） | **Univer** Canvas + 纯 JS `exceljs` | A1 精确选区、工作表名、对应列头、单元格文本与公式 | ✅（`.xlsx`/`.xlsm`） | 打印版面视图、旧版 `.xls`/`.ods` 转码 |
| **Word**（`.docx` / `.doc` / `.odt` / `.rtf`） | **docx-preview** + 纯 JS `jszip` 段落索引 | 划选原文、DOM 精确起止段号、所属章节标题 | ✅（`.docx`） | 打印版面视图、旧版 `.doc`/`.odt` 转码 |
| **PPT**（`.pptx` / `.ppt` / `.odp` / `.ppsx`） | **LibreOffice + Poppler** 单页增量高清图（未安装自动降级纯 JS 卡片） | 选中页码、该页正文列表与演讲者备注 | ✅（`.pptx` 卡片降级） | 像素级高清幻灯片 + 全屏灯箱缩放 |

---

## 工作原理

```mermaid
flowchart LR
    U["用户在右侧预览框选\n单元格 / 段落 / 幻灯片"] --> IFRAME["本地离线 Viewer\n(按格式拆包：Univer / docx-preview / PPT)"]
    IFRAME -->|"postMessage"| CLIENT["宿主脚本 client.js\n输入框顶部三色选区胶囊"]
    CLIENT -->|"CDP Binding"| DAEMON["按需懒启停 Sidecar\n0 空闲端口 · 0 轮询"]
    DAEMON -->|"按 conversationId 隔离"| SEL["selections.json"]
    SEL -->|"PreInvocation 钩子"| AI["Antigravity 大模型\n1 条 office-edit 命令精准改稿"]
    AI -->|"直连 POST /api/refresh\n& PostToolUse 钩子"| DAEMON
    DAEMON -->|"SSE changed 事件"| IFRAME
```

- **严格按会话隔离**：多对话同时打开时，A 对话的选区不会串到 B 对话。
- **随时一键取消**：点输入框上方胶囊右侧的 `×`，本轮即不携带该选区；重新选择即可恢复。

---

## 安装方式

### 环境要求
- **Node.js 20+**
- **Antigravity** 桌面端

### 第一步：克隆到 Antigravity 插件目录并构建

**macOS / Linux：**
```bash
git clone https://github.com/ByteTaichi/agy-office.git ~/.gemini/config/plugins/agy-office
cd ~/.gemini/config/plugins/agy-office
npm run setup
```

**Windows (PowerShell)：**
```powershell
git clone https://github.com/ByteTaichi/agy-office.git "$env:USERPROFILE\.gemini\config\plugins\agy-office"
cd "$env:USERPROFILE\.gemini\config\plugins\agy-office"
npm run setup
```

`npm run setup` 会自动安装依赖并完成前端离线拆包构建（零外网 CDN 依赖）。完成后 Antigravity 会自动发现并加载插件（无需重启，可在 **Customizations → Plugins → AGY Office** 中随时开关）。

> 如果此前单独安装过本机旧版 `ppt-preview` 或 `excel-preview`，建议在插件页关闭旧插件，避免重复挂载。

### 第二步（可选）：开启 PPT 像素级渲染与打印视图

如需像素级还原 PPT 复杂排版/图表，或预览旧版 `.xls`/`.doc`/`.ppt`：

- **macOS**：`brew install --cask libreoffice && brew install poppler`
- **Windows**：`winget install TheDocumentFoundation.LibreOffice`
- **Ubuntu / Debian**：`sudo apt install libreoffice poppler-utils`

---

## 开源协议与致谢

本项目基于 [Apache License 2.0](./LICENSE) 开源。

感谢以下开源项目：[Univer](https://github.com/dream-num/univer)（Apache-2.0）、[docx-preview](https://github.com/VolodymyrBaydalka/docxjs)（Apache-2.0）、[ExcelJS](https://github.com/exceljs/exceljs)（MIT）、[JSZip](https://github.com/Stuk/jszip)（MIT）。
