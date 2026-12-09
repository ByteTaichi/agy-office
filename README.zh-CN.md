# AGY Office

> 在 Antigravity 右侧面板直接预览 **Excel / Word / PowerPoint**，支持**改完自动刷新**与**人机双写（选区即对话上下文）**。

简体中文 | [English](./README.md)

[![License](https://img.shields.io/badge/License-Apache--2.0-blue.svg)](./LICENSE)
[![Node](https://img.shields.io/badge/Node.js-20%2B-339933.svg)](https://nodejs.org/)
[![Platform](https://img.shields.io/badge/Platform-macOS%20%7C%20Windows%20%7C%20Linux-slate.svg)](#安装方式)

---

## 为什么做 AGY Office？

在 Antigravity 里用大模型改 Excel、Word、PPT 时，最烦的往往是：切外部软件看效果、截图发给模型、费劲描述“改一下 F2:G4 那几格”或“润色第二节第二段”。

**AGY Office** 直接把**人机双写**做进了 Antigravity 右侧预览栏：

1. **三合一原生直览**：Excel（`.xlsx/.xlsm/.xls/.xlsb/.ods`）、Word（`.docx/.doc/.odt/.rtf`）、PPT（`.pptx/.ppt/.odp/.ppsx`）全支持。
2. **右侧选什么，大模型就知道什么（0 截图、0 手抄坐标）**：
   - **Excel**：在 **Univer** 成熟 Canvas 表格里框选单元格/区域 → 对话输入框顶部自动出现绿色胶囊（`工作表!A2:B4`）→ 直接说*“把选中这几行的编号重排”*即可精准落盘。
   - **Word**：在 **docx-preview** 渲染页面中鼠标划选任意句子/段落 → 出现蓝色胶囊（自动定位段落号与所属章节标题）→ 直接说*“把这段改得更精炼”*。
   - **PPT**：勾选任意一页或多页幻灯片（如 `第 2 页`、`第 2, 4 页`）→ 出现橙色胶囊（自动携带该页正文与演讲者备注）→ 直接说*“把这一页第三条缩成一句话”*。
3. **改完毫秒级自动刷新（零后台轮询）**：
   - 大模型编辑保存后，Antigravity 原生 `PostToolUse` 钩子自动通知刷新（Excel 原地单元格增量刷新、Word 零拷贝直出、PPT 仅重绘改动单页）。
   - 附带纯 Node.js 极速无损改稿 CLI（`scripts/office-edit.mjs`），一条命令修改 Excel/Word/PPT 并保留原格式，改完即刻刷新预览。
   - 仅在预览页打开期间挂载系统级 `fs.watch`，外部用 Excel/Word/WPS 保存也能自动刷新，关闭预览立即释放。
4. **按需懒启停，无预览 0 常驻端口**：
   - 没打开 Office 文件时：**0 个监听端口、0 个文件监听、0 个定时器**。
   - 前端按文件类型拆包按需加载（PPT 仅加载 ~11 KB、Word ~183 KB，打开 Excel 时才加载 Univer）。
   - 点开文件时即时拉起本地预览服务；关掉所有预览标签 15 秒后自动关闭服务并释放端口。
5. **纯 Node.js 开箱即用（零 Python 强依赖）**：
   - `.xlsx`、`.docx`、`.pptx`（大纲卡片模式）装完就能用，无需配置 Python 环境。
   - 若本机装有 LibreOffice + Poppler，自动开启 PPT 像素级高清渲染、旧版 `.xls/.doc/.ppt` 转换与 Excel/Word 打印版面视图。

---

## 功能一览

| 文件类型 | 渲染引擎 | 人机双写联动内容 | 开箱即用（零 Python） | 可选增强（装 LibreOffice + Poppler） |
| :--- | :--- | :--- | :---: | :--- |
| **Excel**（`.xlsx` / `.xlsm` / `.xls` / `.xlsb` / `.ods`） | **Univer** Canvas + 纯 JS `exceljs` | A1 精确选区、工作表名、对应列头、单元格文本与公式 | ✅（`.xlsx`/`.xlsm`） | 打印版面视图、旧版 `.xls`/`.ods` 转码 |
| **Word**（`.docx` / `.doc` / `.odt` / `.rtf`） | **docx-preview** + 纯 JS `jszip` 段落索引 | 划选原文、所在段落号、所属章节标题与完整段落 | ✅（`.docx`） | 打印版面视图、旧版 `.doc`/`.odt` 转码 |
| **PPT**（`.pptx` / `.ppt` / `.odp` / `.ppsx`） | **LibreOffice + Poppler** 高清页（未安装自动降级纯 JS 卡片） | 选中页码、该页正文列表与演讲者备注 | ✅（`.pptx` 卡片降级） | 像素级高清幻灯片 + 全屏灯箱缩放 |

---

## 工作原理

```mermaid
flowchart LR
    U["用户在右侧预览框选\n单元格 / 段落 / 幻灯片"] --> IFRAME["本地离线 Viewer\n(Univer / docx-preview / PPT)"]
    IFRAME -->|"postMessage"| CLIENT["宿主脚本 client.js\n在输入框顶部展示三色选区胶囊"]
    CLIENT -->|"CDP Binding"| DAEMON["按需懒启停 Sidecar\n无预览 0 端口 · 0 轮询"]
    DAEMON -->|"按 conversationId 隔离"| SEL["selections.json"]
    SEL -->|"PreInvocation 钩子"| AI["Antigravity 大模型\n按精确坐标直接编辑文件"]
    AI -->|"PostToolUse 钩子\nPOST /api/refresh"| DAEMON
    DAEMON -->|"SSE changed 事件"| IFRAME
```

- **严格按会话隔离**：多窗口/多对话同时打开时，A 对话的选区绝不会串到 B 对话。
- **随时一键取消**：点输入框上方胶囊右侧的 `×`，本轮即不携带该选区；重新框选即恢复联动。

---

## 安装方式

### 环境要求
- **Node.js 20+**
- **Antigravity** 桌面端

### 第一步：克隆到 Antigravity 插件目录并构建

**macOS / Linux：**
```bash
git clone https://github.com/windyrua/agy-office.git ~/.gemini/config/plugins/agy-office
cd ~/.gemini/config/plugins/agy-office
npm run setup
```

**Windows (PowerShell)：**
```powershell
git clone https://github.com/windyrua/agy-office.git "$env:USERPROFILE\.gemini\config\plugins\agy-office"
cd "$env:USERPROFILE\.gemini\config\plugins\agy-office"
npm run setup
```

`npm run setup` 会自动安装依赖并完成前端离线打包（零外网 CDN 依赖）。完成后 Antigravity 会自动发现并加载该插件（无需重启，可在 **Customizations → Plugins → AGY Office** 中随时开关）。

> 如果此前单独安装过本机旧版 `ppt-preview` 或 `excel-preview`，建议在插件页关闭旧插件，避免重复挂载。

### 第二步（可选）：开启 PPT 像素级渲染与打印视图

如需像素级还原 PPT 复杂排版/图表，或预览旧版 `.xls`/`.doc`/`.ppt`：

- **macOS**：`brew install --cask libreoffice && brew install poppler`
- **Windows**：`winget install TheDocumentFoundation.LibreOffice`
- **Ubuntu / Debian**：`sudo apt install libreoffice poppler-utils`

---

## 开源协议与致谢

本项目基于 [Apache License 2.0](./LICENSE) 开源。

感谢以下优秀开源项目：[Univer](https://github.com/dream-num/univer)（Apache-2.0）、[docx-preview](https://github.com/VolodymyrBaydalka/docxjs)（Apache-2.0）、[ExcelJS](https://github.com/exceljs/exceljs)（MIT）、[JSZip](https://github.com/Stuk/jszip)（MIT）。
