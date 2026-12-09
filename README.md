# AGY Office

> Right-sidebar live preview, auto-refresh, and **Human-AI Co-Editing (Selection-to-Chat Context)** for **Excel**, **Word**, and **PowerPoint** in Antigravity.

[简体中文](./README.zh-CN.md) | English

[![License](https://img.shields.io/badge/License-Apache--2.0-blue.svg)](./LICENSE)
[![Node](https://img.shields.io/badge/Node.js-20%2B-339933.svg)](https://nodejs.org/)
[![Platform](https://img.shields.io/badge/Platform-macOS%20%7C%20Windows%20%7C%20Linux-slate.svg)](#installation)

---

## Why AGY Office?

When editing Office documents with AI in Antigravity, you usually have to switch apps, take screenshots, and manually describe *"change row 4 column F"* or *"rewrite the second paragraph under Section 2"*.

**AGY Office** brings native **Human-AI Co-Editing** directly inside Antigravity's right sidebar:

1. **Preview natively in the right sidebar**: Excel (`.xlsx/.xlsm/.xls/.xlsb/.ods`), Word (`.docx/.doc/.odt/.rtf`), and PowerPoint (`.pptx/.ppt/.odp/.ppsx`).
2. **Select anything → Instant Chat Context**:
   - **Excel**: Drag-select cells/ranges in a real **Univer** canvas spreadsheet → a green context chip appears above the chat box (`Sheet1!A2:B4`) → tell the AI *"renumber these IDs"* without screenshots or typing coordinates.
   - **Word**: Highlight any sentence or paragraph in **docx-preview** → a blue context chip appears (`Paragraph 5 · Heading`) → tell the AI *"make this more concise"*.
   - **PowerPoint**: Check any slide(s) (`Slide 2`, `Slides 2, 4`) → an orange context chip appears with slide text & speaker notes → tell the AI *"tighten bullet 3 on this slide"*.
3. **Instant Auto-Refresh (Zero Polling)**: As soon as the AI edits and saves the file, Antigravity's `PostToolUse` hook notifies the preview to refresh in milliseconds (in-place cell patching for Excel, zero-copy direct streaming for `.docx`, and single-slide incremental rendering for `.pptx`). External edits in Excel/Word/WPS also refresh automatically while a preview tab is open.
4. **Built-in Surgical CLI Editor (`office-edit.mjs`)**: Pure Node.js one-command editing for Excel cells, Word paragraphs, and PPT slide text that preserves original formatting/styles and triggers immediate preview refresh.
5. **Zero Idle Ports & Pure Node.js Out-of-the-Box**:
   - **0 listening TCP ports, 0 watchers, 0 timers** when no Office preview is open.
   - Code-split offline viewer (`ppt.js` ~11 KB, `word.js` ~183 KB, `excel.js` loaded only for spreadsheets).
   - The local HTTP server starts lazily on demand when you open a file and shuts itself down 15 seconds after you close the last preview tab.
   - **Zero Python required** for `.xlsx`, `.docx`, and `.pptx` (outline mode). LibreOffice + Poppler are optional enhancements for pixel-perfect PPT slides, legacy `.xls/.doc/.ppt`, and Print Layout views.

---

## Feature Overview

| Format | Rendering Engine | Human-AI Co-Editing Context | Offline / Zero-Python | Optional Print / Hi-Fi Mode |
| :--- | :--- | :--- | :---: | :--- |
| **Excel** (`.xlsx`, `.xlsm`, `.xls`, `.xlsb`, `.ods`) | **Univer** Canvas (`@univerjs/presets`) + pure JS `exceljs` | A1 range (`A2:B4`), sheet name, column headers, cell values & formulas | Yes (`.xlsx`/`.xlsm`) | LibreOffice + Poppler Print View & `.xls/.ods` conversion |
| **Word** (`.docx`, `.doc`, `.odt`, `.rtf`) | **docx-preview** + pure JS `jszip` outline & paragraph index | Exact highlighted text, paragraph number(s), nearest section heading | Yes (`.docx`) | LibreOffice + Poppler Print View & `.doc/.odt` conversion |
| **PowerPoint** (`.pptx`, `.ppt`, `.odp`, `.ppsx`) | **LibreOffice + Poppler** Hi-Fi PNG slides (auto-fallback to pure JS slide cards) | Selected slide number(s), slide text blocks & speaker notes | Yes (`.pptx` outline fallback) | Pixel-perfect slide PNGs + Lightbox zoom |

---

## Architecture

```mermaid
flowchart LR
    U["User selects cells / text / slides\nin Right Sidebar Preview"] --> IFRAME["Local Viewer Iframe\n(Univer / docx-preview / PPT)"]
    IFRAME -->|"postMessage"| CLIENT["Host Client (client.js)\nRenders Color-Coded Chip\non Composer Card"]
    CLIENT -->|"CDP Binding"| DAEMON["Lazy Sidecar (main.mjs)\n0 idle ports · 0 polling"]
    DAEMON -->|"0600 per-conversation"| SEL["selections.json"]
    SEL -->|"PreInvocation Hook"| AI["Antigravity AI Agent\nEdits Exact File & Coordinates"]
    AI -->|"PostToolUse Hook\nPOST /api/refresh"| DAEMON
    DAEMON -->|"SSE changed event"| IFRAME
```

- **Strict Conversation Isolation**: Selections are scoped by `conversationId` — selecting cells in Conversation A never leaks into Conversation B.
- **One-Click Dismiss**: Click `×` on the composer chip anytime to detach the selection for the next message.

---

## Installation

### Prerequisites
- **Node.js 20+**
- **Antigravity** desktop app

### 1. Clone into Antigravity's Plugin Directory

**macOS / Linux:**
```bash
git clone https://github.com/windyrua/agy-office.git ~/.gemini/config/plugins/agy-office
cd ~/.gemini/config/plugins/agy-office
npm run setup
```

**Windows (PowerShell):**
```powershell
git clone https://github.com/windyrua/agy-office.git "$env:USERPROFILE\.gemini\config\plugins\agy-office"
cd "$env:USERPROFILE\.gemini\config\plugins\agy-office"
npm run setup
```

`npm run setup` installs dependencies and bundles the offline viewer (`Univer` + `docx-preview`) locally. Antigravity automatically discovers and loads the plugin (no restart required; you can toggle it anytime under **Customizations → Plugins → AGY Office**).

### 2. Optional: Enable Pixel-Perfect PPT Slides & Print Layout

For pixel-accurate PowerPoint slide rendering, legacy binary formats (`.xls`, `.doc`, `.ppt`), and Print Layout views, install **LibreOffice** and **Poppler**:

- **macOS (Homebrew)**:
  ```bash
  brew install --cask libreoffice
  brew install poppler
  ```
- **Windows (winget / Chocolatey)**:
  ```powershell
  winget install TheDocumentFoundation.LibreOffice
  ```
- **Ubuntu / Debian**:
  ```bash
  sudo apt install libreoffice poppler-utils
  ```

---

## Development

```bash
# Build offline viewer bundle after editing viewer/src/*
cd sidecars/office_daemon
npm run build:viewer
```

### Project Structure

```text
agy-office/
├── plugin.json                        # Antigravity plugin manifest
├── hooks.json                         # PreInvocation + PostToolUse hooks
├── rules/AGENTS.md                    # Fast-path co-editing instructions
├── assets/logo.svg                    # Plugin icon
├── scripts/
│   ├── setup.mjs                      # Cross-platform dependency install & build
│   ├── office-edit.mjs                # Fast format-preserving surgical CLI editor
│   ├── inject-selection.mjs           # PreInvocation hook (selection -> AI context)
│   └── notify-refresh.mjs             # PostToolUse hook (auto-refresh on edit)
└── sidecars/office_daemon/
    ├── sidecar.json                   # Sidecar manifest
    ├── main.mjs                       # Lazy HTTP/SSE server + CDP bridge
    ├── client.js                      # Sidebar preview mount + composer context chip
    ├── utils/platform.mjs             # Cross-platform binary & file manager helpers
    ├── parsers/
    │   ├── excel.mjs                  # Pure JS exceljs -> Univer converter
    │   ├── word.mjs                   # Pure JS jszip paragraph/heading indexer
    │   └── ppt.mjs                    # Incremental single-slide renderer + JS fallback
    └── viewer/                        # Code-split Univer + docx-preview + PPT web app
```

---

## License

Licensed under the [Apache License 2.0](./LICENSE).

Built on top of awesome open-source projects: [Univer](https://github.com/dream-num/univer) (Apache-2.0), [docx-preview](https://github.com/VolodymyrBaydalka/docxjs) (Apache-2.0), [ExcelJS](https://github.com/exceljs/exceljs) (MIT), and [JSZip](https://github.com/Stuk/jszip) (MIT).
