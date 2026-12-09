# AGY Office

> Native right-sidebar live preview, instant auto-refresh, and **Human-AI Co-Editing (Selection-to-Chat Context)** for **Excel**, **Word**, and **PowerPoint** in Antigravity.

[简体中文](./README.zh-CN.md) | English

[![License](https://img.shields.io/badge/License-Apache--2.0-blue.svg)](./LICENSE)
[![Node](https://img.shields.io/badge/Node.js-20%2B-339933.svg)](https://nodejs.org/)
[![Platform](https://img.shields.io/badge/Platform-macOS%20%7C%20Windows%20%7C%20Linux-slate.svg)](#installation)

---

## What Problems Does It Solve?

Antigravity cannot preview Excel, Word, or PowerPoint files out of the box. Working with Office documents alongside AI usually hits three daily friction points:

1. **No in-app preview — constantly closing and reopening Office / WPS after every AI edit**
   - You have to switch out to local Office / WPS just to inspect a document. Worse, when Antigravity edits the file, the open Office/WPS window does not auto-reload — you have to close and reopen the file every single round.
   - **With AGY Office**: Preview Excel, Word, and PowerPoint directly inside Antigravity's right sidebar. Every time the AI saves an edit, the preview refreshes automatically with zero window switching.

2. **Desynchronized edits & version conflicts between external Office apps and Antigravity**
   - Edits made inside an external Office/WPS window are invisible to Antigravity, making it easy for both sides to overwrite each other.
   - **With AGY Office**: Excel previews (powered by Univer) support **direct inline editing, paste, clear, and undo with ~200 ms incremental auto-save back to `.xlsx`** (plus `Cmd/Ctrl+S` manual save and automatic flush on blur or tab switch), so human edits and AI edits always build on the same latest file without overwriting each other. Active file watching also syncs any external Office/WPS saves in real time.

3. **Localized edits rely on screenshots and manual coordinate descriptions**
   - Most real-world document edits are targeted: *"renumber these rows"*, *"condense these three paragraphs into one sentence"*, or *"update the title on slide 11"*. Describing locations via screenshots or typing cell/paragraph references is slow and error-prone.
   - **With AGY Office (Human-AI Co-Editing)**: Select what you want to change in the right sidebar — a color-coded context chip appears above the chat box and injects exact coordinates and text into the AI automatically:
     - **Excel**: Drag-select cells/ranges in **Univer** → green chip (`Sheet1!A2:B4` + headers, values & formulas) → just say *"renumber these IDs"*.
     - **Word**: Highlight any phrase or multi-paragraph block in **docx-preview** → blue chip (exact DOM paragraph range + section heading) → just say *"condense into one sentence"*.
     - **PowerPoint**: Check one or more slides (`Slide 11`, `Slides 2, 4`) → orange chip (slide text blocks + speaker notes) → just say *"tighten the title on this slide"*.

---

## Performance Breakthroughs

AGY Office is engineered for real-world daily speed across the entire **Select → AI Edit → Refresh** path:

| Stage | Typical Bottleneck | AGY Office Optimization | Measured Result |
| :--- | :--- | :--- | :--- |
| **Idle Footprint** | Always-on localhost ports + background polling timers | **Lazy on-demand server**: **0 TCP ports, 0 file watchers, 0 timers** when idle; starts on file open and shuts down 15s after the last preview closes | 0 idle ports / 0% idle CPU |
| **Initial Load** | Monolithic bundle loading heavy engines for every file | **Code-split offline bundles**: `ppt.js` (~11 KB), `word.js` (~184 KB), `excel.js` loaded only for spreadsheets; parallel metadata + `.docx` binary fetch | Word opens in ~120 ms |
| **Selection Mapping** | Fuzzy text search falsely matches earlier summary tables | **DOM-first 1:1 paragraph indexing**: Computes exact selected paragraph ranges via `Range.intersectsNode`, never mis-matching unrelated table cells | 25 ms exact range capture |
| **AI Editing** | AI inspects raw XML, writes custom zip scripts, and runs verification loops (5 turns, 50–60s) | **Built-in format-preserving CLI (`office-edit.mjs`) + lightweight plugin rule (`rules/AGENTS.md`)**: 1 command handles multi-paragraph Word rewrites/condensing (preserving original font/size/spacing, `**bold**`, `xml:space="preserve"`, tables & images), batch Excel updates, and multi-edit PPT updates without re-compressing untouched media | 5 AI turns → **1-shot command**; 3.8 MB illustrated `.docx` multi-paragraph rewrite in **~169 ms** |
| **Live Refresh** | Full document reconversion & jarring full-page reload | **Format-specific incremental refresh**: Direct proxy-free `POST /api/refresh` over `127.0.0.1` + SSE; in-place Excel cell diff patching (zero flicker); zero-copy `.docx` streaming preserving scroll position; single-slide XML-hash PPT incremental re-rendering + neighbor pre-warming | Word refresh **~130 ms**; Excel patch **~220 ms**; PPT single-slide edit down from 8s+ to **~1.6 s** |

---

## Feature Overview

| Format | Rendering Engine | Human-AI Co-Editing Context | Offline / Zero-Python | Optional Print / Hi-Fi Mode |
| :--- | :--- | :--- | :---: | :--- |
| **Excel** (`.xlsx`, `.xlsm`, `.xls`, `.xlsb`, `.ods`) | **Univer** Canvas (`@univerjs/presets`) + pure JS `exceljs` | A1 range (`A2:B4`), sheet name, column headers, cell values & formulas | Yes (`.xlsx`/`.xlsm`) | LibreOffice + Poppler Print View & `.xls/.ods` conversion |
| **Word** (`.docx`, `.doc`, `.odt`, `.rtf`) | **docx-preview** + pure JS `jszip` outline & paragraph index | Highlighted text, exact DOM paragraph range, nearest section heading | Yes (`.docx`) | LibreOffice + Poppler Print View & `.doc/.odt` conversion |
| **PowerPoint** (`.pptx`, `.ppt`, `.odp`, `.ppsx`) | **LibreOffice + Poppler** incremental Hi-Fi slides (auto-fallback to pure JS cards) | Selected slide number(s), slide text blocks & speaker notes | Yes (`.pptx` outline fallback) | Pixel-accurate slide JPEGs + Lightbox zoom |

---

## Architecture

```mermaid
flowchart LR
    U["User selects cells / text / slides\nin Right Sidebar Preview"] --> IFRAME["Local Offline Viewer\n(Code-split: Univer / docx-preview / PPT)"]
    IFRAME -->|"postMessage"| CLIENT["Host Client (client.js)\nColor-Coded Context Chip on Composer"]
    CLIENT -->|"CDP Binding"| DAEMON["Lazy Sidecar (main.mjs)\n0 idle ports · 0 polling"]
    DAEMON -->|"0600 per-conversation"| SEL["selections.json"]
    SEL -->|"PreInvocation Hook"| AI["Antigravity AI Agent\n1-Shot office-edit.mjs Command"]
    AI -->|"Direct POST /api/refresh\n& PostToolUse Hook"| DAEMON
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
git clone https://github.com/ByteTaichi/agy-office.git ~/.gemini/config/plugins/agy-office
cd ~/.gemini/config/plugins/agy-office
npm run setup
```

**Windows (PowerShell):**
```powershell
git clone https://github.com/ByteTaichi/agy-office.git "$env:USERPROFILE\.gemini\config\plugins\agy-office"
cd "$env:USERPROFILE\.gemini\config\plugins\agy-office"
npm run setup
```

`npm run setup` installs dependencies and builds the code-split offline viewer (`Univer` + `docx-preview`) locally with zero external CDN dependencies. Antigravity discovers and loads the plugin automatically (no restart required; toggle anytime under **Customizations → Plugins → AGY Office**).

### 2. Optional: Enable Pixel-Perfect PPT Slides & Print Layout

For pixel-accurate PowerPoint slide rendering, legacy binary formats (`.xls`, `.doc`, `.ppt`), and Print Layout views, install **LibreOffice** and **Poppler**:

- **macOS (Homebrew)**:
  ```bash
  brew install --cask libreoffice
  brew install poppler
  ```
- **Windows (winget)**:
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
# Build code-split offline viewer bundles after editing viewer/src/*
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

Built on top of open-source projects: [Univer](https://github.com/dream-num/univer) (Apache-2.0), [docx-preview](https://github.com/VolodymyrBaydalka/docxjs) (Apache-2.0), [ExcelJS](https://github.com/exceljs/exceljs) (MIT), and [JSZip](https://github.com/Stuk/jszip) (MIT).
