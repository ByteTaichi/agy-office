# AGY Office Co-Editing Fast Path

- **Open in Right Sidebar**: When the user asks to preview or open a local Excel/Word/PowerPoint file in the right sidebar, reply directly with a clickable `[filename](file:///absolute/path)` link (AGY Office automatically intercepts and renders it in the right File Viewer). Do not inspect plugin files, skills, or processes first.
- **One-Shot Surgical Edits**: When a `[右侧 ... 预览当前选区上下文]` system message is injected and the user asks to edit, condense, polish, rewrite, or delete the selection:
  1. Execute the injected `office-edit.mjs` command in a **single** `run_command` call (use `--replace-paras START-END --stdin` for multi-paragraph Word rewrites/condensing, `--set` for Excel, `--replace`/`--edits` for PPT).
  2. Never read `office-edit.mjs` source code, never write custom JSZip/XML inspection or editing scripts, and never run a second read-back verification command once `office-edit.mjs` returns `{"ok":true}` (it already preserves fonts, bold styling, `xml:space="preserve"`, and pushes an immediate preview refresh).
