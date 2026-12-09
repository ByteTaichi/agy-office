#!/usr/bin/env node
import { existsSync, readFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = dirname(fileURLToPath(import.meta.url));
const OFFICE_EDIT_BIN = join(__dirname, 'office-edit.mjs');
const DATA_DIR = join(homedir(), '.gemini', 'antigravity', 'plugin_data', 'agy-office');
const SELECTIONS_PATH = process.env.AGY_OFFICE_SELECTIONS_PATH || join(DATA_DIR, 'selections.json');
const MAX_AGE_MS = 2 * 60 * 60 * 1000;

function output(obj) {
  process.stdout.write(JSON.stringify(obj));
  process.exit(0);
}

function readStdin() {
  try {
    return readFileSync(0, 'utf8');
  } catch {
    return '';
  }
}

function formatExcelPrompt(sel) {
  const lines = [
    '[右侧 Excel 预览当前选区上下文（人机双写联动）]',
    `- 文件路径：${sel.filePath}`,
    `- 工作表：${sel.sheetName}`,
    `- 选中区域：${sel.a1Range}（${sel.rowCount} 行 × ${sel.colCount} 列）`,
  ];
  if (sel.headers && typeof sel.headers === 'object') {
    const hdrEntries = Object.entries(sel.headers).filter(([, v]) => String(v || '').trim());
    if (hdrEntries.length) {
      lines.push(`- 对应列头：${hdrEntries.slice(0, 16).map(([c, t]) => `${c}列="${String(t).replace(/\s+/g, ' ').slice(0, 40)}"`).join('，')}`);
    }
  }
  const cells = Array.isArray(sel.cells) ? sel.cells : [];
  if (cells.length) {
    lines.push('- 选中单元格内容：');
    for (const c of cells) {
      const val = String(c.value ?? '');
      const fml = c.formula ? ` [公式: ${c.formula}]` : '';
      if (val.includes('\n')) {
        lines.push(`  - ${c.ref}${fml}:\n${val.split('\n').map((l) => `    ${l}`).join('\n')}`);
      } else {
        lines.push(`  - ${c.ref}${fml}: ${val === '' ? '(空)' : val}`);
      }
    }
    if (sel.truncated) lines.push('  - （选区较大，仅展示前段内容，完整数据请按路径读取）');
  } else {
    lines.push('- 选中单元格内容：（空单元格）');
  }
  lines.push(
    `极速一步修改命令（保留原格式并毫秒自动刷新，支持多格批量 JSON 或 --stdin）：`,
    `node "${OFFICE_EDIT_BIN}" excel "${sel.filePath}" --sheet "${sel.sheetName}" --set '[{"ref":"A2","v":"新值"}]'`,
    '执行要求：若用户要求修改/重排/清空选中单元格，直接用上述 1 条命令一步完成；不要读取 office-edit.mjs 源码、不要手写探测脚本、返回 ok:true 后无需二次回读验证。若当前消息与该文档无关请忽略。'
  );
  return lines.join('\n');
}

function formatWordPrompt(sel) {
  const startPara = Number(sel.startPara || 0);
  const endPara = Number(sel.endPara || 0);
  const isMultiPara = startPara > 0 && endPara > startPara;
  const lines = [
    '[右侧 Word 预览当前划选上下文（人机双写联动）]',
    `- 文件路径：${sel.filePath}`,
    `- 选中位置：${sel.locationLabel || '正文选区'}${startPara > 0 ? `（非空段索引 ${startPara}${endPara > startPara ? `-${endPara}` : ''}，已精确排除上方无关表格）` : ''}`,
  ];
  if (sel.heading) {
    lines.push(`- 所属章节标题：${sel.heading}`);
  }
  if (sel.selectedText) {
    lines.push(`- 用户精确划选文本：\n${String(sel.selectedText).split('\n').map((l) => `  > ${l}`).join('\n')}`);
  }
  if (!isMultiPara && sel.paragraphText && sel.paragraphText !== sel.selectedText) {
    lines.push(`- 所在完整段落：\n  ${String(sel.paragraphText).slice(0, 1200)}`);
  }

  if (isMultiPara) {
    lines.push(
      `极速一步修改命令（支持多段缩写/润色/合并/删除，自动沿用原字体/字号/段距、支持 **加粗** 语法、内置 xml:space="preserve"、保护图片并毫秒自动刷新）：`,
      `node "${OFFICE_EDIT_BIN}" word "${sel.filePath}" --replace-paras ${startPara}-${endPara} --stdin <<'EOF'\n第一段改写内容（支持 **加粗**）\n\n第二段改写内容\nEOF`
    );
  } else {
    const paraFlag = startPara > 0 ? ` --para ${startPara}` : '';
    lines.push(
      `极速一步修改命令（自动保留原字体样式、内置 xml:space="preserve" 并毫秒自动刷新）：`,
      `- 局部替换：node "${OFFICE_EDIT_BIN}" word "${sel.filePath}"${paraFlag} --replace "原文片段" --with "改后文本"`,
      startPara > 0
        ? `- 整段重写/删除（支持 **加粗**，空串即删除）：node "${OFFICE_EDIT_BIN}" word "${sel.filePath}" --replace-paras ${startPara} --with "新段落"`
        : ''
    );
  }
  lines.push(
    '执行要求：若用户要求修改/缩写/润色/扩写/删除选中内容，直接执行上述 1 条命令一步完成！严禁先读 office-edit.mjs 源码、严禁自行解包 docx 读 XML 或手写 JSZip 脚本、返回 {"ok":true} 后直接回复用户无需二次回读验证。若当前消息与该文档无关请忽略。'
  );
  return lines.filter(Boolean).join('\n');
}

function formatPptPrompt(sel) {
  const slideNums = Array.isArray(sel.slideIndices) ? sel.slideIndices : [];
  const lines = [
    '[右侧 PowerPoint 预览当前选页上下文（人机双写联动）]',
    `- 文件路径：${sel.filePath}`,
    `- 选中页面：${sel.locationLabel || (slideNums.length ? `第 ${slideNums.join(', ')} 页` : '当前页')}`,
  ];
  const slides = Array.isArray(sel.slides) ? sel.slides : [];
  if (slides.length) {
    for (const s of slides) {
      lines.push(`- 第 ${s.index} 页${s.title ? `（标题：${s.title}）` : ''}：`);
      if (Array.isArray(s.texts) && s.texts.length) {
        for (const t of s.texts.slice(0, 20)) {
          lines.push(`  - ${String(t).replace(/\n/g, ' / ')}`);
        }
      } else {
        lines.push('  - （该页未提取到纯文本，可能主要为图片或图表）');
      }
      if (s.notes) {
        lines.push(`  - 演讲者备注：${String(s.notes).replace(/\n/g, ' ')}`);
      }
    }
  }
  const firstSlideNum = slideNums[0] || 1;
  lines.push(
    `极速一步修改命令（保留原排版样式并单页增量秒刷）：`,
    `- 单处修改：node "${OFFICE_EDIT_BIN}" ppt "${sel.filePath}" --slide ${firstSlideNum} --replace "原文本" --with "新文本"`,
    `- 多处/多页批量：node "${OFFICE_EDIT_BIN}" ppt "${sel.filePath}" --slide ${firstSlideNum} --edits '[{"replace":"原1","with":"新1"},{"replace":"原2","with":"新2"}]'`,
    '执行要求：直接用上述 1 条命令一步完成；不要读 office-edit.mjs 源码、不要手写 XML 探测脚本、返回 ok:true 后无需二次回读验证。若当前消息与该文档无关请忽略。'
  );
  return lines.join('\n');
}

function main() {
  try {
    const rawIn = readStdin().trim();
    if (!rawIn) output({});
    let input;
    try { input = JSON.parse(rawIn); } catch { output({}); }

    if (Number(input?.invocationNum) !== 0) output({});
    if (!existsSync(SELECTIONS_PATH)) output({});

    let all;
    try { all = JSON.parse(readFileSync(SELECTIONS_PATH, 'utf8')); } catch { output({}); }
    if (!all || typeof all !== 'object') output({});

    const convId = String(input?.conversationId || '').trim();
    const sel = convId ? all[convId] : null;
    if (!sel || typeof sel !== 'object' || !sel.filePath) output({});

    const age = Date.now() - Number(sel.updatedAt || 0);
    if (!Number.isFinite(age) || age < 0 || age > MAX_AGE_MS) output({});
    if (!existsSync(sel.filePath)) output({});

    let msg = '';
    if (sel.kind === 'excel') msg = formatExcelPrompt(sel);
    else if (sel.kind === 'word') msg = formatWordPrompt(sel);
    else if (sel.kind === 'ppt') msg = formatPptPrompt(sel);
    else output({});

    output({
      injectSteps: [{ systemMessage: { systemMessage: msg } }],
    });
  } catch {
    output({});
  }
}

main();
