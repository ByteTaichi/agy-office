import '@univerjs/preset-sheets-core/lib/index.css';
import './app.css';

import { createUniver, LocaleType, mergeLocales } from '@univerjs/presets';
import { UniverSheetsCorePreset } from '@univerjs/preset-sheets-core';
import UniverPresetSheetsCoreZhCN from '@univerjs/preset-sheets-core/locales/zh-CN';

import {
  FILE_PARAM,
  apiUrl,
  dom,
  escHtml,
  fmtSize,
  fmtTime,
  handleLightboxKey,
  hideOverlay,
  initCommonChrome,
  loadAndRenderPrintView,
  postSelectionToParent,
  qs,
  resetPrintCache,
  setLiveStatus,
  showOverlay,
  showToast,
  writeClipboard,
} from './shared.js';

let isDark = qs.get('theme') === 'dark';
let currentDoc = null;
let viewMode = 'primary';
let univerInstance = null;
let univerAPI = null;
let currentWorkbookId = null;
let reloadSeq = 0;
let listenersAttached = false;
let hasUserSelected = false;
let selEmitTimer = null;
let lastEmittedSelKey = '';

function colIndexToLetters(idx) {
  let n = Number(idx) + 1;
  let out = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    out = String.fromCharCode(65 + rem) + out;
    n = Math.floor((n - 1) / 26);
  }
  return out || 'A';
}

function formatA1Range(sr, sc, er, ec) {
  const s = `${colIndexToLetters(sc)}${sr + 1}`;
  return sr === er && sc === ec ? s : `${s}:${colIndexToLetters(ec)}${er + 1}`;
}

function normText(v) {
  return v === null || v === undefined ? '' : String(v).replace(/\r\n/g, '\n').replace(/\r/g, '\n');
}

function escapeTsvCell(val) {
  const s = normText(val);
  return /[\t\r\n"]/.test(s) ? `"${s.replaceAll('"', '""')}"` : s;
}

function ensureUniverCreated() {
  if (univerInstance && univerAPI) return;
  const created = createUniver({
    locale: LocaleType.ZH_CN,
    locales: { [LocaleType.ZH_CN]: mergeLocales(UniverPresetSheetsCoreZhCN) },
    darkMode: isDark,
    presets: [
      UniverSheetsCorePreset({
        container: dom.univerHost,
        header: false,
        formulaBar: true,
        footer: {
          sheetBar: true,
          statisticBar: true,
          menus: false,
          zoomSlider: true,
          addSheetButtonConfig: { show: false },
        },
      }),
    ],
  });
  univerInstance = created.univer;
  univerAPI = created.univerAPI;
}

function getActiveSheetName() {
  try { return univerAPI?.getActiveWorkbook?.()?.getActiveSheet?.()?.getSheetName?.() || ''; } catch { return ''; }
}

function extractSelectionMatrix() {
  try {
    const sheet = univerAPI?.getActiveWorkbook?.()?.getActiveSheet?.();
    if (!sheet) return { rows: 0, cols: 0, tsv: '', html: '' };
    const range = sheet.getSelection?.()?.getActiveRange?.() || sheet.getActiveRange?.();
    if (!range) return { rows: 0, cols: 0, tsv: '', html: '' };
    const matrix = typeof range.getDisplayValues === 'function' ? range.getDisplayValues() : range.getValues?.();
    if (!Array.isArray(matrix) || !matrix.length) return { rows: 0, cols: 0, tsv: '', html: '' };

    const rowCount = matrix.length;
    const colCount = Array.isArray(matrix[0]) ? matrix[0].length : 0;
    let maxR = rowCount - 1;
    let maxC = colCount - 1;
    if (rowCount > 50 || colCount > 25) {
      let lr = -1, lc = -1;
      for (let r = 0; r < rowCount; r++) {
        for (let c = 0; c < (matrix[r]?.length || 0); c++) {
          if (matrix[r][c] !== null && matrix[r][c] !== undefined && String(matrix[r][c]) !== '') {
            if (r > lr) lr = r;
            if (c > lc) lc = c;
          }
        }
      }
      if (lr >= 0 && lc >= 0) { maxR = lr; maxC = lc; }
    }

    const tsvLines = [];
    const htmlRows = [];
    for (let r = 0; r <= maxR; r++) {
      const row = matrix[r] || [];
      const tCols = [];
      const hCols = [];
      for (let c = 0; c <= maxC; c++) {
        const text = normText(row[c]);
        tCols.push(escapeTsvCell(text));
        hCols.push(`<td>${escHtml(text).replaceAll('\n', '<br>')}</td>`);
      }
      tsvLines.push(tCols.join('\t'));
      htmlRows.push(`<tr>${hCols.join('')}</tr>`);
    }
    return { rows: maxR + 1, cols: maxC + 1, tsv: tsvLines.join('\n'), html: `<table><tbody>${htmlRows.join('')}</tbody></table>` };
  } catch {
    return { rows: 0, cols: 0, tsv: '', html: '' };
  }
}

function buildSelectionContext() {
  try {
    if (!currentDoc?.filePath) return null;
    const sheet = univerAPI?.getActiveWorkbook?.()?.getActiveSheet?.();
    if (!sheet) return null;
    const sheetName = sheet.getSheetName?.() || '';
    const selection = sheet.getSelection?.();
    const activeRange = selection?.getActiveRange?.() || sheet.getActiveRange?.();
    const rawRanges = [];
    if (typeof selection?.getActiveRangeList === 'function') {
      try {
        for (const r of selection.getActiveRangeList()?.getRanges?.() || []) if (r) rawRanges.push(r);
      } catch {}
    }
    if (!rawRanges.length && activeRange) rawRanges.push(activeRange);
    if (!rawRanges.length) return null;

    const sheetMeta = (currentDoc.meta?.sheets || []).find((s) => s.name === sheetName);
    const parsedMaxR = Math.max((sheetMeta?.parsedRows || 1) - 1, 0);
    const parsedMaxC = Math.max((sheetMeta?.parsedCols || 1) - 1, 0);

    const a1Parts = [];
    const cells = [];
    const headers = {};
    const seenCols = new Set();
    let totalRows = 0;
    let totalCols = 0;
    let budget = 6000;
    let truncated = false;

    for (const rng of rawRanges) {
      const rObj = rng.getRange?.();
      if (!rObj) continue;
      let sr = Number(rObj.startRow ?? 0);
      let er = Number(rObj.endRow ?? sr);
      let sc = Number(rObj.startColumn ?? 0);
      let ec = Number(rObj.endColumn ?? sc);
      if (er < sr) [sr, er] = [er, sr];
      if (ec < sc) [sc, ec] = [ec, sc];

      if (er - sr + 1 > 30 && er > parsedMaxR) er = Math.max(sr, parsedMaxR);
      if (ec - sc + 1 > 20 && ec > parsedMaxC) ec = Math.max(sc, parsedMaxC);

      a1Parts.push(formatA1Range(sr, sc, er, ec));
      totalRows += er - sr + 1;
      totalCols = Math.max(totalCols, ec - sc + 1);

      const clamped = sheet.getRange(sr, sc, er - sr + 1, ec - sc + 1);
      const matrix = typeof clamped?.getDisplayValues === 'function' ? clamped.getDisplayValues() : clamped?.getValues?.();

      if (er > 0) {
        for (let c = sc; c <= Math.min(ec, sc + 19); c++) {
          if (seenCols.has(c)) continue;
          seenCols.add(c);
          try {
            const hv = normText(sheet.getRange(0, c, 1, 1)?.getDisplayValue?.()).trim();
            if (hv) headers[colIndexToLetters(c)] = hv.slice(0, 60);
          } catch {}
        }
      }

      const singleCell = rawRanges.length === 1 && sr === er && sc === ec;
      for (let r = sr; r <= er; r++) {
        const rowArr = Array.isArray(matrix) ? (matrix[r - sr] || []) : [];
        for (let c = sc; c <= ec; c++) {
          const val = normText(rowArr[c - sc]);
          let formula = '';
          try {
            const cd = sheet.getRange(r, c, 1, 1)?.getCellData?.();
            if (cd?.custom?.formula) formula = String(cd.custom.formula);
            else if (cd?.f) formula = String(cd.f);
          } catch {}
          if (!singleCell && !val && !formula) continue;
          if (cells.length >= 60 || budget <= 0) { truncated = true; break; }
          const clipped = val.length > budget ? `${val.slice(0, budget)}…` : val;
          if (clipped.length < val.length) truncated = true;
          budget -= clipped.length;
          const item = { ref: `${colIndexToLetters(c)}${r + 1}`, row: r + 1, col: c + 1, value: clipped };
          if (formula) item.formula = formula;
          cells.push(item);
        }
        if (truncated) break;
      }
    }

    if (!a1Parts.length) return null;
    const previewText = cells.slice(0, 3).map((c) => `${c.ref}: ${c.value.replace(/\s+/g, ' ').slice(0, 48)}`).join(' | ') || '(空单元格)';
    return {
      kind: 'excel',
      filePath: currentDoc.filePath,
      fileName: currentDoc.fileName,
      sheetName,
      a1Range: a1Parts.join(', '),
      rowCount: totalRows,
      colCount: totalCols,
      headers,
      cells,
      truncated,
      previewText,
      updatedAt: Date.now(),
    };
  } catch {
    return null;
  }
}

function emitSelection(force = false) {
  if (!hasUserSelected && !force) return;
  const sel = buildSelectionContext();
  if (!sel) return;
  const key = `${sel.filePath}|${sel.sheetName}|${sel.a1Range}|${sel.cells.map((c) => `${c.ref}:${c.value}`).join('\0')}`;
  if (!force && key === lastEmittedSelKey) return;
  lastEmittedSelKey = key;
  postSelectionToParent(sel);
}

function scheduleSelectionEmit() {
  clearTimeout(selEmitTimer);
  selEmitTimer = setTimeout(() => { selEmitTimer = null; emitSelection(false); }, 80);
}

function attachListeners() {
  if (listenersAttached || !univerAPI) return;
  listenersAttached = true;

  dom.univerHost.addEventListener('pointerdown', () => { hasUserSelected = true; }, true);
  dom.univerHost.addEventListener('pointerup', () => { if (hasUserSelected) scheduleSelectionEmit(); }, true);
  dom.univerHost.addEventListener('keydown', (e) => {
    if (['ArrowUp', 'ArrowDown', 'ArrowLeft', 'ArrowRight', 'Tab', 'Enter'].includes(e.key)) {
      hasUserSelected = true;
      scheduleSelectionEmit();
    }
  }, true);

  try {
    univerAPI.Event?.ActiveSheetChanged && univerAPI.addEvent(univerAPI.Event.ActiveSheetChanged, () => {
      updateMeta();
      if (hasUserSelected) scheduleSelectionEmit();
    });
    univerAPI.Event?.SelectionChanged && univerAPI.addEvent(univerAPI.Event.SelectionChanged, () => {
      if (hasUserSelected) scheduleSelectionEmit();
    });
  } catch {}
}

/**
 * Fast surgical in-place cell patch (~15ms, zero flicker, keeps scroll & selection!)
 * Returns true if in-place patch succeeded, false if structural change requires full rebuild.
 */
function tryPatchWorkbookInPlace(prevDoc, nextDoc) {
  try {
    if (!prevDoc?.univerData || !nextDoc?.univerData || !univerAPI || !currentWorkbookId) return false;
    const wb = univerAPI.getActiveWorkbook?.();
    if (!wb) return false;

    const prevOrder = prevDoc.univerData.sheetOrder || [];
    const nextOrder = nextDoc.univerData.sheetOrder || [];
    if (prevOrder.length !== nextOrder.length) return false;

    // Require styles palette & sheet structure (names, merges, row/col counts) to be compatible
    if (JSON.stringify(prevDoc.univerData.styles || {}) !== JSON.stringify(nextDoc.univerData.styles || {})) {
      return false;
    }

    const patches = [];
    for (let i = 0; i < nextOrder.length; i++) {
      const sid = nextOrder[i];
      const ps = prevDoc.univerData.sheets?.[prevOrder[i]];
      const ns = nextDoc.univerData.sheets?.[sid];
      if (!ps || !ns || ps.name !== ns.name) return false;
      if (JSON.stringify(ps.mergeData || []) !== JSON.stringify(ns.mergeData || [])) return false;
      if (ps.rowCount !== ns.rowCount || ps.columnCount !== ns.columnCount) return false;

      const sheet = wb.getSheetByName(ns.name);
      if (!sheet) return false;

      const allRows = new Set([...Object.keys(ps.cellData || {}), ...Object.keys(ns.cellData || {})]);
      for (const rk of allRows) {
        const pr = ps.cellData?.[rk] || {};
        const nr = ns.cellData?.[rk] || {};
        const allCols = new Set([...Object.keys(pr), ...Object.keys(nr)]);
        for (const ck of allCols) {
          const pc = pr[ck];
          const nc = nr[ck];
          if (JSON.stringify(pc || null) === JSON.stringify(nc || null)) continue;
          // Rich-text `p` cells or formula/style structural diffs fall back cleanly if too many
          if (pc?.s !== nc?.s || pc?.p || nc?.p) return false;
          patches.push({ sheet, r: Number(rk), c: Number(ck), value: nc ? (nc.v ?? null) : null });
          if (patches.length > 200) return false;
        }
      }
    }

    for (const p of patches) {
      p.sheet.getRange(p.r, p.c, 1, 1).setValue(p.value);
    }
    return true;
  } catch {
    return false;
  }
}

function renderExcelDoc(prevDoc, nextDoc, restoreSheetName = '') {
  ensureUniverCreated();
  attachListeners();

  if (prevDoc && tryPatchWorkbookInPlace(prevDoc, nextDoc)) {
    return;
  }

  if (currentWorkbookId) {
    try { univerAPI.disposeUnit(currentWorkbookId); } catch {}
    currentWorkbookId = null;
  }
  const unitId = `ao-wb-${Date.now()}-${++reloadSeq}`;
  const fWorkbook = univerAPI.createWorkbook({ ...nextDoc.univerData, id: unitId });
  currentWorkbookId = fWorkbook?.getId?.() || unitId;

  if (restoreSheetName && fWorkbook) {
    try {
      const target = fWorkbook.getSheetByName(restoreSheetName);
      if (target) fWorkbook.setActiveSheet(target);
    } catch {}
  }
}

function updateMeta() {
  if (!currentDoc) return;
  dom.badge.textContent = currentDoc.ext || 'XLSX';
  dom.name.textContent = currentDoc.fileName || 'Excel';
  dom.name.title = currentDoc.filePath || '';

  const sheets = currentDoc.meta?.sheets || [];
  const activeName = getActiveSheetName();
  const cur = sheets.find((s) => s.name === activeName) || sheets[0];
  const parts = [];
  if (cur) parts.push(`${cur.parsedRows}×${cur.parsedCols}`);
  if (sheets.length > 1) parts.push(`${sheets.length} 表`);
  if (currentDoc.size) parts.push(fmtSize(currentDoc.size));
  dom.meta.textContent = parts.join(' · ');

  dom.segPrint.style.display = '';
  dom.modePrimary.textContent = '表格';
  dom.copyBtn.style.display = '';
  if (currentDoc.meta?.hasChartsOrImages) {
    dom.hint.style.display = '';
    dom.hint.textContent = '含图表/图片';
  } else {
    dom.hint.style.display = 'none';
  }
}

function switchMode(nextMode) {
  viewMode = nextMode;
  dom.modePrimary.classList.toggle('active', viewMode === 'primary');
  dom.modePrint.classList.toggle('active', viewMode === 'print');
  dom.excelWrap.style.display = viewMode === 'primary' ? '' : 'none';
  dom.printWrap.style.display = viewMode === 'print' ? '' : 'none';
  if (viewMode === 'print') void loadAndRenderPrintView(currentDoc?.filePath, false);
}

async function loadData({ force = false, isAutoRefresh = false } = {}) {
  const prevDoc = currentDoc;
  const prevSheet = getActiveSheetName();
  if (!isAutoRefresh) showOverlay('正在解析表格…');
  try {
    const res = await fetch(apiUrl('/api/doc', { file: FILE_PARAM, kind: 'excel', force: force ? '1' : '0' })).then((r) => r.json());
    if (!res?.ok) {
      if (!isAutoRefresh) showOverlay(res?.error || '表格加载失败', true);
      else showToast(res?.error || '自动刷新失败');
      return;
    }
    currentDoc = res;
    resetPrintCache();
    switchMode(viewMode);
    renderExcelDoc(isAutoRefresh ? prevDoc : null, res, prevSheet);
    updateMeta();
    hideOverlay();
    if (viewMode === 'print') void loadAndRenderPrintView(res.filePath, true);
    if (isAutoRefresh) {
      setLiveStatus(true, `已自动更新 ${fmtTime()}`);
      if (hasUserSelected) scheduleSelectionEmit();
    }
  } catch (err) {
    if (!isAutoRefresh) showOverlay(err?.message || '加载失败', true);
  }
}

dom.modePrimary.addEventListener('click', () => switchMode('primary'));
dom.modePrint.addEventListener('click', () => switchMode('print'));
dom.copyBtn.addEventListener('click', async () => {
  const { rows, cols, tsv, html } = extractSelectionMatrix();
  if (!rows || !cols) { showToast('请先选中单元格或区域'); return; }
  const ok = await writeClipboard(tsv, html);
  showToast(ok ? `已复制 ${rows} 行 × ${cols} 列` : '复制失败');
});

document.addEventListener('keydown', (e) => {
  if (handleLightboxKey(e)) return;
  if (viewMode === 'primary' && (e.metaKey || e.ctrlKey) && e.key.toLowerCase() === 'c') {
    if (univerAPI?.getActiveWorkbook?.()?.isCellEditing?.()) return;
    const { rows, cols, tsv, html } = extractSelectionMatrix();
    if (rows && cols) {
      e.preventDefault();
      void writeClipboard(tsv, html).then((ok) => { if (ok) showToast(`已复制 ${rows} 行 × ${cols} 列`); });
    }
  }
}, true);

globalThis.__agyOfficeViewer = {
  getKind: () => 'excel',
  getDoc: () => currentDoc,
  getUniverAPI: () => univerAPI,
  getSelectionTsv: () => extractSelectionMatrix().tsv,
  getCurrentSelection: () => buildSelectionContext(),
};

initCommonChrome({
  onThemeChange: (dark) => { isDark = dark; try { univerAPI?.toggleDarkMode?.(dark); } catch {} },
  onRefresh: () => void loadData({ force: true, isAutoRefresh: false }),
  onSseChanged: () => loadData({ force: true, isAutoRefresh: true }),
});

void loadData({ force: false, isAutoRefresh: false });
