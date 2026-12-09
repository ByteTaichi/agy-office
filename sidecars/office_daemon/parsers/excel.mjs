import { randomUUID } from 'node:crypto';
import { existsSync, mkdirSync, readdirSync, readFileSync, rmSync } from 'node:fs';
import { basename, join } from 'node:path';
import ExcelJS from 'exceljs';
import JSZip from 'jszip';
import {
  DIRECT_XLSX_RE,
  EXCEL_EXT_RE,
  TMP_DIR,
  detectSoffice,
  ensureDataDirs,
  runLibreOfficeConvert,
} from '../utils/platform.mjs';

const MAX_ROWS = 5000;
const MAX_COLS = 150;
const DEFAULT_COL_WIDTH = 100;
const DEFAULT_ROW_HEIGHT = 26;
const MIN_COL_WIDTH = 56;
const MAX_COL_WIDTH = 420;

// Standard Office 2013+ fallback theme palette (indices 0..11)
// 0: lt1, 1: dk1, 2: lt2, 3: dk2, 4..9: accent1..accent6, 10: hlink, 11: folHlink
const DEFAULT_THEME_COLORS = [
  'FFFFFF', '000000', 'E7E6E6', '44546A',
  '4472C4', 'ED7D31', 'A5A5A5', 'FFC000',
  '5B9BD5', '70AD47', '0563C1', '954F72',
];

const THEME_SLOT_ORDER = [
  'lt1', 'dk1', 'lt2', 'dk2',
  'accent1', 'accent2', 'accent3', 'accent4',
  'accent5', 'accent6', 'hlink', 'folHlink',
];

// Legacy Excel indexed color table (0..63)
const INDEXED_COLORS = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333',
];

// Univer BorderStyleTypes int mapping
const BORDER_STYLE_MAP = {
  thin: 1,
  hair: 2,
  dotted: 3,
  dashed: 4,
  dashDot: 5,
  dashDotDot: 6,
  double: 7,
  medium: 8,
  mediumDashed: 9,
  mediumDashDot: 10,
  mediumDashDotDot: 11,
  slantDashDot: 12,
  thick: 13,
};

function rgbToHls(r, g, b) {
  const maxc = Math.max(r, g, b);
  const minc = Math.min(r, g, b);
  const l = (minc + maxc) / 2;
  if (minc === maxc) return [0, l, 0];
  const d = maxc - minc;
  const s = l <= 0.5 ? d / (maxc + minc) : d / (2 - maxc - minc);
  const rc = (maxc - r) / d;
  const gc = (maxc - g) / d;
  const bc = (maxc - b) / d;
  let h;
  if (r === maxc) h = bc - gc;
  else if (g === maxc) h = 2 + rc - bc;
  else h = 4 + gc - rc;
  h = ((h / 6) % 1 + 1) % 1;
  return [h, l, s];
}

function hlsToRgb(h, l, s) {
  if (s === 0) return [l, l, l];
  const m2 = l <= 0.5 ? l * (1 + s) : l + s - l * s;
  const m1 = 2 * l - m2;
  const v = (hue) => {
    const t = ((hue % 1) + 1) % 1;
    if (t < 1 / 6) return m1 + (m2 - m1) * 6 * t;
    if (t < 0.5) return m2;
    if (t < 2 / 3) return m1 + (m2 - m1) * (2 / 3 - t) * 6;
    return m1;
  };
  return [v(h + 1 / 3), v(h), v(h - 1 / 3)];
}

function applyTint(hexRgb, tint) {
  const t = Number(tint);
  if (!Number.isFinite(t) || t === 0) return hexRgb;
  const r = parseInt(hexRgb.slice(0, 2), 16) / 255;
  const g = parseInt(hexRgb.slice(2, 4), 16) / 255;
  const b = parseInt(hexRgb.slice(4, 6), 16) / 255;
  let [h, l, s] = rgbToHls(r, g, b);
  l = t < 0 ? l * (1 + t) : l * (1 - t) + t;
  l = Math.max(0, Math.min(1, l));
  const [nr, ng, nb] = hlsToRgb(h, l, s);
  const toHex = (x) => Math.max(0, Math.min(255, Math.round(x * 255))).toString(16).padStart(2, '0').toUpperCase();
  return `${toHex(nr)}${toHex(ng)}${toHex(nb)}`;
}

async function inspectXlsxArchive(xlsxPath) {
  const palette = [...DEFAULT_THEME_COLORS];
  let hasChartsInZip = false;
  let hasImagesInZip = false;
  try {
    const buf = readFileSync(xlsxPath);
    const zip = await JSZip.loadAsync(buf);
    const names = Object.keys(zip.files);

    hasChartsInZip = names.some((n) => /^xl\/charts\/chart\d+\.xml$/i.test(n));
    hasImagesInZip = names.some((n) => /^xl\/media\//i.test(n));

    let themeName = names.includes('xl/theme/theme1.xml')
      ? 'xl/theme/theme1.xml'
      : names.find((n) => /^xl\/theme\/theme\d+\.xml$/i.test(n));

    if (themeName) {
      const xml = await zip.file(themeName).async('string');
      const clrMatch = xml.match(/<(?:[a-zA-Z0-9_-]+:)?clrScheme\b[^>]*>([\s\S]*?)<\/(?:[a-zA-Z0-9_-]+:)?clrScheme>/i);
      if (clrMatch) {
        const inner = clrMatch[1];
        for (let idx = 0; idx < THEME_SLOT_ORDER.length; idx++) {
          const slot = THEME_SLOT_ORDER[idx];
          const slotRe = new RegExp(`<(?:[a-zA-Z0-9_-]+:)?${slot}\\b[^>]*>([\\s\\S]*?)<\\/(?:[a-zA-Z0-9_-]+:)?${slot}>`, 'i');
          const m = inner.match(slotRe);
          if (!m) continue;
          const body = m[1];
          const srgb = body.match(/srgbClr\b[^>]*\bval="([0-9A-Fa-f]{6})"/i);
          if (srgb) {
            palette[idx] = srgb[1].toUpperCase();
            continue;
          }
          const sys = body.match(/sysClr\b[^>]*\blastClr="([0-9A-Fa-f]{6})"/i) || body.match(/sysClr\b[^>]*\bval="([0-9A-Fa-f]{6})"/i);
          if (sys) {
            palette[idx] = sys[1].toUpperCase();
          }
        }
      }
    }
  } catch {
    // Fallback to standard Office theme palette
  }
  return { palette, hasChartsInZip, hasImagesInZip };
}

function resolveColor(color, themeColors) {
  if (!color || typeof color !== 'object') return null;

  if (typeof color.argb === 'string' && color.argb.trim()) {
    const raw = color.argb.trim().toUpperCase().replace(/^#/, '');
    if (raw.length === 8) {
      // 00000000 means no fill / default color;
      // 00RRGGBB (non-zero RGB) from openpyxl/WPS/Feishu represents opaque #RRGGBB.
      if (raw === '00000000') return null;
      const rgb = raw.slice(2);
      if (/^[0-9A-F]{6}$/.test(rgb)) return `#${rgb}`;
      return null;
    }
    if (raw.length === 6 && /^[0-9A-F]{6}$/.test(raw)) {
      return `#${raw}`;
    }
  }

  if (typeof color.rgb === 'string' && color.rgb.trim()) {
    const raw = color.rgb.trim().toUpperCase().replace(/^#/, '');
    if (raw.length === 8) {
      if (raw === '00000000') return null;
      const rgb = raw.slice(2);
      if (/^[0-9A-F]{6}$/.test(rgb)) return `#${rgb}`;
    } else if (raw.length === 6 && /^[0-9A-F]{6}$/.test(raw)) {
      return `#${raw}`;
    }
  }

  if (Number.isInteger(color.theme) && color.theme >= 0 && color.theme < themeColors.length) {
    const base = themeColors[color.theme];
    const tint = Number(color.tint || 0);
    return `#${applyTint(base, tint)}`;
  }

  if (Number.isInteger(color.indexed)) {
    const idx = color.indexed;
    if (idx === 64 || idx === 65) return null;
    if (idx >= 0 && idx < INDEXED_COLORS.length) {
      return `#${INDEXED_COLORS[idx]}`;
    }
  }

  return null;
}

function sanitizeNumFormat(numFmt) {
  const fmt = String(numFmt || '').trim();
  if (!fmt || fmt.toLowerCase() === 'general' || fmt === '@') return null;
  return fmt;
}

function extractUniverStyle(cell, themeColors, includeNumFmt = false) {
  const st = {};

  const fill = cell.fill;
  if (fill && typeof fill === 'object') {
    if (fill.type === 'pattern' && fill.pattern && fill.pattern !== 'none') {
      const bg = resolveColor(fill.fgColor, themeColors) || resolveColor(fill.bgColor, themeColors);
      if (bg) st.bg = { rgb: bg };
    } else if (fill.type === 'gradient' && Array.isArray(fill.stops) && fill.stops.length > 0) {
      const bg = resolveColor(fill.stops[0]?.color, themeColors);
      if (bg) st.bg = { rgb: bg };
    }
  }

  const font = cell.font;
  if (font && typeof font === 'object') {
    const fg = resolveColor(font.color, themeColors);
    if (fg) st.cl = { rgb: fg };
    if (font.bold) st.bl = 1;
    if (font.italic) st.it = 1;
    if (font.underline && font.underline !== 'none') st.ul = { s: 1 };
    if (font.strike) st.st = { s: 1 };
    if (typeof font.size === 'number' && Number.isFinite(font.size) && font.size > 0) {
      st.fs = Number.isInteger(font.size) ? font.size : Number(font.size.toFixed(1));
    }
    if (typeof font.name === 'string' && font.name.trim()) {
      st.ff = font.name.trim();
    }
  }

  const align = cell.alignment;
  if (align && typeof align === 'object') {
    const ha = align.horizontal;
    if (ha === 'left' || ha === 'justify' || ha === 'fill') st.ht = 1;
    else if (ha === 'center' || ha === 'centerContinuous' || ha === 'distributed') st.ht = 2;
    else if (ha === 'right') st.ht = 3;

    const va = align.vertical;
    if (va === 'top') st.vt = 1;
    else if (va === 'middle' || va === 'center' || va === 'distributed' || va === 'justify') st.vt = 2;
    else if (va === 'bottom') st.vt = 3;

    if (align.wrapText) st.tb = 3;
  }

  const border = cell.border;
  if (border && typeof border === 'object') {
    const bd = {};
    for (const [k, side] of [
      ['t', border.top],
      ['r', border.right],
      ['b', border.bottom],
      ['l', border.left],
    ]) {
      if (side && side.style) {
        const bstyle = BORDER_STYLE_MAP[side.style] || 1;
        const bcolor = resolveColor(side.color, themeColors) || '#D0D7DE';
        bd[k] = { s: bstyle, cl: { rgb: bcolor } };
      }
    }
    if (Object.keys(bd).length > 0) st.bd = bd;
  }

  if (includeNumFmt) {
    const pat = sanitizeNumFormat(cell.numFmt);
    if (pat) st.n = { pattern: pat };
  }

  return st;
}

function buildMultilineDoc(text, style) {
  const normalized = String(text).replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  const lines = normalized.split('\n');
  const dataStream = `${lines.join('\r')}\r\n`;

  const paragraphs = [];
  let pos = 0;
  for (let i = 0; i < lines.length; i++) {
    pos += lines[i].length;
    paragraphs.push({
      startIndex: pos,
      paragraphId: `p${i}`,
    });
    pos += 1; // advance past '\r'
  }

  const sectionBreaks = [{
    startIndex: dataStream.length - 1,
    sectionId: 's0',
  }];

  const ts = {};
  for (const k of ['ff', 'fs', 'bl', 'it', 'cl', 'ul', 'st']) {
    if (style[k] !== undefined) ts[k] = style[k];
  }

  const body = {
    dataStream,
    paragraphs,
    sectionBreaks,
  };
  if (Object.keys(ts).length > 0 && dataStream.length > 2) {
    body.textRuns = [{
      st: 0,
      ed: dataStream.length - 2,
      ts,
    }];
  }

  const documentStyle = {
    pageSize: { width: null, height: null },
    documentFlavor: 0,
    paragraphLineGapDefault: 0,
  };
  if (Object.keys(ts).length > 0) {
    documentStyle.textStyle = ts;
  }

  return {
    id: 'd',
    body,
    documentStyle,
  };
}

function formatDateValue(d) {
  const pad = (n) => String(n).padStart(2, '0');
  const y = d.getUTCFullYear();
  const m = pad(d.getUTCMonth() + 1);
  const day = pad(d.getUTCDate());
  const hh = d.getUTCHours();
  const mm = d.getUTCMinutes();
  const ss = d.getUTCSeconds();
  if (hh === 0 && mm === 0 && ss === 0) {
    return `${y}-${m}-${day}`;
  }
  if (ss === 0) {
    return `${y}-${m}-${day} ${pad(hh)}:${pad(mm)}`;
  }
  return `${y}-${m}-${day} ${pad(hh)}:${pad(mm)}:${pad(ss)}`;
}

function cleanFloat(num) {
  const cleaned = Number(num.toPrecision(12));
  if (Number.isInteger(cleaned) && Math.abs(cleaned) < 1e15) {
    return Math.trunc(cleaned);
  }
  return cleaned;
}

function extractRichTextString(rt) {
  if (!Array.isArray(rt)) return '';
  return rt.map((seg) => (seg && typeof seg.text === 'string' ? seg.text : '')).join('');
}

function extractCellRawParts(cell) {
  const raw = cell.value;
  let formula = null;
  let linkTarget = null;
  let value = null;

  if (raw !== null && raw !== undefined) {
    if (typeof raw === 'object' && !(raw instanceof Date)) {
      if ('formula' in raw || 'sharedFormula' in raw) {
        const fStr = cell.formula || raw.formula || '';
        if (typeof fStr === 'string' && fStr.trim()) {
          formula = fStr.startsWith('=') ? fStr : `=${fStr}`;
        }
        const res = raw.result;
        if (res !== undefined && res !== null) {
          if (typeof res === 'object' && 'error' in res) {
            value = String(res.error);
          } else {
            value = res;
          }
        }
      } else if (Array.isArray(raw.richText)) {
        value = extractRichTextString(raw.richText);
      } else if ('hyperlink' in raw) {
        linkTarget = String(raw.hyperlink || '');
        if (raw.text && typeof raw.text === 'object' && Array.isArray(raw.text.richText)) {
          value = extractRichTextString(raw.text.richText);
        } else if (raw.text !== undefined && raw.text !== null) {
          value = String(raw.text);
        } else {
          value = linkTarget;
        }
      } else if ('error' in raw) {
        value = String(raw.error);
      } else if ('text' in raw) {
        value = String(raw.text);
      } else {
        value = String(raw);
      }
    } else {
      value = raw;
    }
  }

  let commentText = null;
  if (cell.note) {
    if (typeof cell.note === 'string') {
      commentText = cell.note.trim() || null;
    } else if (Array.isArray(cell.note.texts)) {
      commentText = extractRichTextString(cell.note.texts).trim() || null;
    }
  }

  return { value, formula, linkTarget, commentText };
}

function buildCellValueAndType(rawV, formula) {
  const cellPart = {};
  let isNumeric = false;

  if (rawV !== null && rawV !== undefined) {
    if (typeof rawV === 'boolean') {
      cellPart.v = rawV ? 1 : 0;
      cellPart.t = 3;
    } else if (rawV instanceof Date && !Number.isNaN(rawV.getTime())) {
      cellPart.v = formatDateValue(rawV);
      cellPart.t = 1;
    } else if (typeof rawV === 'number') {
      if (!Number.isFinite(rawV)) {
        cellPart.v = String(rawV);
        cellPart.t = 1;
      } else {
        cellPart.v = Number.isInteger(rawV) ? rawV : cleanFloat(rawV);
        cellPart.t = 2;
        isNumeric = true;
      }
    } else {
      cellPart.v = String(rawV);
      cellPart.t = 1;
    }
  } else if (formula) {
    cellPart.f = formula;
  }

  return { cellPart, isNumeric };
}

function colLettersToIndex(letters) {
  let col = 0;
  const s = String(letters || '').toUpperCase();
  for (let i = 0; i < s.length; i++) {
    const code = s.charCodeAt(i);
    if (code < 65 || code > 90) return 0;
    col = col * 26 + (code - 64);
  }
  return col;
}

function parseA1RangeRef(ref) {
  const m = String(ref || '').trim().match(/^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i);
  if (!m) return null;
  const c0 = colLettersToIndex(m[1]);
  const r0 = Number(m[2]);
  const c1 = m[3] ? colLettersToIndex(m[3]) : c0;
  const r1 = m[4] ? Number(m[4]) : r0;
  if (!c0 || !r0 || !c1 || !r1) return null;
  return {
    minRow: Math.min(r0, r1),
    maxRow: Math.max(r0, r1),
    minCol: Math.min(c0, c1),
    maxCol: Math.max(c0, c1),
  };
}

function clampColPx(excelWidth) {
  return Math.round(Math.max(MIN_COL_WIDTH, Math.min(MAX_COL_WIDTH, excelWidth * 7.5 + 14)));
}

function computeColWidths(ws, colCount) {
  let defaultPx = DEFAULT_COL_WIDTH;
  const defW = ws.properties?.defaultColWidth;
  if (typeof defW === 'number' && Number.isFinite(defW) && defW > 0) {
    defaultPx = clampColPx(defW);
  }

  const columnData = {};
  const cols = Array.isArray(ws.columns) ? ws.columns : [];
  for (let i = 0; i < cols.length; i++) {
    const col = cols[i];
    if (!col) continue;
    const colNum = Number(col.number || i + 1);
    if (colNum < 1 || colNum > colCount) continue;
    const entry = {};
    if (typeof col.width === 'number' && Number.isFinite(col.width) && col.width > 0) {
      entry.w = clampColPx(col.width);
    }
    if (col.hidden) {
      entry.hd = 1;
    }
    if (Object.keys(entry).length > 0) {
      columnData[String(colNum - 1)] = entry;
    }
  }
  return { defaultPx, columnData };
}

function extractFreeze(ws) {
  const views = Array.isArray(ws.views) ? ws.views : [];
  for (const v of views) {
    if (!v || typeof v !== 'object') continue;
    if (v.state === 'frozen' || Number(v.xSplit) > 0 || Number(v.ySplit) > 0) {
      const xSplit = Math.max(0, Math.floor(Number(v.xSplit || 0)));
      const ySplit = Math.max(0, Math.floor(Number(v.ySplit || 0)));
      return {
        xSplit,
        ySplit,
        startRow: ySplit,
        startColumn: xSplit,
      };
    }
  }
  return { xSplit: 0, ySplit: 0, startRow: 0, startColumn: 0 };
}

function stableStyleKey(obj) {
  if (obj === null || typeof obj !== 'object') return JSON.stringify(obj);
  if (Array.isArray(obj)) return `[${obj.map(stableStyleKey).join(',')}]`;
  const keys = Object.keys(obj).sort();
  return `{${keys.map((k) => `${JSON.stringify(k)}:${stableStyleKey(obj[k])}`).join(',')}}`;
}

export async function parseExcelFile(filePath) {
  if (!filePath || !EXCEL_EXT_RE.test(filePath)) {
    throw new Error('不支持的表格格式（支持 .xlsx / .xlsm / .xltx / .xltm / .xls / .xlsb / .ods / .et）');
  }

  let sourceXlsx = filePath;
  let tempJobDir = null;

  try {
    if (!DIRECT_XLSX_RE.test(filePath)) {
      if (!detectSoffice()) {
        throw new Error('该文件为旧版或非 OOXML 表格格式（.xls / .xlsb / .ods / .et），需要安装 LibreOffice (soffice) 才能自动转换预览。');
      }
      ensureDataDirs();
      tempJobDir = join(TMP_DIR, `xl-${randomUUID()}`);
      mkdirSync(tempJobDir, { recursive: true });
      await runLibreOfficeConvert(filePath, tempJobDir, 'xlsx');
      const converted = readdirSync(tempJobDir).find((f) => f.toLowerCase().endsWith('.xlsx'));
      if (!converted) {
        throw new Error('LibreOffice 转换为 .xlsx 失败');
      }
      sourceXlsx = join(tempJobDir, converted);
    }

    const { palette: themeColors, hasChartsInZip, hasImagesInZip } = await inspectXlsxArchive(sourceXlsx);

    const workbook = new ExcelJS.Workbook();
    await workbook.xlsx.readFile(sourceXlsx);

    const wbName = basename(filePath);
    const stylesDict = {};
    const styleKeyToId = new Map();

    const internStyle = (st) => {
      if (!st || Object.keys(st).length === 0) return null;
      const key = stableStyleKey(st);
      const existing = styleKeyToId.get(key);
      if (existing) return existing;
      const sid = `s${styleKeyToId.size}`;
      stylesDict[sid] = st;
      styleKeyToId.set(key, sid);
      return sid;
    };

    const sheetSummaries = [];
    const sheetOrder = [];
    const sheetsMap = {};
    let anyChartsOrImages = hasChartsInZip || hasImagesInZip;

    workbook.worksheets.forEach((ws, idx) => {
      const sheetId = `sheet-${idx}`;
      const name = ws.name || `Sheet${idx + 1}`;
      const state = ws.state || 'visible';
      const hiddenFlag = state === 'visible' ? 0 : 1;

      const mergeList = [];
      const rawMerges = Array.isArray(ws.model?.merges) ? ws.model.merges : [];
      for (const ref of rawMerges) {
        const parsed = parseA1RangeRef(ref);
        if (parsed) mergeList.push(parsed);
      }

      let rawMaxRow = Math.max(ws.rowCount || 0, ws.actualRowCount || 0);
      let rawMaxCol = Math.max(ws.columnCount || 0, ws.actualColumnCount || 0);
      for (const mr of mergeList) {
        if (mr.maxRow > rawMaxRow) rawMaxRow = mr.maxRow;
        if (mr.maxCol > rawMaxCol) rawMaxCol = mr.maxCol;
      }

      const scanRows = Math.min(rawMaxRow, MAX_ROWS);
      const scanCols = Math.min(rawMaxCol, MAX_COLS);

      // Map of slave merged cells so we don't duplicate master text into slave cells
      const mergeSlaveSet = new Set();
      for (const mr of mergeList) {
        for (let r = mr.minRow; r <= Math.min(mr.maxRow, MAX_ROWS); r++) {
          for (let c = mr.minCol; c <= Math.min(mr.maxCol, MAX_COLS); c++) {
            if (r === mr.minRow && c === mr.minCol) continue;
            mergeSlaveSet.add(`${r}:${c}`);
          }
        }
      }

      const tempRows = new Array(scanRows);
      let lastNonEmptyRow = -1;
      let lastNonEmptyCol = -1;

      for (let r = 1; r <= scanRows; r++) {
        const row = ws.getRow(r);
        const rowCells = new Map();
        let rowHasData = false;

        // Walk actual cells in row (faster than scanning empty tail columns)
        const maxColInRow = Math.min(Math.max(row.cellCount || 0, scanCols), MAX_COLS);
        for (let c = 1; c <= maxColInRow; c++) {
          const cell = row.findCell ? row.findCell(c) : row.getCell(c);
          if (!cell) continue;

          const isSlave = mergeSlaveSet.has(`${r}:${c}`);
          const { value, formula, linkTarget, commentText } = isSlave
            ? { value: null, formula: null, linkTarget: null, commentText: null }
            : extractCellRawParts(cell);

          let { cellPart, isNumeric } = buildCellValueAndType(value, formula);
          const style = extractUniverStyle(cell, themeColors, isNumeric);

          // Multiline strings MUST use Univer rich-text `cell.p` with `\r` paragraph breaks
          if (
            cellPart.t === 1 &&
            typeof cellPart.v === 'string' &&
            (cellPart.v.includes('\n') || cellPart.v.includes('\r'))
          ) {
            if (style.tb === undefined) style.tb = 3;
            cellPart = { p: buildMultilineDoc(cellPart.v, style) };
          }

          const hasContent =
            value !== null && value !== undefined ||
            formula !== null ||
            linkTarget !== null ||
            commentText !== null ||
            Boolean(style.bg);
          const hasBorder = Boolean(style.bd);

          if (!hasContent && !hasBorder) continue;

          const cellObj = { ...cellPart };
          const sid = internStyle(style);
          if (sid) cellObj.s = sid;

          const custom = {};
          if (formula && !cellObj.f) custom.formula = formula;
          if (linkTarget) custom.url = linkTarget;
          if (commentText) custom.note = commentText;
          if (Object.keys(custom).length > 0) cellObj.custom = custom;

          if (Object.keys(cellObj).length > 0) {
            rowCells.set(c - 1, cellObj);
            if (hasContent) {
              rowHasData = true;
              if (c - 1 > lastNonEmptyCol) lastNonEmptyCol = c - 1;
            }
          }
        }

        tempRows[r - 1] = rowCells;
        if (rowHasData) lastNonEmptyRow = r - 1;
      }

      // Include merged ranges anchored on a non-empty cell
      for (const mr of mergeList) {
        const r0 = mr.minRow - 1;
        const c0 = mr.minCol - 1;
        const r1 = Math.min(mr.maxRow - 1, MAX_ROWS - 1);
        const c1 = Math.min(mr.maxCol - 1, MAX_COLS - 1);
        if (r0 >= 0 && r0 < tempRows.length && tempRows[r0]?.has(c0)) {
          if (r1 > lastNonEmptyRow) lastNonEmptyRow = r1;
          if (c1 > lastNonEmptyCol) lastNonEmptyCol = c1;
        }
      }

      const parsedRows = lastNonEmptyRow >= 0 ? lastNonEmptyRow + 1 : 0;
      const parsedCols = lastNonEmptyCol >= 0 ? lastNonEmptyCol + 1 : 0;

      const cellData = {};
      for (let rIdx = 0; rIdx < parsedRows; rIdx++) {
        const rc = tempRows[rIdx];
        if (!rc || rc.size === 0) continue;
        const rowDict = {};
        for (const [cIdx, obj] of rc.entries()) {
          if (cIdx < parsedCols) {
            rowDict[String(cIdx)] = obj;
          }
        }
        if (Object.keys(rowDict).length > 0) {
          cellData[String(rIdx)] = rowDict;
        }
      }

      const mergeData = [];
      for (const mr of mergeList) {
        const r0 = mr.minRow - 1;
        const c0 = mr.minCol - 1;
        if (r0 >= parsedRows || c0 >= parsedCols) continue;
        const r1 = Math.min(mr.maxRow - 1, parsedRows - 1);
        const c1 = Math.min(mr.maxCol - 1, parsedCols - 1);
        if (r1 > r0 || c1 > c0) {
          mergeData.push({
            startRow: r0,
            endRow: r1,
            startColumn: c0,
            endColumn: c1,
          });
        }
      }

      const rowCount = Math.max(parsedRows + 20, 40);
      const colCount = Math.max(parsedCols + 6, 16);

      const { defaultPx: defaultColumnWidth, columnData } = computeColWidths(ws, Math.max(parsedCols, colCount));

      let defaultRowHeight = DEFAULT_ROW_HEIGHT;
      const defRh = ws.properties?.defaultRowHeight;
      if (typeof defRh === 'number' && Number.isFinite(defRh) && defRh > 0) {
        defaultRowHeight = Math.round(Math.max(20, Math.min(60, defRh * 1.333)));
      }

      const rowData = {};
      for (let r = 1; r <= Math.min(ws.rowCount || 0, rowCount); r++) {
        const row = ws.findRow ? ws.findRow(r) : ws.getRow(r);
        if (!row) continue;
        const entry = {};
        if (row.hidden) entry.hd = 1;
        if (typeof row.height === 'number' && Number.isFinite(row.height) && row.height > 0) {
          const h = Math.round(Math.max(20, Math.min(420, row.height * 1.333)));
          entry.h = h;
          entry.ah = h;
        }
        if (Object.keys(entry).length > 0) {
          rowData[String(r - 1)] = entry;
        }
      }

      const freeze = extractFreeze(ws);
      const wsImages = typeof ws.getImages === 'function' ? ws.getImages() : [];
      const hasImages = (Array.isArray(wsImages) && wsImages.length > 0) || hasImagesInZip;
      const hasCharts = hasChartsInZip;
      if (hasImages || hasCharts) anyChartsOrImages = true;

      const truncatedRows = rawMaxRow > MAX_ROWS && parsedRows >= MAX_ROWS;
      const truncatedCols = rawMaxCol > MAX_COLS && parsedCols >= MAX_COLS;

      sheetSummaries.push({
        id: sheetId,
        index: idx,
        name,
        state,
        totalRows: truncatedRows ? rawMaxRow : parsedRows,
        totalCols: truncatedCols ? rawMaxCol : parsedCols,
        parsedRows,
        parsedCols,
        truncatedRows,
        truncatedCols,
        hasCharts,
        hasImages,
        mergeCount: mergeData.length,
      });
      sheetOrder.push(sheetId);

      sheetsMap[sheetId] = {
        id: sheetId,
        name,
        hidden: hiddenFlag,
        rowCount,
        columnCount: colCount,
        defaultColumnWidth,
        defaultRowHeight,
        freeze,
        mergeData,
        columnData,
        rowData,
        cellData,
        showGridlines: 1,
      };
    });

    if (sheetOrder.length === 0) {
      sheetOrder.push('sheet-0');
      sheetsMap['sheet-0'] = {
        id: 'sheet-0',
        name: 'Sheet1',
        hidden: 0,
        rowCount: 40,
        columnCount: 16,
        defaultColumnWidth: DEFAULT_COL_WIDTH,
        defaultRowHeight: DEFAULT_ROW_HEIGHT,
        freeze: { xSplit: 0, ySplit: 0, startRow: 0, startColumn: 0 },
        mergeData: [],
        columnData: {},
        rowData: {},
        cellData: {},
        showGridlines: 1,
      };
    }

    const univerData = {
      id: 'wb-preview',
      name: wbName,
      appVersion: '3.0.0-alpha',
      locale: 'zhCN',
      sheetOrder,
      styles: stylesDict,
      sheets: sheetsMap,
    };

    return {
      meta: {
        sheetCount: sheetSummaries.length,
        sheets: sheetSummaries,
        hasChartsOrImages: anyChartsOrImages,
      },
      univerData,
    };
  } finally {
    if (tempJobDir && existsSync(tempJobDir)) {
      try { rmSync(tempJobDir, { recursive: true, force: true }); } catch {}
    }
  }
}
