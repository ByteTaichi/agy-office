import { createHash, randomBytes, randomUUID } from 'node:crypto';
import {
  chmodSync,
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  renameSync,
  rmSync,
  statSync,
  watch,
  writeFileSync,
} from 'node:fs';
import { writeFile } from 'node:fs/promises';
import { createServer } from 'node:http';
import { homedir } from 'node:os';
import { basename, dirname, extname, join, resolve } from 'node:path';
import { fileURLToPath } from 'node:url';

import {
  CACHE_DIR,
  DATA_DIR,
  OFFICE_EXT_RE,
  RUNTIME_PATH,
  SELECTIONS_PATH,
  TMP_DIR,
  detectDocumentKind,
  detectPdftoppm,
  detectSoffice,
  ensureDataDirs,
  ensureFontsConf,
  openExternal,
  resolveLocalFilePath,
  revealInFileManager,
  runLibreOfficeConvert,
  runPdftoppm,
} from './utils/platform.mjs';
import { parseExcelFile } from './parsers/excel.mjs';
import { parseWordFile } from './parsers/word.mjs';
import { ensureSlideImageBuffer, listSlidePngs, parsePptFile } from './parsers/ppt.mjs';

const __dirname = dirname(fileURLToPath(import.meta.url));
const clientPath = join(__dirname, 'client.js');
const viewerHtmlPath = join(__dirname, 'viewer', 'index.html');
const viewerDistDir = join(__dirname, 'viewer', 'dist');

const BINDING_NAME = '__agyOfficeHost';
const HUB_TITLE_RE = /(?:(?:^| - |\(\d+\) )Antigravity(?:\s*(?:\([^)]+\)|\[[^\]]+\]))?|(?:\s|^)(?:\((?:SSH|WSL):\s*[^)]+\)|\[(?:SSH|WSL):\s*[^\]]+\]))$/;
const HUB_PATH_RE = /^\/(?:c\/[a-zA-Z0-9][a-zA-Z0-9_-]{0,127}|powertools|customizations|automations)(?:\/|$)/;

const CACHE_SCHEMA_VERSION = 2;
const MAX_CACHE_ENTRIES = 30;
const MAX_HASH_BYTES = 2 * 1024 * 1024;
const MAX_MEM_DOC_CACHE = 12;

const assetCache = new Map(); // safeName -> { mtimeMs, data, etag, contentType }
const memDocCache = new Map(); // cacheKey -> { kind, mtimeMs, size, result }

function getCachedAsset(safeName) {
  const assetPath = join(viewerDistDir, safeName);
  if (!existsSync(assetPath)) return null;
  const st = statSync(assetPath);
  const cached = assetCache.get(safeName);
  if (cached && cached.mtimeMs === st.mtimeMs && cached.size === st.size) {
    return cached;
  }
  const data = readFileSync(assetPath);
  const etag = `"${createHash('sha1').update(data).digest('hex').slice(0, 16)}"`;
  const ext = extname(safeName).toLowerCase();
  const entry = {
    mtimeMs: st.mtimeMs,
    size: st.size,
    data,
    etag,
    contentType: MIME_TYPES[ext] || 'application/octet-stream',
  };
  assetCache.set(safeName, entry);
  return entry;
}

function getAssetVersionToken(entryName) {
  const jsAsset = getCachedAsset(`${entryName}.js`);
  return jsAsset ? jsAsset.etag.replaceAll('"', '') : 'dev';
}

function setMemDocCache(cacheKey, entry) {
  memDocCache.delete(cacheKey);
  memDocCache.set(cacheKey, entry);
  while (memDocCache.size > MAX_MEM_DOC_CACHE) {
    const oldest = memDocCache.keys().next().value;
    memDocCache.delete(oldest);
  }
}

const MIME_TYPES = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'application/javascript; charset=utf-8',
  '.mjs': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.json': 'application/json; charset=utf-8',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.ttf': 'font/ttf',
};

ensureDataDirs();
ensureFontsConf();

function getIdleShutdownMs() {
  const raw = Number(process.env.AGY_OFFICE_IDLE_SHUTDOWN_MS);
  return Number.isFinite(raw) && raw >= 0 ? raw : 15000;
}

function getRuntimePath() {
  return process.env.AGY_OFFICE_RUNTIME_PATH || RUNTIME_PATH;
}

function getSelectionsPath() {
  return process.env.AGY_OFFICE_SELECTIONS_PATH || SELECTIONS_PATH;
}

function resolvePortFile() {
  if (process.env.ANTIGRAVITY_CDP_PORT_FILE) return process.env.ANTIGRAVITY_CDP_PORT_FILE;
  if (process.env.AGY_BROWSER_ACTIVE_PORT_FILE) return process.env.AGY_BROWSER_ACTIVE_PORT_FILE;
  const home = homedir();
  const base = process.env.ANTIGRAVITY_USER_DATA_DIR || (
    process.platform === 'win32'
      ? join(process.env.APPDATA || join(home, 'AppData', 'Roaming'), 'Antigravity')
      : process.platform === 'darwin'
        ? join(home, 'Library', 'Application Support', 'Antigravity')
        : join(process.env.XDG_CONFIG_HOME || join(home, '.config'), 'Antigravity')
  );
  return join(base, 'DevToolsActivePort');
}

function readDebugPort() {
  try {
    const file = resolvePortFile();
    if (!existsSync(file)) return null;
    const line = readFileSync(file, 'utf8').split(/\r?\n/)[0]?.trim();
    const port = Number(line);
    return Number.isInteger(port) && port > 0 && port < 65536 ? port : null;
  } catch {
    return null;
  }
}

function isHubTarget(target) {
  if (!target || target.type !== 'page' || !target.webSocketDebuggerUrl) return false;
  try {
    const url = new URL(target.url);
    if (url.protocol !== 'https:') return false;
    if (!['127.0.0.1', 'localhost', '[::1]'].includes(url.hostname)) return false;
    return HUB_TITLE_RE.test(target.title || '') || HUB_PATH_RE.test(url.pathname);
  } catch {
    return false;
  }
}

function pruneCache() {
  try {
    const entries = readdirSync(CACHE_DIR, { withFileTypes: true })
      .filter((e) => e.isDirectory())
      .map((e) => {
        const dir = join(CACHE_DIR, e.name);
        let mtime = 0;
        try { mtime = statSync(join(dir, 'meta.json')).mtimeMs; } catch {
          try { mtime = statSync(dir).mtimeMs; } catch {}
        }
        return { dir, mtime };
      })
      .sort((a, b) => b.mtime - a.mtime);
    for (let i = MAX_CACHE_ENTRIES; i < entries.length; i++) {
      try { rmSync(entries[i].dir, { recursive: true, force: true }); } catch {}
    }
  } catch {}
}

function readFileSignature(filePath, prevSig = null) {
  try {
    if (!existsSync(filePath)) return null;
    const st = statSync(filePath);
    if (!st.isFile()) return null;
    // Fast path: if mtimeMs or size already differs from prevSig, skip expensive full-file SHA-1!
    if (prevSig && (st.mtimeMs !== prevSig.mtimeMs || st.size !== prevSig.size)) {
      return { mtimeMs: st.mtimeMs, ctimeMs: st.ctimeMs, size: st.size, hash: '' };
    }
    let hash = '';
    if (st.size <= MAX_HASH_BYTES) {
      try {
        hash = createHash('sha1').update(readFileSync(filePath)).digest('hex');
      } catch {}
    }
    return { mtimeMs: st.mtimeMs, ctimeMs: st.ctimeMs, size: st.size, hash };
  } catch {
    return null;
  }
}

function signatureChanged(prev, next) {
  if (!next) return false;
  if (!prev) return true;
  if (prev.mtimeMs !== next.mtimeMs || prev.size !== next.size) return true;
  if (prev.hash && next.hash) return prev.hash !== next.hash;
  return prev.ctimeMs !== next.ctimeMs;
}

function listPrintPngs(dir) {
  if (!existsSync(dir)) return [];
  return readdirSync(dir)
    .filter((f) => /^page-\d+\.png$/i.test(f))
    .sort((a, b) => Number(a.match(/(\d+)/)?.[1] || 0) - Number(b.match(/(\d+)/)?.[1] || 0));
}

function readCachedPngBuffer(subDirName, listFn, cacheKey, index) {
  if (!/^[a-f0-9]{16,64}$/.test(cacheKey)) throw new Error('Invalid cacheKey');
  const dir = join(CACHE_DIR, cacheKey, subDirName);
  const files = listFn(dir);
  const name = files[index];
  if (!name) throw new Error(`Page ${index + 1} not found`);
  return readFileSync(join(dir, name));
}

// ---------- Unified Document Loaders & Print Renderer ----------

const inFlightDoc = new Map();
const inFlightPrint = new Map();

export async function loadDocument(rawUri, { kind: requestedKind = '', force = false, focusSlide = 1 } = {}) {
  const filePath = resolveLocalFilePath(rawUri);
  const kind = requestedKind || detectDocumentKind(filePath);
  if (!filePath || !kind || !OFFICE_EXT_RE.test(filePath)) {
    return {
      ok: false,
      error: '不支持的文件格式（支持 Excel / Word / PowerPoint）',
    };
  }
  if (!existsSync(filePath)) {
    return { ok: false, error: `文件不存在：${filePath}` };
  }
  const st = statSync(filePath);
  if (!st.isFile()) {
    return { ok: false, error: '目标路径不是文件' };
  }

  const cacheKey = createHash('sha256').update(filePath).digest('hex').slice(0, 24);
  const entryDir = join(CACHE_DIR, cacheKey);
  const metaPath = join(entryDir, 'meta.json');
  const payloadPath = join(entryDir, 'payload.json');
  const fileName = basename(filePath);
  const ext = extname(filePath).toLowerCase().slice(1).toUpperCase();

  // 0. Instant in-memory LRU hit (0ms disk I/O!)
  if (!force) {
    const mem = memDocCache.get(cacheKey);
    if (mem && mem.kind === kind && mem.mtimeMs === st.mtimeMs && mem.size === st.size) {
      return { ...mem.result, cached: true };
    }
  }

  // 1. Check disk cache
  if (!force && existsSync(metaPath) && existsSync(payloadPath)) {
    try {
      const meta = JSON.parse(readFileSync(metaPath, 'utf8'));
      const cacheValid = (
        meta.schemaVersion === CACHE_SCHEMA_VERSION &&
        meta.kind === kind &&
        meta.mtimeMs === st.mtimeMs &&
        meta.size === st.size
      );
      if (cacheValid) {
        if (kind === 'ppt' && meta.renderMode === 'image' && !existsSync(join(entryDir, 'slides', 'slides-meta.json'))) {
          // cache missing slides metadata
        } else {
          const payload = JSON.parse(readFileSync(payloadPath, 'utf8'));
          const result = {
            ...payload,
            ok: true,
            cached: true,
            kind,
            cacheKey,
            filePath,
            fileName,
            ext,
            size: st.size,
            mtimeMs: st.mtimeMs,
          };
          setMemDocCache(cacheKey, { kind, mtimeMs: st.mtimeMs, size: st.size, result });
          return result;
        }
      }
    } catch {}
  }

  const flightKey = `${kind}:${cacheKey}:${st.mtimeMs}:${st.size}`;
  if (!force && inFlightDoc.has(flightKey)) {
    return inFlightDoc.get(flightKey);
  }

  const jobPromise = (async () => {
    try {
      let payload;

      if (kind === 'excel') {
        const parsed = await parseExcelFile(filePath);
        payload = {
          meta: parsed.meta,
          univerData: parsed.univerData,
          hasLibreOffice: Boolean(detectSoffice() && detectPdftoppm()),
        };
      } else if (kind === 'word') {
        const parsed = await parseWordFile(filePath, entryDir, { size: st.size, mtimeMs: st.mtimeMs });
        payload = {
          paragraphCount: parsed.paragraphCount,
          tableCount: parsed.tableCount,
          wordCount: parsed.wordCount,
          headings: parsed.headings,
          paragraphs: parsed.paragraphs,
          hasLibreOffice: Boolean(detectSoffice() && detectPdftoppm()),
        };
      } else if (kind === 'ppt') {
        const parsed = await parsePptFile(filePath, entryDir, { size: st.size, mtimeMs: st.mtimeMs }, { force, focusSlide });
        payload = {
          renderMode: parsed.renderMode,
          slideCount: parsed.slideCount,
          slides: parsed.slides,
          hasLibreOffice: parsed.hasLibreOffice,
          hasPdftoppm: parsed.hasPdftoppm,
        };
      } else {
        throw new Error(`Unsupported kind: ${kind}`);
      }

      const result = {
        ...payload,
        ok: true,
        cached: false,
        kind,
        cacheKey,
        filePath,
        fileName,
        ext,
        size: st.size,
        mtimeMs: st.mtimeMs,
      };
      setMemDocCache(cacheKey, { kind, mtimeMs: st.mtimeMs, size: st.size, result });

      // Persist cache asynchronously in background so HTTP response returns immediately!
      void (async () => {
        try {
          mkdirSync(entryDir, { recursive: true });
          await writeFile(payloadPath, JSON.stringify(payload), 'utf8');
          await writeFile(
            metaPath,
            JSON.stringify({
              schemaVersion: CACHE_SCHEMA_VERSION,
              kind,
              filePath,
              fileName,
              ext,
              mtimeMs: st.mtimeMs,
              size: st.size,
              renderMode: payload.renderMode || null,
              parsedAt: Date.now(),
            }),
            'utf8'
          );
          pruneCache();
        } catch {}
      })();

      return result;
    } catch (err) {
      return {
        ok: false,
        kind,
        filePath,
        fileName,
        ext,
        error: err?.message || '文档解析失败',
      };
    }
  })();

  inFlightDoc.set(flightKey, jobPromise);
  try {
    return await jobPromise;
  } finally {
    inFlightDoc.delete(flightKey);
  }
}

export async function renderPrintPages(rawUri, { force = false } = {}) {
  const filePath = resolveLocalFilePath(rawUri);
  if (!filePath || !OFFICE_EXT_RE.test(filePath)) {
    return { ok: false, error: '不支持的文档格式' };
  }
  if (!existsSync(filePath)) {
    return { ok: false, error: `文件不存在：${filePath}` };
  }
  if (!detectSoffice() || !detectPdftoppm()) {
    return { ok: false, error: '打印版面视图需要本机安装 LibreOffice (soffice) 与 Poppler (pdftoppm)。' };
  }
  const st = statSync(filePath);
  if (!st.isFile()) return { ok: false, error: '目标路径不是文件' };

  const cacheKey = createHash('sha256').update(filePath).digest('hex').slice(0, 24);
  const entryDir = join(CACHE_DIR, cacheKey);
  const printDir = join(entryDir, 'print');
  const printMetaPath = join(printDir, 'print-meta.json');
  const fileName = basename(filePath);
  const ext = extname(filePath).toLowerCase().slice(1).toUpperCase();

  if (!force && existsSync(printMetaPath)) {
    try {
      const pmeta = JSON.parse(readFileSync(printMetaPath, 'utf8'));
      const pngs = listPrintPngs(printDir);
      if (
        pmeta.schemaVersion === CACHE_SCHEMA_VERSION &&
        pmeta.mtimeMs === st.mtimeMs &&
        pmeta.size === st.size &&
        pngs.length > 0 &&
        pngs.length === pmeta.pageCount
      ) {
        return { ok: true, cached: true, cacheKey, filePath, fileName, ext, size: st.size, mtimeMs: st.mtimeMs, pageCount: pngs.length };
      }
    } catch {}
  }

  const flightKey = `print:${cacheKey}:${st.mtimeMs}:${st.size}`;
  if (!force && inFlightPrint.has(flightKey)) return inFlightPrint.get(flightKey);

  const jobPromise = (async () => {
    const jobDir = join(TMP_DIR, `print-${randomUUID()}`);
    mkdirSync(jobDir, { recursive: true });
    try {
      await runLibreOfficeConvert(filePath, jobDir, 'pdf');
      const pdfFile = readdirSync(jobDir).find((f) => f.toLowerCase().endsWith('.pdf'));
      if (!pdfFile) throw new Error('LibreOffice 未生成 PDF');
      const outPrefix = join(jobDir, 'page');
      await runPdftoppm(join(jobDir, pdfFile), outPrefix, { dpi: 160 });

      const generated = listPrintPngs(jobDir);
      if (!generated.length) throw new Error('未生成打印页面');

      mkdirSync(entryDir, { recursive: true });
      rmSync(printDir, { recursive: true, force: true });
      mkdirSync(printDir, { recursive: true });
      for (let i = 0; i < generated.length; i++) {
        const padded = `page-${String(i + 1).padStart(3, '0')}.png`;
        writeFileSync(join(printDir, padded), readFileSync(join(jobDir, generated[i])));
      }

      writeFileSync(
        printMetaPath,
        JSON.stringify({ schemaVersion: CACHE_SCHEMA_VERSION, filePath, mtimeMs: st.mtimeMs, size: st.size, pageCount: generated.length, renderedAt: Date.now() }, null, 2),
        'utf8'
      );
      pruneCache();
      return { ok: true, cached: false, cacheKey, filePath, fileName, ext, size: st.size, mtimeMs: st.mtimeMs, pageCount: generated.length };
    } catch (err) {
      return { ok: false, filePath, fileName, ext, error: err?.message || '打印渲染失败' };
    } finally {
      try { rmSync(jobDir, { recursive: true, force: true }); } catch {}
    }
  })();

  inFlightPrint.set(flightKey, jobPromise);
  try {
    return await jobPromise;
  } finally {
    inFlightPrint.delete(flightKey);
  }
}

// ---------- Active-Tab-Only fs.watch + SSE Hub (Zero Polling) ----------

class FileWatchHub {
  constructor({ onSubsChange = null, onFileChanged = null } = {}) {
    this.dirEntries = new Map();
    this.allSubs = new Set();
    this.onSubsChange = onSubsChange;
    this.onFileChanged = onFileChanged;
  }

  getWatcherCount() {
    let count = 0;
    for (const entry of this.dirEntries.values()) {
      if (entry.watcher) count += 1;
    }
    return count;
  }

  getSubCount() {
    return this.allSubs.size;
  }

  subscribe(filePath, res) {
    const absPath = resolve(filePath);
    const dir = dirname(absPath);
    const targetName = basename(absPath);

    const sub = {
      filePath: absPath,
      dir,
      targetName,
      res,
      lastSig: readFileSignature(absPath),
      debounceTimer: null,
      retryTimer: null,
      heartbeatTimer: null,
      closed: false,
      sendEvent: null,
      trigger: null,
    };

    const sendEvent = (eventName, dataObj) => {
      if (sub.closed || res.writableEnded || res.destroyed) return;
      try {
        res.write(`event: ${eventName}\ndata: ${JSON.stringify(dataObj)}\n\n`);
      } catch {
        this.unsubscribe(sub);
      }
    };
    sub.sendEvent = sendEvent;

    const checkAndNotify = (attempt = 0) => {
      if (sub.closed) return;
      const sig = readFileSignature(absPath, sub.lastSig);
      if (!sig) {
        if (attempt < 5) {
          clearTimeout(sub.retryTimer);
          sub.retryTimer = setTimeout(() => checkAndNotify(attempt + 1), 120);
        }
        return;
      }
      if (signatureChanged(sub.lastSig, sig)) {
        sub.lastSig = sig;
        this.onFileChanged?.(absPath, sig);
        sendEvent('changed', { mtimeMs: sig.mtimeMs, size: sig.size, ts: Date.now() });
      }
    };

    sub.trigger = () => {
      if (sub.closed) return;
      clearTimeout(sub.debounceTimer);
      clearTimeout(sub.retryTimer);
      sub.debounceTimer = setTimeout(() => {
        sub.debounceTimer = null;
        checkAndNotify(0);
      }, 40);
    };

    let dirEntry = this.dirEntries.get(dir);
    if (!dirEntry) {
      dirEntry = { watcher: null, subs: new Set() };
      this.dirEntries.set(dir, dirEntry);
      try {
        if (existsSync(dir)) {
          const w = watch(dir, { persistent: false }, (_eventType, filename) => {
            const fname = filename ? String(filename) : '';
            for (const s of dirEntry.subs) {
              if (!fname || fname === s.targetName || _eventType === 'rename') {
                s.trigger();
              }
            }
          });
          w.on('error', () => {
            try { w.close(); } catch {}
            dirEntry.watcher = null;
          });
          dirEntry.watcher = w;
        }
      } catch {
        dirEntry.watcher = null;
      }
    }
    dirEntry.subs.add(sub);
    this.allSubs.add(sub);
    this.onSubsChange?.('subscribe', absPath, sub.lastSig);

    sub.heartbeatTimer = setInterval(() => {
      if (sub.closed || res.writableEnded || res.destroyed) {
        this.unsubscribe(sub);
        return;
      }
      try {
        res.write(': ping\n\n');
      } catch {
        this.unsubscribe(sub);
      }
    }, 20000);

    sendEvent('ready', { mtimeMs: sub.lastSig?.mtimeMs || 0, size: sub.lastSig?.size || 0, ts: Date.now() });

    res.on('close', () => this.unsubscribe(sub));
    res.on('error', () => this.unsubscribe(sub));
    return sub;
  }

  refreshFiles(targetFiles = null, { force = false } = {}) {
    const filterSet = Array.isArray(targetFiles) && targetFiles.length > 0
      ? new Set(targetFiles.map((f) => resolve(f)))
      : null;
    const checkedFiles = new Set();
    const refreshedFiles = new Set();

    for (const sub of [...this.allSubs]) {
      if (sub.closed) continue;
      if (filterSet && !filterSet.has(sub.filePath)) continue;
      checkedFiles.add(sub.filePath);

      const sig = readFileSignature(sub.filePath, sub.lastSig);
      if (force || (sig && signatureChanged(sub.lastSig, sig))) {
        if (sig) {
          sub.lastSig = sig;
          this.onFileChanged?.(sub.filePath, sig);
        }
        sub.sendEvent?.('changed', { mtimeMs: sig?.mtimeMs || 0, size: sig?.size || 0, ts: Date.now() });
        refreshedFiles.add(sub.filePath);
      }
    }
    return { ok: true, refreshed: [...refreshedFiles], checked: checkedFiles.size };
  }

  markSelfSaved(filePath, sig) {
    const absPath = resolve(filePath);
    if (!sig) return;
    for (const sub of [...this.allSubs]) {
      if (sub.closed || sub.filePath !== absPath) continue;
      clearTimeout(sub.debounceTimer);
      clearTimeout(sub.retryTimer);
      sub.debounceTimer = null;
      sub.retryTimer = null;
      sub.lastSig = sig;
    }
    this.onFileChanged?.(absPath, sig);
  }

  unsubscribe(sub) {
    if (!sub || sub.closed) return;
    sub.closed = true;
    clearTimeout(sub.debounceTimer);
    clearTimeout(sub.retryTimer);
    clearInterval(sub.heartbeatTimer);
    this.allSubs.delete(sub);

    const dirEntry = this.dirEntries.get(sub.dir);
    if (dirEntry) {
      dirEntry.subs.delete(sub);
      if (dirEntry.subs.size === 0) {
        try { dirEntry.watcher?.close(); } catch {}
        this.dirEntries.delete(sub.dir);
      }
    }
    try {
      if (!sub.res.writableEnded && !sub.res.destroyed) sub.res.end();
    } catch {}
    this.onSubsChange?.('unsubscribe', sub.filePath, null);
  }

  closeWatchers() {
    for (const [, entry] of this.dirEntries) {
      try { entry.watcher?.close(); } catch {}
      entry.watcher = null;
    }
    if (this.allSubs.size === 0) this.dirEntries.clear();
  }

  closeAll() {
    for (const sub of [...this.allSubs]) this.unsubscribe(sub);
    for (const [, entry] of this.dirEntries) {
      try { entry.watcher?.close(); } catch {}
    }
    this.dirEntries.clear();
  }
}

const excelWriteQueues = new Map();
let cachedExcelJS = null;

async function getExcelJS() {
  if (!cachedExcelJS) {
    const mod = await import('exceljs');
    cachedExcelJS = mod.default || mod;
  }
  return cachedExcelJS;
}

function enqueueExcelWrite(filePath, task) {
  const prev = excelWriteQueues.get(filePath) || Promise.resolve();
  const next = prev.catch(() => {}).then(task);
  excelWriteQueues.set(filePath, next);
  next.finally(() => {
    if (excelWriteQueues.get(filePath) === next) excelWriteQueues.delete(filePath);
  });
  return next;
}

function coerceExcelCellInput(rawVal, existingVal) {
  if (rawVal === null || rawVal === undefined || rawVal === '') return null;
  if (typeof rawVal === 'number' || typeof rawVal === 'boolean') return rawVal;
  const s = String(rawVal);
  // Preserve leading-zero strings like "001" or multiline text as string; convert clean numbers
  if (
    typeof existingVal === 'number' &&
    !/\s/.test(s) &&
    !/^0\d/.test(s) &&
    /^-?\d+(?:\.\d+)?$/.test(s)
  ) {
    const n = Number(s);
    if (Number.isFinite(n)) return n;
  }
  return s;
}

async function saveExcelCellEdits(filePath, edits) {
  const absPath = resolveLocalFilePath(filePath);
  if (!absPath || !existsSync(absPath)) {
    throw new Error('文件不存在');
  }
  if (!/\.(xlsx|xlsm)$/i.test(absPath)) {
    const err = new Error('当前格式为只读预览，仅 .xlsx / .xlsm 支持自动保存');
    err.readonly = true;
    throw err;
  }
  if (!Array.isArray(edits) || !edits.length) {
    return { ok: true, saved: 0 };
  }

  return enqueueExcelWrite(absPath, async () => {
    const ExcelJS = await getExcelJS();
    const wb = new ExcelJS.Workbook();
    await wb.xlsx.readFile(absPath);

    let applied = 0;
    for (const item of edits) {
      const ref = String(item?.ref || '').trim().toUpperCase();
      if (!/^[A-Z]{1,3}\d{1,7}$/.test(ref)) continue;
      const sheetName = String(item?.sheetName || '');
      const ws = sheetName ? wb.getWorksheet(sheetName) : wb.worksheets[0];
      if (!ws) continue;
      const cell = ws.getCell(ref);
      const rawFormula = typeof item?.f === 'string' ? item.f.trim() : '';
      if (rawFormula) {
        cell.value = { formula: rawFormula.replace(/^=/, ''), result: item.v ?? undefined };
      } else {
        cell.value = coerceExcelCellInput(item?.v, cell.value);
      }
      applied += 1;
    }

    const tmpPath = `${absPath}.agy-save-${Date.now()}-${Math.random().toString(16).slice(2, 6)}.xlsx`;
    await wb.xlsx.writeFile(tmpPath);
    renameSync(tmpPath, absPath);

    // Drop stale in-memory doc cache entries for this file
    for (const [k, entry] of [...memDocCache.entries()]) {
      if (entry?.result?.filePath === absPath) memDocCache.delete(k);
    }

    const sig = readFileSignature(absPath);
    return {
      ok: true,
      filePath: absPath,
      saved: applied,
      mtimeMs: sig?.mtimeMs || Date.now(),
      size: sig?.size || 0,
      sig,
    };
  });
}

// ---------- Local HTTP Server ----------

function sendJson(res, statusCode, payload) {
  const body = JSON.stringify(payload);
  res.writeHead(statusCode, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
    'Content-Length': Buffer.byteLength(body),
  });
  res.end(body);
}

function readJsonBody(req, maxBytes = 64 * 1024) {
  return new Promise((resolvePromise, reject) => {
    const chunks = [];
    let total = 0;
    req.on('data', (chunk) => {
      total += chunk.length;
      if (total > maxBytes) {
        reject(new Error('Request body too large'));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      try {
        const raw = Buffer.concat(chunks).toString('utf8').trim();
        resolvePromise(raw ? JSON.parse(raw) : {});
      } catch {
        reject(new Error('Invalid JSON body'));
      }
    });
    req.on('error', reject);
  });
}

export async function startLocalServer({
  token = randomBytes(24).toString('hex'),
  onSubsChange = null,
  onFileChanged = null,
  onDocLoaded = null,
} = {}) {
  const watchHub = new FileWatchHub({ onSubsChange, onFileChanged });

  const server = createServer(async (req, res) => {
    try {
      const reqUrl = new URL(req.url || '/', 'http://127.0.0.1');
      const pathname = reqUrl.pathname;
      const authHeader = String(req.headers.authorization || '');
      const bearerToken = authHeader.toLowerCase().startsWith('bearer ') ? authHeader.slice(7).trim() : '';
      const queryToken = reqUrl.searchParams.get('token') || String(req.headers['x-agy-token'] || '') || bearerToken;

      if (req.method === 'GET' && pathname === '/health') {
        sendJson(res, 200, { ok: true });
        return;
      }
      if (req.method === 'GET' && pathname === '/favicon.ico') {
        res.writeHead(204);
        res.end();
        return;
      }

      let bodyData = null;
      if (req.method === 'POST' && (pathname === '/api/action' || pathname === '/api/refresh' || pathname === '/api/save-excel')) {
        try {
          bodyData = await readJsonBody(req, pathname === '/api/save-excel' ? 2 * 1024 * 1024 : 64 * 1024);
        } catch (err) {
          sendJson(res, 400, { ok: false, error: err?.message || 'Bad Request' });
          return;
        }
        const postToken = queryToken || String(bodyData?.token || '');
        if (postToken !== token) {
          sendJson(res, 403, { ok: false, error: 'Forbidden' });
          return;
        }
      } else if (queryToken !== token) {
        sendJson(res, 403, { ok: false, error: 'Forbidden' });
        return;
      }

      if (req.method === 'GET' && pathname === '/viewer') {
        if (!existsSync(viewerHtmlPath)) {
          res.writeHead(500, { 'Content-Type': 'text/plain; charset=utf-8' });
          res.end('viewer/index.html missing');
          return;
        }
        const rawKind = (reqUrl.searchParams.get('kind') || '').toLowerCase();
        const fileForKind = resolveLocalFilePath(reqUrl.searchParams.get('file') || '');
        const resolvedKind = ['excel', 'word', 'ppt'].includes(rawKind) ? rawKind : (detectDocumentKind(fileForKind) || 'excel');
        const assetVer = getAssetVersionToken(resolvedKind);
        const html = readFileSync(viewerHtmlPath, 'utf8')
          .replaceAll('__AGY_TOKEN__', encodeURIComponent(token))
          .replaceAll('__AGY_ENTRY__', resolvedKind)
          .replaceAll('__AGY_ASSET_VER__', assetVer);
        res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8', 'Cache-Control': 'no-store' });
        res.end(html);
        return;
      }

      if (req.method === 'GET' && pathname.startsWith('/assets/')) {
        const rel = pathname.slice('/assets/'.length);
        const safeName = basename(rel);
        if (!safeName || safeName !== rel || safeName.includes('..')) {
          res.writeHead(404);
          res.end('Not found');
          return;
        }
        const cached = getCachedAsset(safeName);
        if (!cached) {
          res.writeHead(404);
          res.end('Not found');
          return;
        }
        if (req.headers['if-none-match'] === cached.etag) {
          res.writeHead(304, { ETag: cached.etag, 'Cache-Control': 'public, max-age=86400' });
          res.end();
          return;
        }
        res.writeHead(200, {
          'Content-Type': cached.contentType,
          'Content-Length': cached.data.length,
          ETag: cached.etag,
          'Cache-Control': 'public, max-age=86400',
        });
        res.end(cached.data);
        return;
      }

      if (req.method === 'GET' && pathname === '/api/doc') {
        const rawFile = reqUrl.searchParams.get('file') || '';
        const kind = reqUrl.searchParams.get('kind') || '';
        const force = reqUrl.searchParams.get('force') === '1' || reqUrl.searchParams.get('force') === 'true';
        const focusSlide = Number(reqUrl.searchParams.get('focus')) || 1;
        const result = await loadDocument(rawFile, { kind, force, focusSlide });
        if (result.ok) {
          onDocLoaded?.(result.filePath, { mtimeMs: result.mtimeMs, size: result.size });
        }
        sendJson(res, result.ok ? 200 : 400, result);
        return;
      }

      if (req.method === 'GET' && pathname === '/api/word-file') {
        const rawFile = reqUrl.searchParams.get('file') || '';
        const filePath = resolveLocalFilePath(rawFile);
        if (!filePath || !existsSync(filePath)) {
          sendJson(res, 404, { ok: false, error: '文件不存在' });
          return;
        }
        let target = filePath;
        if (!/\.docx$/i.test(filePath)) {
          const cacheKey = createHash('sha256').update(filePath).digest('hex').slice(0, 24);
          const cachedDocx = join(CACHE_DIR, cacheKey, 'source.docx');
          if (existsSync(cachedDocx)) target = cachedDocx;
        }
        const buf = readFileSync(target);
        res.writeHead(200, {
          'Content-Type': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
          'Content-Length': buf.length,
          'Cache-Control': 'no-store',
        });
        res.end(buf);
        return;
      }

      if (req.method === 'GET' && pathname === '/api/slide-image') {
        const cacheKey = reqUrl.searchParams.get('cacheKey') || '';
        const index = Number(reqUrl.searchParams.get('index'));
        try {
          const { buffer, contentType } = await ensureSlideImageBuffer(cacheKey, index);
          res.writeHead(200, { 'Content-Type': contentType, 'Content-Length': buffer.length, 'Cache-Control': 'no-store' });
          res.end(buffer);
        } catch (err) {
          sendJson(res, 404, { ok: false, error: err?.message || 'Slide not found' });
        }
        return;
      }

      if (req.method === 'GET' && pathname === '/api/print') {
        const rawFile = reqUrl.searchParams.get('file') || '';
        const force = reqUrl.searchParams.get('force') === '1' || reqUrl.searchParams.get('force') === 'true';
        const result = await renderPrintPages(rawFile, { force });
        sendJson(res, result.ok ? 200 : 400, result);
        return;
      }

      if (req.method === 'GET' && pathname === '/api/print-page') {
        const cacheKey = reqUrl.searchParams.get('cacheKey') || '';
        const index = Number(reqUrl.searchParams.get('index'));
        try {
          const buf = readCachedPngBuffer('print', listPrintPngs, cacheKey, index);
          res.writeHead(200, { 'Content-Type': 'image/png', 'Content-Length': buf.length, 'Cache-Control': 'no-store' });
          res.end(buf);
        } catch (err) {
          sendJson(res, 404, { ok: false, error: err?.message || 'Page not found' });
        }
        return;
      }

      if (req.method === 'GET' && pathname === '/api/events') {
        const rawFile = reqUrl.searchParams.get('file') || '';
        const filePath = resolveLocalFilePath(rawFile);
        if (!filePath || !OFFICE_EXT_RE.test(filePath)) {
          sendJson(res, 400, { ok: false, error: 'Invalid file path' });
          return;
        }
        res.writeHead(200, {
          'Content-Type': 'text/event-stream; charset=utf-8',
          'Cache-Control': 'no-cache, no-transform',
          Connection: 'keep-alive',
          'X-Accel-Buffering': 'no',
        });
        res.flushHeaders?.();
        watchHub.subscribe(filePath, res);
        return;
      }

      if (req.method === 'POST' && pathname === '/api/refresh') {
        let targetFiles = null;
        if (Array.isArray(bodyData?.files)) {
          targetFiles = bodyData.files.map((f) => resolveLocalFilePath(f)).filter(Boolean);
        } else if (typeof bodyData?.file === 'string' && bodyData.file.trim()) {
          const resolved = resolveLocalFilePath(bodyData.file);
          if (resolved) targetFiles = [resolved];
        }
        sendJson(res, 200, watchHub.refreshFiles(targetFiles, { force: Boolean(bodyData?.force) }));
        return;
      }

      if (req.method === 'POST' && pathname === '/api/save-excel') {
        const rawFile = bodyData?.file || bodyData?.uri || '';
        const edits = Array.isArray(bodyData?.edits) ? bodyData.edits : [];
        try {
          const saved = await saveExcelCellEdits(rawFile, edits);
          if (saved.sig && saved.filePath) {
            watchHub.markSelfSaved(saved.filePath, saved.sig);
          }
          sendJson(res, 200, {
            ok: true,
            saved: saved.saved,
            mtimeMs: saved.mtimeMs,
            size: saved.size,
          });
        } catch (err) {
          sendJson(res, err?.readonly ? 409 : 400, {
            ok: false,
            readonly: Boolean(err?.readonly),
            error: err?.message || '保存失败',
          });
        }
        return;
      }

      if (req.method === 'POST' && pathname === '/api/action') {
        const action = String(bodyData?.action || '');
        const filePath = resolveLocalFilePath(bodyData?.file || bodyData?.uri || '');
        if (!filePath || !existsSync(filePath)) {
          sendJson(res, 404, { ok: false, error: '文件不存在' });
          return;
        }
        if (action === 'openExternal') {
          await openExternal(filePath);
          sendJson(res, 200, { ok: true });
          return;
        }
        if (action === 'revealInFinder') {
          await revealInFileManager(filePath);
          sendJson(res, 200, { ok: true });
          return;
        }
        sendJson(res, 400, { ok: false, error: `Unknown action: ${action}` });
        return;
      }

      sendJson(res, 404, { ok: false, error: 'Not found' });
    } catch (err) {
      if (!res.headersSent) {
        sendJson(res, 500, { ok: false, error: err?.message || 'Internal Server Error' });
      } else {
        try { res.end(); } catch {}
      }
    }
  });

  await new Promise((resolvePromise, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', () => {
      server.off('error', reject);
      resolvePromise();
    });
  });

  const addr = server.address();
  const port = typeof addr === 'object' && addr ? addr.port : 0;
  const baseUrl = `http://127.0.0.1:${port}`;

  return {
    server,
    port,
    baseUrl,
    token,
    watchHub,
    async close() {
      watchHub.closeAll();
      try { server.closeIdleConnections?.(); } catch {}
      try { server.closeAllConnections?.(); } catch {}
      await new Promise((r) => server.close(() => r()));
    },
  };
}

// ---------- Lazy HTTP Server Lifecycle & Runtime / Selection State ----------

const DAEMON_TOKEN = randomBytes(24).toString('hex');
let activeServer = null;
let serverStartPromise = null;
let idleTimer = null;
let directRefSeq = 0;

const activePreviewRefs = new Map();
const activeFilesMap = new Map();
const selectionsMap = new Map();

function syncRuntimeFile() {
  if (!activeServer) return;
  try {
    const rtPath = getRuntimePath();
    mkdirSync(dirname(rtPath), { recursive: true });
    const payload = {
      port: activeServer.port,
      token: activeServer.token,
      pid: process.pid,
      activeFiles: Object.fromEntries(activeFilesMap),
    };
    writeFileSync(rtPath, JSON.stringify(payload, null, 2), { encoding: 'utf8', mode: 0o600 });
    try { chmodSync(rtPath, 0o600); } catch {}
  } catch {}
}

function removeRuntimeFile() {
  try { rmSync(getRuntimePath(), { force: true }); } catch {}
}

function syncSelectionsFile() {
  try {
    const selPath = getSelectionsPath();
    if (selectionsMap.size === 0) {
      rmSync(selPath, { force: true });
      return;
    }
    mkdirSync(dirname(selPath), { recursive: true });
    const out = {};
    for (const [convId, entry] of selectionsMap.entries()) {
      const { _clientKey, ...clean } = entry;
      out[convId] = clean;
    }
    writeFileSync(selPath, JSON.stringify(out, null, 2), { encoding: 'utf8', mode: 0o600 });
    try { chmodSync(selPath, 0o600); } catch {}
  } catch {}
}

function removeSelectionsFile() {
  selectionsMap.clear();
  try { rmSync(getSelectionsPath(), { force: true }); } catch {}
}

export function setActiveSelection(selection, clientKey = '') {
  const convId = String(selection?.conversationId || '').trim();
  const kind = String(selection?.kind || '').trim();
  if (!convId || !selection?.filePath || !['excel', 'word', 'ppt'].includes(kind)) {
    return { ok: false, error: 'Invalid selection payload' };
  }
  const filePath = resolveLocalFilePath(selection.filePath);
  selectionsMap.set(convId, {
    ...selection,
    kind,
    filePath,
    fileName: String(selection.fileName || basename(filePath)),
    updatedAt: Number(selection.updatedAt || Date.now()),
    _clientKey: clientKey,
  });
  syncSelectionsFile();
  return { ok: true };
}

export function clearActiveSelection(conversationId = '', { clientKey = '', filePath = '' } = {}) {
  let changed = false;
  const convId = String(conversationId || '').trim();
  const absFile = filePath ? resolveLocalFilePath(filePath) : '';
  if (convId) {
    if (selectionsMap.delete(convId)) changed = true;
  } else {
    for (const [k, entry] of [...selectionsMap.entries()]) {
      const matchClient = clientKey && entry._clientKey === clientKey;
      const matchFile = absFile && entry.filePath === absFile;
      if (matchClient || matchFile) {
        selectionsMap.delete(k);
        changed = true;
      }
    }
  }
  if (changed) syncSelectionsFile();
  return { ok: true };
}

function cancelIdleShutdown() {
  if (idleTimer) {
    clearTimeout(idleTimer);
    idleTimer = null;
  }
}

function recomputeActiveFilesFromSubs() {
  if (!activeServer) return;
  const subPaths = new Set();
  for (const sub of activeServer.watchHub.allSubs) {
    subPaths.add(sub.filePath);
    if (sub.lastSig) {
      activeFilesMap.set(sub.filePath, { mtimeMs: sub.lastSig.mtimeMs, size: sub.lastSig.size });
    }
  }
  const refPaths = new Set(activePreviewRefs.values());
  for (const p of [...activeFilesMap.keys()]) {
    if (!subPaths.has(p) && !refPaths.has(p)) {
      activeFilesMap.delete(p);
    }
  }
}

function scheduleIdleShutdownIfIdle() {
  const subCount = activeServer ? activeServer.watchHub.getSubCount() : 0;
  if (activePreviewRefs.size > 0 || subCount > 0) return;

  activeServer?.watchHub?.closeWatchers?.();
  if (!activeServer || idleTimer) return;

  const delayMs = getIdleShutdownMs();
  idleTimer = setTimeout(async () => {
    idleTimer = null;
    const curSubs = activeServer ? activeServer.watchHub.getSubCount() : 0;
    if (activePreviewRefs.size > 0 || curSubs > 0) return;
    if (!activeServer) return;
    const srv = activeServer;
    activeServer = null;
    activeFilesMap.clear();
    removeRuntimeFile();
    try { await srv.close(); } catch {}
  }, delayMs);
}

export function getServerState() {
  return {
    port: activeServer ? activeServer.port : null,
    baseUrl: activeServer ? activeServer.baseUrl : null,
    watcherCount: activeServer ? activeServer.watchHub.getWatcherCount() : 0,
    subCount: activeServer ? activeServer.watchHub.getSubCount() : 0,
    previewRefCount: activePreviewRefs.size,
    runtimeExists: existsSync(getRuntimePath()),
    runtimePath: getRuntimePath(),
    selectionsExists: existsSync(getSelectionsPath()),
    selectionsPath: getSelectionsPath(),
  };
}

export async function ensureServer(rawUri = '', clientKey = '') {
  cancelIdleShutdown();
  const filePath = rawUri ? resolveLocalFilePath(rawUri) : '';
  const kind = detectDocumentKind(filePath) || '';
  const refKey = clientKey ? `${clientKey}:${filePath}` : `direct:${filePath}:${++directRefSeq}`;
  activePreviewRefs.set(refKey, filePath);

  if (filePath && OFFICE_EXT_RE.test(filePath) && existsSync(filePath)) {
    const sig = readFileSignature(filePath);
    if (sig) activeFilesMap.set(filePath, { mtimeMs: sig.mtimeMs, size: sig.size });
  }

  if (!activeServer) {
    if (!serverStartPromise) {
      serverStartPromise = startLocalServer({
        token: DAEMON_TOKEN,
        onSubsChange: (event, absPath, sig) => {
          if (event === 'subscribe') {
            cancelIdleShutdown();
            if (sig) activeFilesMap.set(absPath, { mtimeMs: sig.mtimeMs, size: sig.size });
            syncRuntimeFile();
          } else if (event === 'unsubscribe') {
            recomputeActiveFilesFromSubs();
            syncRuntimeFile();
            scheduleIdleShutdownIfIdle();
          }
        },
        onFileChanged: (absPath, sig) => {
          if (sig) {
            activeFilesMap.set(absPath, { mtimeMs: sig.mtimeMs, size: sig.size });
            syncRuntimeFile();
          }
        },
        onDocLoaded: (absPath, info) => {
          if (absPath && info) {
            activeFilesMap.set(absPath, { mtimeMs: info.mtimeMs, size: info.size });
            syncRuntimeFile();
          }
        },
      }).then((srv) => {
        activeServer = srv;
        return srv;
      }).finally(() => {
        serverStartPromise = null;
      });
    }
    await serverStartPromise;
  }

  syncRuntimeFile();
  return {
    ok: true,
    serverOrigin: activeServer.baseUrl,
    port: activeServer.port,
    token: activeServer.token,
    filePath,
    kind,
  };
}

export function releasePreview(rawUri = '', clientKey = '') {
  const filePath = rawUri ? resolveLocalFilePath(rawUri) : '';
  if (clientKey) {
    activePreviewRefs.delete(`${clientKey}:${filePath}`);
  } else {
    const prefix = `direct:${filePath}:`;
    for (const key of activePreviewRefs.keys()) {
      if (key.startsWith(prefix)) {
        activePreviewRefs.delete(key);
        break;
      }
    }
  }
  recomputeActiveFilesFromSubs();
  if (activeServer) syncRuntimeFile();
  if (filePath && !activeFilesMap.has(filePath)) {
    clearActiveSelection('', { filePath });
  }
  scheduleIdleShutdownIfIdle();
  return { ok: true };
}

function releaseAllForClient(clientKey) {
  if (!clientKey) return;
  const prefix = `${clientKey}:`;
  let removed = false;
  for (const key of [...activePreviewRefs.keys()]) {
    if (key.startsWith(prefix)) {
      activePreviewRefs.delete(key);
      removed = true;
    }
  }
  clearActiveSelection('', { clientKey });
  if (removed) {
    recomputeActiveFilesFromSubs();
    if (activeServer) syncRuntimeFile();
    scheduleIdleShutdownIfIdle();
  }
}

// ---------- CDP Host Binding & Client Injection ----------

async function handleBindingCall(cdp, rawPayload, targetId = '') {
  let req;
  try { req = JSON.parse(rawPayload); } catch { return; }
  const reqId = req?.reqId;
  const action = req?.action;
  if (!reqId || !action) return;

  let response;
  try {
    if (action === 'ensureServer') {
      response = await ensureServer(req.uri, targetId);
    } else if (action === 'releasePreview') {
      response = releasePreview(req.uri, targetId);
    } else if (action === 'setSelection') {
      response = setActiveSelection(req.selection, targetId);
    } else if (action === 'clearSelection') {
      response = clearActiveSelection(req.conversationId, { clientKey: targetId, filePath: req.filePath });
    } else if (action === 'openExternal') {
      const filePath = resolveLocalFilePath(req.uri);
      if (filePath && existsSync(filePath)) {
        await openExternal(filePath);
        response = { ok: true };
      } else {
        response = { ok: false, error: '文件不存在' };
      }
    } else if (action === 'revealInFinder') {
      const filePath = resolveLocalFilePath(req.uri);
      if (filePath && existsSync(filePath)) {
        await revealInFileManager(filePath);
        response = { ok: true };
      } else {
        response = { ok: false, error: '文件不存在' };
      }
    } else {
      response = { ok: false, error: `Unknown action: ${action}` };
    }
  } catch (err) {
    response = { ok: false, error: err?.message || '操作失败' };
  }

  try {
    await cdp.send('Runtime.evaluate', {
      expression: `try{globalThis.__agyOfficeReply?.(${JSON.stringify(reqId)}, ${JSON.stringify(response)});}catch{}`,
    });
  } catch {}
}

function loadClientBundle() {
  const source = readFileSync(clientPath, 'utf8');
  const hash = createHash('sha256').update(source).digest('hex').slice(0, 16);
  return { source, hash };
}

function buildInjectExpression(origin, source, hash) {
  return `if(location.origin===${JSON.stringify(origin)} && window===window.top && globalThis.__agyOffice?.hash!==${JSON.stringify(hash)}){
globalThis.__agyOfficeHash=${JSON.stringify(hash)};
${source}
}`;
}

function connectCdp(wsUrl) {
  return new Promise((resolvePromise, reject) => {
    const socket = new WebSocket(wsUrl);
    const pending = new Map();
    const listeners = new Set();
    let seq = 0;

    const timeout = setTimeout(() => {
      try { socket.close(); } catch {}
      reject(new Error('CDP connect timeout'));
    }, 4000);

    const failAll = (msg) => {
      for (const p of pending.values()) {
        clearTimeout(p.timer);
        p.reject(new Error(msg));
      }
      pending.clear();
    };

    socket.addEventListener('error', () => {
      clearTimeout(timeout);
      reject(new Error('CDP socket error'));
    });

    socket.addEventListener('close', () => failAll('CDP socket closed'));

    socket.addEventListener('message', (event) => {
      let msg;
      try { msg = JSON.parse(event.data); } catch { return; }
      if (msg.id) {
        const p = pending.get(msg.id);
        if (!p) return;
        clearTimeout(p.timer);
        pending.delete(msg.id);
        if (msg.error) p.reject(new Error(msg.error.message || 'CDP error'));
        else p.resolve(msg.result);
      } else {
        for (const fn of listeners) fn(msg);
      }
    });

    socket.addEventListener('open', () => {
      clearTimeout(timeout);
      resolvePromise({
        socket,
        onEvent(fn) { listeners.add(fn); },
        send(method, params = {}) {
          if (socket.readyState !== WebSocket.OPEN) return Promise.reject(new Error('CDP socket not open'));
          return new Promise((res, rej) => {
            const id = ++seq;
            const timer = setTimeout(() => {
              pending.delete(id);
              rej(new Error(`${method} timeout`));
            }, 15000);
            pending.set(id, { resolve: res, reject: rej, timer });
            socket.send(JSON.stringify({ id, method, params }));
          });
        },
        close() { try { socket.close(); } catch {} },
      });
    });
  });
}

const clients = new Map();
let stopped = false;
let loopTimer = null;

async function syncTargets() {
  if (stopped) return;
  const port = readDebugPort();
  if (!port) return;

  let targets;
  try {
    const res = await fetch(`http://127.0.0.1:${port}/json/list`, { signal: AbortSignal.timeout(2000) });
    if (!res.ok) return;
    targets = await res.json();
  } catch {
    return;
  }

  if (!Array.isArray(targets)) return;
  const hubs = targets.filter(isHubTarget);
  const { source, hash } = loadClientBundle();
  const activeIds = new Set(hubs.map((t) => t.id));

  for (const [id, client] of clients) {
    if (!activeIds.has(id)) {
      client.close();
      clients.delete(id);
      releaseAllForClient(id);
    }
  }

  for (const target of hubs) {
    let entry = clients.get(target.id);
    const origin = new URL(target.url).origin;
    try {
      if (entry && (entry.origin !== origin || entry.endpoint !== target.webSocketDebuggerUrl)) {
        entry.close();
        clients.delete(target.id);
        releaseAllForClient(target.id);
        entry = null;
      }
      if (!entry) {
        const cdp = await connectCdp(target.webSocketDebuggerUrl);
        await cdp.send('Runtime.enable');
        await cdp.send('Runtime.addBinding', { name: BINDING_NAME });
        cdp.onEvent((msg) => {
          if (msg.method === 'Runtime.bindingCalled' && msg.params?.name === BINDING_NAME) {
            void handleBindingCall(cdp, msg.params.payload, target.id);
          }
        });
        entry = { ...cdp, origin, endpoint: target.webSocketDebuggerUrl };
        clients.set(target.id, entry);
      }

      const check = await entry.send('Runtime.evaluate', {
        expression: `location.origin===${JSON.stringify(origin)} ? ({ ready: document.readyState!=='loading', hash: globalThis.__agyOffice?.hash || '', binding: typeof globalThis.${BINDING_NAME}==='function' }) : null`,
        returnByValue: true,
      });
      const val = check?.result?.value;
      if (val?.ready) {
        if (!val.binding) {
          await entry.send('Runtime.addBinding', { name: BINDING_NAME });
        }
        if (val.hash !== hash) {
          const injected = await entry.send('Runtime.evaluate', {
            expression: buildInjectExpression(origin, source, hash),
          });
          if (injected?.exceptionDetails) {
            throw new Error(injected.exceptionDetails.text || 'Inject exception');
          }
        }
      }
    } catch {
      clients.get(target.id)?.close();
      clients.delete(target.id);
      releaseAllForClient(target.id);
    }
  }
}

async function loop() {
  if (stopped) return;
  try { await syncTargets(); } catch {}
  if (!stopped) {
    loopTimer = setTimeout(loop, clients.size > 0 ? 2200 : 1200);
  }
}

async function shutdown() {
  if (stopped) return;
  stopped = true;
  if (loopTimer) clearTimeout(loopTimer);
  cancelIdleShutdown();
  activePreviewRefs.clear();
  activeFilesMap.clear();
  removeRuntimeFile();
  removeSelectionsFile();
  const cleanup = [];
  for (const [, client] of clients) {
    cleanup.push(
      Promise.race([
        client.send('Runtime.evaluate', {
          expression: 'try{globalThis.__agyOffice?.dispose?.();}catch{}',
        }).catch(() => {}),
        new Promise((r) => setTimeout(r, 1000)),
      ]).finally(() => client.close())
    );
  }
  clients.clear();
  if (activeServer) {
    const srv = activeServer;
    activeServer = null;
    cleanup.push(srv.close().catch(() => {}));
  }
  await Promise.allSettled(cleanup);
  process.exit(0);
}

const isDirectRun = process.argv[1] && resolve(process.argv[1]) === resolve(fileURLToPath(import.meta.url));
if (isDirectRun) {
  removeRuntimeFile();
  removeSelectionsFile();
  process.on('SIGTERM', () => { void shutdown(); });
  process.on('SIGINT', () => { void shutdown(); });
  void loop();
}
