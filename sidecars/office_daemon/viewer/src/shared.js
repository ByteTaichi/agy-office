export const qs = new URLSearchParams(location.search);
export const TOKEN = qs.get('token') || '';
export const FILE_PARAM = qs.get('file') || '';

export const dom = {
  badge: document.getElementById('aoBadge'),
  name: document.getElementById('aoName'),
  meta: document.getElementById('aoMeta'),
  live: document.getElementById('aoLive'),
  liveText: document.getElementById('aoLiveText'),
  hint: document.getElementById('aoHint'),
  segPrint: document.getElementById('aoSegPrint'),
  modePrimary: document.getElementById('aoModePrimary'),
  modePrint: document.getElementById('aoModePrint'),
  segPpt: document.getElementById('aoSegPpt'),
  pptScroll: document.getElementById('aoPptScroll'),
  pptDeck: document.getElementById('aoPptDeck'),
  zoomGroup: document.getElementById('aoZoomGroup'),
  zoomOut: document.getElementById('aoZoomOut'),
  zoomPct: document.getElementById('aoZoomPct'),
  zoomIn: document.getElementById('aoZoomIn'),
  outlineBtn: document.getElementById('aoOutlineBtn'),
  notesBtn: document.getElementById('aoNotesBtn'),
  copyBtn: document.getElementById('aoCopyBtn'),
  refresh: document.getElementById('aoRefresh'),
  reveal: document.getElementById('aoReveal'),
  open: document.getElementById('aoOpen'),
  excelWrap: document.getElementById('aoExcelWrap'),
  univerHost: document.getElementById('univerContainer'),
  wordWrap: document.getElementById('aoWordWrap'),
  wordOutline: document.getElementById('aoWordOutline'),
  wordScroll: document.getElementById('aoWordScroll'),
  wordCanvas: document.getElementById('aoWordCanvas'),
  pptWrap: document.getElementById('aoPptWrap'),
  pptBanner: document.getElementById('aoPptBanner'),
  pptStage: document.getElementById('aoPptStage'),
  pptThumbs: document.getElementById('aoPptThumbs'),
  printWrap: document.getElementById('aoPrintWrap'),
  printStage: document.getElementById('aoPrintStage'),
  overlay: document.getElementById('aoOverlay'),
  toast: document.getElementById('aoToast'),
  lb: document.getElementById('aoLightbox'),
  lbImg: document.getElementById('aoLbImg'),
  lbInfo: document.getElementById('aoLbInfo'),
  lbPrev: document.getElementById('aoLbPrev'),
  lbNext: document.getElementById('aoLbNext'),
  lbClose: document.getElementById('aoLbClose'),
};

export function escHtml(s) {
  return String(s ?? '')
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;');
}

export function fmtSize(bytes) {
  const b = Number(bytes) || 0;
  if (b >= 1024 * 1024) return `${(b / (1024 * 1024)).toFixed(2)} MB`;
  if (b >= 1024) return `${(b / 1024).toFixed(1)} KB`;
  return `${b} B`;
}

export function fmtTime(ts = Date.now()) {
  const d = new Date(ts);
  const p = (n) => String(n).padStart(2, '0');
  return `${p(d.getHours())}:${p(d.getMinutes())}:${p(d.getSeconds())}`;
}

export function apiUrl(pathname, params = {}) {
  const u = new URL(pathname, location.origin);
  u.searchParams.set('token', TOKEN);
  for (const [k, v] of Object.entries(params)) {
    if (v !== undefined && v !== null) u.searchParams.set(k, String(v));
  }
  return u.toString();
}

let toastTimer = null;
export function showToast(msg, duration = 2200) {
  if (!dom.toast) return;
  dom.toast.textContent = msg;
  dom.toast.classList.add('show');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => dom.toast.classList.remove('show'), duration);
}

export function showOverlay(msg, isError = false) {
  dom.overlay.classList.remove('hidden');
  dom.overlay.innerHTML = isError
    ? `<div class="ao-overlay-err">${escHtml(msg)}</div>`
    : `<div class="ao-spinner"></div><div class="ao-overlay-text">${escHtml(msg)}</div>`;
}

export function hideOverlay() {
  dom.overlay.classList.add('hidden');
}

let liveFlashTimer = null;
export function setLiveStatus(connected, flashText = '') {
  dom.live.classList.toggle('disconnected', !connected);
  if (flashText) {
    dom.liveText.textContent = flashText;
    dom.live.classList.add('flash');
    clearTimeout(liveFlashTimer);
    liveFlashTimer = setTimeout(() => {
      dom.live.classList.remove('flash');
      dom.liveText.textContent = '自动刷新';
    }, 3200);
  } else {
    dom.live.classList.remove('flash');
    dom.liveText.textContent = connected ? '自动刷新' : '重连中…';
  }
}

export function postSelectionToParent(selection) {
  try {
    if (window.parent && window.parent !== window) {
      if (selection) window.parent.postMessage({ type: 'agy-office-selection', selection }, '*');
      else window.parent.postMessage({ type: 'agy-office-selection-clear' }, '*');
    }
  } catch {}
}

export async function writeClipboard(plainText, htmlText = '') {
  try {
    if (htmlText && navigator.clipboard?.write && typeof ClipboardItem === 'function') {
      const item = new ClipboardItem({
        'text/plain': new Blob([plainText], { type: 'text/plain' }),
        'text/html': new Blob([htmlText], { type: 'text/html' }),
      });
      await navigator.clipboard.write([item]);
      return true;
    }
  } catch {}
  try {
    if (navigator.clipboard?.writeText) {
      await navigator.clipboard.writeText(plainText);
      return true;
    }
  } catch {}
  try {
    const ta = document.createElement('textarea');
    ta.value = plainText;
    ta.setAttribute('readonly', '');
    ta.style.cssText = 'position:fixed;left:-9999px;top:-9999px;opacity:0;';
    document.body.appendChild(ta);
    ta.select();
    const ok = document.execCommand('copy');
    ta.remove();
    return Boolean(ok);
  } catch {
    return false;
  }
}

// Lightbox controller
let lbItems = [];
let lbIdx = -1;

export function isLightboxOpen() {
  return lbIdx >= 0;
}

export function openLightbox(items, idx) {
  lbItems = items;
  lbIdx = Math.max(0, Math.min(items.length - 1, idx));
  renderLightbox();
}

function renderLightbox() {
  if (lbIdx < 0 || !lbItems.length) {
    dom.lb.classList.remove('open');
    return;
  }
  const item = lbItems[lbIdx];
  dom.lbImg.src = item.src;
  dom.lbInfo.textContent = item.label || `第 ${lbIdx + 1} / ${lbItems.length} 页`;
  dom.lbPrev.disabled = lbIdx <= 0;
  dom.lbNext.disabled = lbIdx >= lbItems.length - 1;
  dom.lb.classList.add('open');
}

export function closeLightbox() {
  lbIdx = -1;
  dom.lb.classList.remove('open');
}

export function handleLightboxKey(e) {
  if (lbIdx < 0) return false;
  if (e.key === 'Escape') closeLightbox();
  else if (e.key === 'ArrowLeft' && lbIdx > 0) { lbIdx -= 1; renderLightbox(); }
  else if (e.key === 'ArrowRight' && lbIdx < lbItems.length - 1) { lbIdx += 1; renderLightbox(); }
  return true;
}

// Print view helper (Excel / Word)
let cachedPrintManifest = null;
export function resetPrintCache() {
  cachedPrintManifest = null;
}

export async function loadAndRenderPrintView(filePath, force = false) {
  if (!filePath) return;
  if (!force && cachedPrintManifest?.ok) {
    renderPrintPagesDom();
    return;
  }
  dom.printStage.innerHTML = '<div style="padding:48px;color:var(--ao-sub);font-size:13px">正在通过 LibreOffice 生成高清打印版面…</div>';
  try {
    const res = await fetch(apiUrl('/api/print', { file: filePath, force: force ? '1' : '0' })).then((r) => r.json());
    cachedPrintManifest = res;
    if (!res?.ok) {
      dom.printStage.innerHTML = `<div class="ao-overlay-err" style="padding:40px">${escHtml(res?.error || '打印渲染失败')}</div>`;
      return;
    }
    renderPrintPagesDom();
  } catch (err) {
    dom.printStage.innerHTML = `<div class="ao-overlay-err" style="padding:40px">${escHtml(err?.message || '打印渲染失败')}</div>`;
  }
}

function renderPrintPagesDom() {
  if (!cachedPrintManifest?.ok) return;
  const total = cachedPrintManifest.pageCount || 0;
  const items = Array.from({ length: total }, (_, i) => ({
    src: apiUrl('/api/print-page', { cacheKey: cachedPrintManifest.cacheKey, index: i, v: cachedPrintManifest.mtimeMs }),
    label: `第 ${i + 1} / ${total} 页`,
  }));
  dom.printStage.innerHTML = items.map((it, i) => `
    <div class="ao-slide-card">
      <div class="ao-slide-head"><span>打印页 ${i + 1} / ${total}</span></div>
      <div class="ao-frame" data-print-lb="${i}" title="点击全屏放大"><img src="${it.src}" alt="第 ${i + 1} 页" loading="lazy" /></div>
    </div>
  `).join('');
  for (const fr of dom.printStage.querySelectorAll('[data-print-lb]')) {
    fr.addEventListener('click', () => openLightbox(items, Number(fr.dataset.printLb)));
  }
}

export function initCommonChrome({ onThemeChange, onRefresh, onSseChanged }) {
  // Platform-aware reveal button label
  if (dom.reveal) {
    const ua = navigator.userAgent || '';
    if (/Win/i.test(ua)) {
      dom.reveal.textContent = '资源管理器';
      dom.reveal.title = '在资源管理器中显示';
    } else if (/Linux/i.test(ua) && !/Mac/i.test(ua)) {
      dom.reveal.textContent = '目录';
      dom.reveal.title = '在文件管理器中显示';
    } else {
      dom.reveal.textContent = 'Finder';
      dom.reveal.title = '在 Finder 中显示';
    }
  }

  dom.lb.addEventListener('click', (e) => { if (e.target === dom.lb) closeLightbox(); });
  dom.lbClose.addEventListener('click', closeLightbox);
  dom.lbPrev.addEventListener('click', () => { if (lbIdx > 0) { lbIdx -= 1; renderLightbox(); } });
  dom.lbNext.addEventListener('click', () => { if (lbIdx < lbItems.length - 1) { lbIdx += 1; renderLightbox(); } });

  dom.refresh.addEventListener('click', () => onRefresh?.());
  dom.reveal.addEventListener('click', () => {
    void fetch(apiUrl('/api/action'), {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ token: TOKEN, action: 'revealInFinder', file: FILE_PARAM }),
    }).catch(() => {});
  });
  dom.open.addEventListener('click', () => {
    void fetch(apiUrl('/api/action'), {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ token: TOKEN, action: 'openExternal', file: FILE_PARAM }),
    }).catch(() => {});
  });

  const applyTheme = (dark) => {
    document.body.classList.toggle('dark', Boolean(dark));
    onThemeChange?.(Boolean(dark));
  };
  applyTheme(qs.get('theme') === 'dark');

  window.addEventListener('message', (e) => {
    if (e?.data?.type === 'agy-office-theme') {
      applyTheme(Boolean(e.data.dark));
    }
  });

  // Coalesced SSE connection
  let refreshing = false;
  let queuedRefresh = false;
  const triggerRefresh = async () => {
    if (refreshing) { queuedRefresh = true; return; }
    refreshing = true;
    try {
      await onSseChanged?.();
    } finally {
      refreshing = false;
      if (queuedRefresh) {
        queuedRefresh = false;
        void triggerRefresh();
      }
    }
  };

  const es = new EventSource(apiUrl('/api/events', { file: FILE_PARAM }));
  es.addEventListener('ready', () => setLiveStatus(true));
  es.addEventListener('changed', () => { void triggerRefresh(); });
  es.onerror = () => setLiveStatus(false);
}
