(() => {
  const HASH = globalThis.__agyOfficeHash || 'dev';
  const BINDING_NAME = '__agyOfficeHost';
  const HOST_CLASS = 'agy-office-host';
  const CTX_BAR_ATTR = 'data-agy-office-ctx-bar';
  const CTX_STYLE_ID = 'agy-office-ctx-style';

  const EXCEL_EXT_RE = /\.(xlsx|xlsm|xltx|xltm|xls|xlsb|ods|et)$/i;
  const WORD_EXT_RE = /\.(docx|doc|odt|rtf)$/i;
  const PPT_EXT_RE = /\.(pptx|ppt|odp|ppsx|pps)$/i;

  function detectKind(rawPath) {
    const clean = String(rawPath || '').split(/[?#]/)[0];
    if (EXCEL_EXT_RE.test(clean)) return 'excel';
    if (WORD_EXT_RE.test(clean)) return 'word';
    if (PPT_EXT_RE.test(clean)) return 'ppt';
    return '';
  }

  try {
    globalThis.__agyOffice?.dispose?.();
  } catch {}

  let disposed = false;
  let reqSeq = 0;
  const pendingCalls = new Map();
  const mounts = new Map();
  let currentSelection = null;
  let lastConvId = '';

  const CTX_CSS = `
div[${CTX_BAR_ATTR}="1"] {
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 5px 8px 3px 8px;
  flex-wrap: wrap;
  user-select: none;
}
div[${CTX_BAR_ATTR}="1"] .agy-off-chip {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  max-width: 100%;
  padding: 3px 8px 3px 7px;
  border-radius: 8px;
  font-size: 11.5px;
  line-height: 1.35;
  font-family: -apple-system, BlinkMacSystemFont, "PingFang SC", "Segoe UI", sans-serif;
}
div[${CTX_BAR_ATTR}="1"] .agy-off-chip[data-kind="excel"] {
  background: rgba(16, 185, 129, 0.12);
  border: 1px solid rgba(16, 185, 129, 0.34);
  color: #047857;
}
.dark div[${CTX_BAR_ATTR}="1"] .agy-off-chip[data-kind="excel"] {
  background: rgba(16, 185, 129, 0.16);
  border-color: rgba(52, 211, 153, 0.36);
  color: #6ee7b7;
}
div[${CTX_BAR_ATTR}="1"] .agy-off-chip[data-kind="word"] {
  background: rgba(37, 99, 235, 0.11);
  border: 1px solid rgba(37, 99, 235, 0.32);
  color: #1d4ed8;
}
.dark div[${CTX_BAR_ATTR}="1"] .agy-off-chip[data-kind="word"] {
  background: rgba(59, 130, 246, 0.16);
  border-color: rgba(96, 165, 250, 0.38);
  color: #93c5fd;
}
div[${CTX_BAR_ATTR}="1"] .agy-off-chip[data-kind="ppt"] {
  background: rgba(234, 88, 12, 0.11);
  border: 1px solid rgba(234, 88, 12, 0.34);
  color: #c2410c;
}
.dark div[${CTX_BAR_ATTR}="1"] .agy-off-chip[data-kind="ppt"] {
  background: rgba(249, 115, 22, 0.16);
  border-color: rgba(251, 146, 60, 0.38);
  color: #fdba74;
}
div[${CTX_BAR_ATTR}="1"] .agy-off-icon {
  flex: none;
  width: 13px;
  height: 13px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
}
div[${CTX_BAR_ATTR}="1"] .agy-off-file {
  font-weight: 600;
  max-width: 160px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
div[${CTX_BAR_ATTR}="1"] .agy-off-loc {
  font-family: ui-monospace, SFMono-Regular, Menlo, Monaco, Consolas, monospace;
  font-weight: 600;
  font-size: 11px;
  padding: 1px 5px;
  border-radius: 5px;
  background: rgba(127, 127, 127, 0.14);
  white-space: nowrap;
  max-width: 180px;
  overflow: hidden;
  text-overflow: ellipsis;
}
div[${CTX_BAR_ATTR}="1"] .agy-off-meta {
  font-size: 10.5px;
  opacity: 0.78;
  white-space: nowrap;
}
div[${CTX_BAR_ATTR}="1"] .agy-off-close {
  appearance: none;
  border: 0;
  background: transparent;
  color: inherit;
  cursor: pointer;
  width: 16px;
  height: 16px;
  padding: 0;
  margin-left: 1px;
  border-radius: 4px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  font-size: 13px;
  line-height: 1;
  opacity: 0.72;
}
div[${CTX_BAR_ATTR}="1"] .agy-off-close:hover {
  opacity: 1;
  background: rgba(127, 127, 127, 0.22);
}
`.trim();

  function ensureCtxStyle() {
    if (document.getElementById(CTX_STYLE_ID)) return;
    const style = document.createElement('style');
    style.id = CTX_STYLE_ID;
    style.textContent = CTX_CSS;
    (document.head || document.documentElement).appendChild(style);
  }

  function getConversationId() {
    try {
      const m = location.pathname.match(/^\/c\/([a-zA-Z0-9_-]+)/);
      return m ? m[1] : '';
    } catch {
      return '';
    }
  }

  function escHtml(s) {
    return String(s ?? '')
      .replaceAll('&', '&amp;')
      .replaceAll('<', '&lt;')
      .replaceAll('>', '&gt;')
      .replaceAll('"', '&quot;');
  }

  globalThis.__agyOfficeReply = (reqId, payload) => {
    const entry = pendingCalls.get(reqId);
    if (!entry) return;
    clearTimeout(entry.timer);
    pendingCalls.delete(reqId);
    entry.resolve(payload);
  };

  function callHost(action, params = {}, timeoutMs = 15000) {
    return new Promise((resolve, reject) => {
      const fn = globalThis[BINDING_NAME];
      if (typeof fn !== 'function') {
        reject(new Error('AGY Office 后台服务尚未连接，请稍候重试'));
        return;
      }
      const reqId = `ao_${Date.now()}_${++reqSeq}`;
      const timer = setTimeout(() => {
        pendingCalls.delete(reqId);
        reject(new Error('AGY Office 服务启动超时'));
      }, timeoutMs);
      pendingCalls.set(reqId, { resolve, reject, timer });
      try {
        fn(JSON.stringify({ reqId, action, ...params }));
      } catch (err) {
        clearTimeout(timer);
        pendingCalls.delete(reqId);
        reject(err);
      }
    });
  }

  function sendFireAndForget(action, params = {}) {
    try {
      const fn = globalThis[BINDING_NAME];
      if (typeof fn === 'function') {
        fn(JSON.stringify({ reqId: `ao_ff_${Date.now()}_${++reqSeq}`, action, ...params }));
      }
    } catch {}
  }

  function isDarkTheme() {
    const docEl = document.documentElement;
    if (docEl?.classList?.contains('dark')) return true;
    if (docEl?.style?.colorScheme === 'dark') return true;
    if (docEl?.style?.colorScheme === 'light') return false;
    try {
      return Boolean(window.matchMedia?.('(prefers-color-scheme: dark)')?.matches);
    } catch {
      return false;
    }
  }

  function resolveViewerFileUri(fv, noPreview) {
    try {
      const crumbs = fv?.querySelectorAll?.('nav[aria-label="File path breadcrumbs"] [data-uri]');
      if (crumbs && crumbs.length > 0) {
        const lastUri = crumbs[crumbs.length - 1].getAttribute('data-uri');
        if (lastUri) return lastUri;
      }
    } catch {}
    try {
      const tabParam = new URLSearchParams(location.search).get('tab') || '';
      if (tabParam.startsWith('file__')) return tabParam.slice(6);
    } catch {}
    try {
      const dlText = noPreview?.querySelector?.('button, a')?.textContent?.trim() || '';
      const rawName = dlText.replace(/^(?:Download|下载)\s+/i, '').trim();
      let decodedName = rawName;
      try { decodedName = decodeURIComponent(rawName); } catch {}
      if (decodedName) {
        for (const tabEl of document.querySelectorAll('[data-tab-id^="file__"]')) {
          const tid = tabEl.getAttribute('data-tab-id') || '';
          const tTitle = tabEl.getAttribute('title') || '';
          let decTid = tid;
          try { decTid = decodeURIComponent(tid); } catch {}
          if (tTitle === decodedName || decTid.endsWith('/' + decodedName) || decTid.endsWith('\\' + decodedName)) {
            return tid.slice(6);
          }
        }
      }
    } catch {}
    return '';
  }

  function buildViewerUrl(serverOrigin, token, uri, kind, dark) {
    const u = new URL('/viewer', serverOrigin);
    u.searchParams.set('token', token);
    u.searchParams.set('file', uri);
    u.searchParams.set('kind', kind);
    u.searchParams.set('theme', dark ? 'dark' : 'light');
    return u.toString();
  }

  function postTheme(rec, dark) {
    if (!rec?.serverOrigin || !rec?.iframe?.contentWindow) return;
    try {
      rec.iframe.contentWindow.postMessage({ type: 'agy-office-theme', dark: Boolean(dark) }, rec.serverOrigin);
    } catch {}
  }

  function removeComposerChips() {
    for (const bar of document.querySelectorAll(`div[${CTX_BAR_ATTR}="1"]`)) {
      try { bar.remove(); } catch {}
    }
  }

  function clearSelectionContext(convId = '') {
    const targetConv = convId || currentSelection?.conversationId || getConversationId();
    currentSelection = null;
    removeComposerChips();
    if (targetConv) {
      sendFireAndForget('clearSelection', { conversationId: targetConv });
    }
  }

  function iconSvgForKind(kind) {
    if (kind === 'word') {
      return '<svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="2.5" y="2" width="11" height="12" rx="2"/><line x1="5" y1="5.5" x2="11" y2="5.5"/><line x1="5" y1="8.2" x2="11" y2="8.2"/><line x1="5" y1="10.9" x2="9" y2="10.9"/></svg>';
    }
    if (kind === 'ppt') {
      return '<svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="2" y="3" width="12" height="8.5" rx="2"/><line x1="8" y1="11.5" x2="8" y2="14"/><line x1="5.5" y1="14" x2="10.5" y2="14"/></svg>';
    }
    return '<svg viewBox="0 0 16 16" width="13" height="13" fill="none" stroke="currentColor" stroke-width="1.5"><rect x="2" y="2.5" width="12" height="11" rx="2"/><line x1="2" y1="6" x2="14" y2="6"/><line x1="6.5" y1="6" x2="6.5" y2="13.5"/></svg>';
  }

  function describeSelectionChip(sel) {
    if (sel.kind === 'excel') {
      const loc = sel.sheetName ? `${sel.sheetName}!${sel.a1Range}` : sel.a1Range;
      const meta = `${sel.rowCount}×${sel.colCount} · 已联动`;
      return { loc, meta };
    }
    if (sel.kind === 'word') {
      const loc = sel.locationLabel || '选中文本';
      const len = String(sel.selectedText || '').length;
      const meta = `${len} 字 · 已联动`;
      return { loc, meta };
    }
    const loc = sel.locationLabel || '选中页面';
    const cnt = Array.isArray(sel.slideIndices) ? sel.slideIndices.length : 1;
    const meta = `${cnt} 页 · 已联动`;
    return { loc, meta };
  }

  function syncComposerChip() {
    if (disposed) return;
    const convId = getConversationId();
    if (lastConvId && convId && lastConvId !== convId) {
      clearSelectionContext(lastConvId);
    }
    lastConvId = convId;

    if (!currentSelection || !mounts.size || (convId && currentSelection.conversationId !== convId)) {
      removeComposerChips();
      return;
    }

    ensureCtxStyle();
    const cards = document.querySelectorAll('.surface-composer-card');
    if (!cards.length) return;

    const sel = currentSelection;
    const { loc, meta } = describeSelectionChip(sel);
    const tip = `${sel.fileName} · ${loc}（已自动联动为对话上下文）\n${sel.previewText || ''}`;

    const chipHtml = `
      <span class="agy-off-chip" data-kind="${escHtml(sel.kind)}" title="${escHtml(tip)}">
        <span class="agy-off-icon" aria-hidden="true">${iconSvgForKind(sel.kind)}</span>
        <span class="agy-off-file">${escHtml(sel.fileName)}</span>
        <span class="agy-off-loc">${escHtml(loc)}</span>
        <span class="agy-off-meta">${escHtml(meta)}</span>
        <button type="button" class="agy-off-close" title="取消本轮携带此选区" aria-label="取消携带选区">×</button>
      </span>
    `;

    for (const card of cards) {
      let bar = card.querySelector(`:scope > div[${CTX_BAR_ATTR}="1"]`);
      if (!bar) {
        bar = document.createElement('div');
        bar.setAttribute(CTX_BAR_ATTR, '1');
        card.insertBefore(bar, card.firstChild);
      }
      const sig = `${sel.kind}|${sel.fileName}|${loc}|${meta}|${sel.previewText || ''}`;
      if (bar.dataset.sig !== sig) {
        bar.dataset.sig = sig;
        bar.innerHTML = chipHtml;
        bar.querySelector('.agy-off-close')?.addEventListener('click', (e) => {
          e.preventDefault();
          e.stopPropagation();
          clearSelectionContext(sel.conversationId);
        });
      }
    }
  }

  const onWindowMessage = (e) => {
    if (disposed || !e?.data) return;
    if (e.data.type !== 'agy-office-selection' && e.data.type !== 'agy-office-selection-clear') return;

    let trusted = false;
    for (const rec of mounts.values()) {
      if (rec.serverOrigin && e.origin === rec.serverOrigin) {
        trusted = true;
        break;
      }
    }
    if (!trusted) return;

    if (e.data.type === 'agy-office-selection-clear') {
      clearSelectionContext();
      return;
    }

    const rawSel = e.data.selection;
    if (!rawSel || !rawSel.filePath || !rawSel.kind) return;

    const convId = getConversationId();
    if (!convId) return;

    currentSelection = { ...rawSel, conversationId: convId };
    sendFireAndForget('setSelection', { selection: currentSelection });
    syncComposerChip();
  };
  window.addEventListener('message', onWindowMessage);

  function releaseUri(uri) {
    if (!uri) return;
    sendFireAndForget('releasePreview', { uri });
  }

  function unmountRecord(bodyWrap, rec) {
    const prevUri = rec.acquiredUri || '';
    rec.acquiredUri = '';
    try { rec.host?.remove(); } catch {}
    if (rec.noPreview) {
      try { rec.noPreview.style.visibility = ''; } catch {}
    }
    if (rec.forcedPos && bodyWrap) {
      try { bodyWrap.style.position = ''; } catch {}
    }
    mounts.delete(bodyWrap);
    if (prevUri) releaseUri(prevUri);
    if (mounts.size === 0 && currentSelection) {
      clearSelectionContext(currentSelection.conversationId);
    }
  }

  async function mountViewerForRecord(rec, uri, kind, dark) {
    const prevUri = rec.acquiredUri || '';
    const loadSeq = ++rec.loadSeq;
    try {
      const res = await callHost('ensureServer', { uri }, 15000);
      if (disposed || !rec.host?.isConnected || rec.loadSeq !== loadSeq) {
        if (res?.ok) releaseUri(uri);
        return;
      }
      if (!res?.ok || !res.serverOrigin || !res.token) {
        throw new Error(res?.error || '无法启动预览服务');
      }
      rec.serverOrigin = String(res.serverOrigin).replace(/\/+$/, '');
      rec.token = String(res.token);
      rec.acquiredUri = uri;
      if (prevUri && prevUri !== uri) {
        releaseUri(prevUri);
      }
      rec.iframe.src = buildViewerUrl(rec.serverOrigin, rec.token, uri, kind, dark);
    } catch {
      if (disposed || !rec.host?.isConnected || rec.loadSeq !== loadSeq) return;
      if (rec.noPreview) {
        try { rec.noPreview.style.visibility = ''; } catch {}
      }
    }
  }

  function syncPreviews() {
    if (disposed) return;
    const activeWraps = new Set();
    const dark = isDarkTheme();
    const darkSig = dark ? 'dark' : 'light';

    for (const noPreview of document.querySelectorAll('[data-testid="binary-file-no-preview"]')) {
      const fv = noPreview.closest('[role="region"][aria-label="File Viewer"]') || noPreview.parentElement;
      const uri = resolveViewerFileUri(fv, noPreview);
      if (!uri) continue;
      let decoded = uri;
      try { decoded = decodeURIComponent(uri); } catch {}
      const kind = detectKind(decoded);
      if (!kind) continue;

      const bodyWrap =
        noPreview.closest('.relative.h-full.w-full') ||
        noPreview.parentElement?.parentElement ||
        noPreview.parentElement;
      if (!bodyWrap) continue;
      activeWraps.add(bodyWrap);

      let rec = mounts.get(bodyWrap);
      if (rec && rec.host?.isConnected) {
        if (rec.noPreview !== noPreview) {
          if (rec.noPreview) try { rec.noPreview.style.visibility = ''; } catch {}
          rec.noPreview = noPreview;
          noPreview.style.visibility = 'hidden';
        }
        if (rec.uri !== uri) {
          rec.uri = uri;
          rec.kind = kind;
          rec.darkSig = darkSig;
          clearSelectionContext();
          void mountViewerForRecord(rec, uri, kind, dark);
        } else if (rec.darkSig !== darkSig) {
          rec.darkSig = darkSig;
          postTheme(rec, dark);
        }
        continue;
      }

      if (rec) unmountRecord(bodyWrap, rec);

      let forcedPos = false;
      try {
        if (getComputedStyle(bodyWrap).position === 'static') {
          bodyWrap.style.position = 'relative';
          forcedPos = true;
        }
      } catch {}

      const host = document.createElement('div');
      host.className = HOST_CLASS;
      host.setAttribute('data-agy-office', '1');
      host.style.cssText = 'position:absolute;inset:0;z-index:29;overflow:hidden;display:flex;flex-direction:column;';

      const iframe = document.createElement('iframe');
      iframe.setAttribute('allow', 'clipboard-read; clipboard-write');
      iframe.style.cssText = 'width:100%;height:100%;border:0;display:block;background:transparent;';

      rec = {
        host,
        iframe,
        noPreview,
        forcedPos,
        uri,
        kind,
        acquiredUri: '',
        serverOrigin: '',
        token: '',
        darkSig,
        loadSeq: 0,
      };

      iframe.addEventListener('load', () => {
        if (!disposed && rec?.host?.isConnected) postTheme(rec, isDarkTheme());
      });

      host.appendChild(iframe);
      bodyWrap.appendChild(host);
      noPreview.style.visibility = 'hidden';

      mounts.set(bodyWrap, rec);
      void mountViewerForRecord(rec, uri, kind, dark);
    }

    for (const [wrap, rec] of [...mounts.entries()]) {
      if (!activeWraps.has(wrap) || !wrap.isConnected || !rec.host?.isConnected) {
        unmountRecord(wrap, rec);
      }
    }

    syncComposerChip();
  }

  let syncTimer = null;
  function scheduleSync() {
    if (syncTimer || disposed) return;
    syncTimer = setTimeout(() => {
      syncTimer = null;
      syncPreviews();
    }, 100);
  }

  let bodyObs = null;
  let rootObs = null;
  if (typeof MutationObserver === 'function') {
    if (document.body) {
      bodyObs = new MutationObserver((mutations) => {
        for (const m of mutations) {
          const t = m.target;
          if (
            t?.getAttribute?.('data-agy-office') === '1' ||
            t?.closest?.('[data-agy-office="1"]') ||
            t?.getAttribute?.(CTX_BAR_ATTR) === '1' ||
            t?.closest?.(`[${CTX_BAR_ATTR}="1"]`)
          ) continue;
          scheduleSync();
          break;
        }
      });
      bodyObs.observe(document.body, { childList: true, subtree: true });
    }
    if (document.documentElement) {
      rootObs = new MutationObserver(() => scheduleSync());
      rootObs.observe(document.documentElement, { attributes: true, attributeFilter: ['class', 'style'] });
    }
  }

  function dispose() {
    disposed = true;
    window.removeEventListener('message', onWindowMessage);
    if (syncTimer) {
      clearTimeout(syncTimer);
      syncTimer = null;
    }
    try { bodyObs?.disconnect(); } catch {}
    try { rootObs?.disconnect(); } catch {}
    clearSelectionContext();
    removeComposerChips();
    try { document.getElementById(CTX_STYLE_ID)?.remove(); } catch {}
    for (const [wrap, rec] of [...mounts.entries()]) {
      unmountRecord(wrap, rec);
    }
    mounts.clear();
    for (const el of document.querySelectorAll('[data-agy-office="1"]')) {
      try { el.remove(); } catch {}
    }
    for (const p of pendingCalls.values()) clearTimeout(p.timer);
    pendingCalls.clear();
    try { delete globalThis.__agyOfficeReply; } catch { globalThis.__agyOfficeReply = undefined; }
    try { delete globalThis.__agyOffice; } catch { globalThis.__agyOffice = undefined; }
  }

  globalThis.__agyOffice = {
    hash: HASH,
    sync: syncPreviews,
    dispose,
  };

  syncPreviews();
})();
