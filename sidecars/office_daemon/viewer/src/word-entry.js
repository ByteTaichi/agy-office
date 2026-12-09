import './app.css';
import { renderAsync as renderDocxAsync } from 'docx-preview';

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
  resetPrintCache,
  setLiveStatus,
  showOverlay,
  showToast,
  writeClipboard,
} from './shared.js';

let currentDoc = null;
let viewMode = 'primary';
let zoomLevel = 1;
let outlineVisible = false;
let lastSelection = null;

function normalizeText(s) {
  return String(s || '').replace(/\s+/g, ' ').trim();
}

function tagDomParagraphIndices() {
  const paragraphs = Array.isArray(currentDoc?.paragraphs) ? currentDoc.paragraphs : [];
  if (!paragraphs.length) return;
  const domParas = [...dom.wordCanvas.querySelectorAll('p')];
  let cursor = 0;

  for (const el of domParas) {
    const normDom = normalizeText(el.textContent);
    if (!normDom) continue;
    const probeDom = normDom.slice(0, 28);

    // Search forward in a bounded window to keep 1:1 document-order alignment
    let found = -1;
    const limit = Math.min(paragraphs.length, cursor + 15);
    for (let i = cursor; i < limit; i++) {
      const normP = normalizeText(paragraphs[i].text);
      if (normP === normDom || (probeDom.length >= 4 && normP.startsWith(probeDom)) || (normP.length >= 4 && normDom.startsWith(normP.slice(0, 28)))) {
        found = i;
        break;
      }
    }
    if (found >= 0) {
      el.dataset.agyParaIdx = String(paragraphs[found].index);
      cursor = found + 1;
    }
  }
}

function resolveHeadingForPara(paraIdx) {
  const headings = Array.isArray(currentDoc?.headings) ? currentDoc.headings : [];
  let heading = '';
  for (const h of headings) {
    if (h.paragraphIndex <= paraIdx) heading = h.text;
    else break;
  }
  return heading;
}

function matchParagraph(selectedText, selObj) {
  const cleanSel = normalizeText(selectedText);
  const paragraphs = Array.isArray(currentDoc?.paragraphs) ? currentDoc.paragraphs : [];
  if (!cleanSel || !paragraphs.length) {
    return { locationLabel: '正文选区', heading: '', paragraphText: cleanSel, startPara: 0, endPara: 0 };
  }

  // 1. Primary path: exact DOM range intersection (never falsely matches earlier table cells!)
  if (selObj && selObj.rangeCount > 0) {
    try {
      const range = selObj.getRangeAt(0);
      const tagged = dom.wordCanvas.querySelectorAll('p[data-agy-para-idx]');
      const hitIndices = [];
      for (const el of tagged) {
        if (!range.intersectsNode(el)) continue;
        // Verify the intersection actually contains non-whitespace characters from this <p>
        const sub = range.cloneRange();
        try {
          if (sub.comparePoint(el, 0) < 0) sub.setStart(el, 0);
          if (sub.comparePoint(el, el.childNodes.length) > 0) sub.setEnd(el, el.childNodes.length);
        } catch {}
        if (!normalizeText(sub.toString())) continue;
        const idx = Number(el.dataset.agyParaIdx);
        if (Number.isInteger(idx) && idx > 0) hitIndices.push(idx);
      }
      if (hitIndices.length) {
        const startPara = hitIndices[0];
        const endPara = hitIndices[hitIndices.length - 1];
        const byIndex = new Map(paragraphs.map((p) => [p.index, p]));
        const matched = hitIndices.map((i) => byIndex.get(i)).filter(Boolean);
        const locationLabel = startPara === endPara ? `第 ${startPara} 段` : `第 ${startPara}–${endPara} 段`;
        return {
          locationLabel,
          heading: resolveHeadingForPara(startPara),
          paragraphText: matched.slice(0, 4).map((p) => p.text).join('\n'),
          startPara,
          endPara,
        };
      }
    } catch {}
  }

  // 2. Fallback: contiguous paragraph window match based on selected lines
  const selLines = String(selectedText || '').split(/\n+/).map(normalizeText).filter(Boolean);
  const firstLine = selLines[0] || cleanSel;
  const lastLine = selLines[selLines.length - 1] || firstLine;
  const firstProbe = firstLine.slice(0, 40);
  const lastProbe = lastLine.slice(0, 40);

  let startIdx = -1;
  for (let i = 0; i < paragraphs.length; i++) {
    const normP = normalizeText(paragraphs[i].text);
    if (normP.includes(firstProbe) || (firstProbe.length >= 6 && firstLine.includes(normP) && normP.length >= 6)) {
      startIdx = i;
      break;
    }
  }
  if (startIdx < 0) {
    return { locationLabel: '正文选区', heading: '', paragraphText: cleanSel, startPara: 0, endPara: 0 };
  }
  let endIdx = startIdx;
  if (selLines.length > 1) {
    for (let j = startIdx; j < Math.min(paragraphs.length, startIdx + selLines.length + 12); j++) {
      const normP = normalizeText(paragraphs[j].text);
      if (normP.includes(lastProbe) || (lastProbe.length >= 6 && lastLine.includes(normP) && normP.length >= 6)) {
        endIdx = j;
      }
    }
  }
  const first = paragraphs[startIdx];
  const last = paragraphs[endIdx];
  const locationLabel = first.index === last.index ? `第 ${first.index} 段` : `第 ${first.index}–${last.index} 段`;
  return {
    locationLabel,
    heading: resolveHeadingForPara(first.index),
    paragraphText: paragraphs.slice(startIdx, Math.min(endIdx + 1, startIdx + 4)).map((p) => p.text).join('\n'),
    startPara: first.index,
    endPara: last.index,
  };
}

function captureSelection() {
  if (!currentDoc?.filePath) return null;
  const selObj = window.getSelection?.();
  const text = String(selObj?.toString() || '').trim();
  if (!text) return null;
  if (selObj.anchorNode && !dom.wordCanvas.contains(selObj.anchorNode) && !dom.wordScroll.contains(selObj.anchorNode)) {
    return null;
  }

  const matched = matchParagraph(text, selObj);
  const clipped = text.length > 3500 ? `${text.slice(0, 3500)}…` : text;
  const payload = {
    kind: 'word',
    filePath: currentDoc.filePath,
    fileName: currentDoc.fileName,
    locationLabel: matched.locationLabel,
    startPara: matched.startPara || 0,
    endPara: matched.endPara || 0,
    heading: matched.heading,
    selectedText: clipped,
    paragraphText: matched.paragraphText,
    previewText: clipped.replace(/\s+/g, ' ').slice(0, 80),
    updatedAt: Date.now(),
  };
  lastSelection = payload;
  return payload;
}

let wordSelTimer = null;
function scheduleWordSelectionSync() {
  clearTimeout(wordSelTimer);
  wordSelTimer = setTimeout(() => {
    wordSelTimer = null;
    const sel = captureSelection();
    if (sel) postSelectionToParent(sel);
  }, 25);
}

// Listen on document so dragging into page margins or double-clicking a word ALWAYS updates selection!
document.addEventListener('mouseup', scheduleWordSelectionSync, true);
document.addEventListener('keyup', scheduleWordSelectionSync, true);
document.addEventListener('selectionchange', scheduleWordSelectionSync);

function applyZoom() {
  dom.wordCanvas.style.transform = zoomLevel === 1 ? '' : `scale(${zoomLevel})`;
  dom.zoomPct.textContent = `${Math.round(zoomLevel * 100)}%`;
}

function renderOutline(doc) {
  const headings = Array.isArray(doc.headings) ? doc.headings : [];
  if (!headings.length) {
    dom.outlineBtn.style.display = 'none';
    dom.wordOutline.style.display = 'none';
    return;
  }
  dom.outlineBtn.style.display = '';
  dom.wordOutline.style.display = outlineVisible ? '' : 'none';
  dom.outlineBtn.classList.toggle('active', outlineVisible);

  dom.wordOutline.innerHTML = `<div class="ao-outline-title">章节目录 (${headings.length})</div>` +
    headings.map((h, i) =>
      `<button type="button" class="ao-outline-item" data-hidx="${i}" style="padding-left:${6 + Math.min(3, Math.max(0, h.level - 1)) * 12}px" title="${escHtml(h.text)}">${escHtml(h.text)}</button>`
    ).join('');

  for (const btn of dom.wordOutline.querySelectorAll('.ao-outline-item')) {
    btn.addEventListener('click', () => {
      const h = headings[Number(btn.dataset.hidx)];
      if (!h) return;
      const needle = h.text.replace(/\s+/g, ' ').trim().slice(0, 30);
      for (const el of dom.wordCanvas.querySelectorAll('p, h1, h2, h3, h4, h5, h6')) {
        if ((el.textContent || '').replace(/\s+/g, ' ').trim().includes(needle)) {
          el.scrollIntoView({ behavior: 'smooth', block: 'start' });
          break;
        }
      }
    });
  }
}

function updateMeta() {
  if (!currentDoc) return;
  dom.badge.textContent = currentDoc.ext || 'DOCX';
  dom.name.textContent = currentDoc.fileName || 'Word';
  dom.name.title = currentDoc.filePath || '';
  const parts = [`${currentDoc.paragraphCount || 0} 段`];
  if (currentDoc.wordCount) parts.push(`${currentDoc.wordCount} 字`);
  if (currentDoc.size) parts.push(fmtSize(currentDoc.size));
  dom.meta.textContent = parts.join(' · ');

  dom.segPrint.style.display = '';
  dom.modePrimary.textContent = '文档';
  dom.zoomGroup.style.display = '';
  dom.copyBtn.style.display = '';
}

function switchMode(nextMode) {
  viewMode = nextMode;
  dom.modePrimary.classList.toggle('active', viewMode === 'primary');
  dom.modePrint.classList.toggle('active', viewMode === 'print');
  dom.wordWrap.style.display = viewMode === 'primary' ? '' : 'none';
  dom.printWrap.style.display = viewMode === 'print' ? '' : 'none';
  if (viewMode === 'print') void loadAndRenderPrintView(currentDoc?.filePath, false);
}

async function loadData({ force = false, isAutoRefresh = false } = {}) {
  const prevScrollTop = isAutoRefresh ? dom.wordScroll.scrollTop : 0;
  if (!isAutoRefresh) showOverlay('正在渲染文档…');
  try {
    // Parallel fetch: metadata + binary .docx stream (zero sequential waterfall!)
    const isDirectDocx = /\.docx$/i.test(FILE_PARAM.split(/[?#]/)[0]);
    const docPromise = fetch(apiUrl('/api/doc', { file: FILE_PARAM, kind: 'word', force: force ? '1' : '0' })).then((r) => r.json());
    const binPromise = isDirectDocx
      ? fetch(apiUrl('/api/word-file', { file: FILE_PARAM, v: Date.now() })).then((r) => (r.ok ? r.arrayBuffer() : null))
      : Promise.resolve(null);

    const [res, preBuf] = await Promise.all([docPromise, binPromise]);
    if (!res?.ok) {
      if (!isAutoRefresh) showOverlay(res?.error || '文档加载失败', true);
      else showToast(res?.error || '自动刷新失败');
      return;
    }
    const buf = preBuf || await fetch(apiUrl('/api/word-file', { file: res.filePath, v: res.mtimeMs })).then((r) => {
      if (!r.ok) throw new Error('无法读取 Word 文件流');
      return r.arrayBuffer();
    });

    currentDoc = res;
    resetPrintCache();
    switchMode(viewMode);
    updateMeta();

    dom.wordCanvas.innerHTML = '';
    await renderDocxAsync(buf, dom.wordCanvas, null, {
      inWrapper: true,
      ignoreWidth: false,
      ignoreHeight: false,
      breakPages: true,
      useBase64URL: true,
    });
    tagDomParagraphIndices();
    applyZoom();
    renderOutline(res);
    hideOverlay();

    if (isAutoRefresh) {
      requestAnimationFrame(() => { dom.wordScroll.scrollTop = prevScrollTop; });
      setLiveStatus(true, `已自动更新 ${fmtTime()}`);
    }
    if (viewMode === 'print') void loadAndRenderPrintView(res.filePath, true);
  } catch (err) {
    if (!isAutoRefresh) showOverlay(err?.message || '加载失败', true);
  }
}

dom.modePrimary.addEventListener('click', () => switchMode('primary'));
dom.modePrint.addEventListener('click', () => switchMode('print'));
dom.zoomOut.addEventListener('click', () => { zoomLevel = Math.max(0.6, Number((zoomLevel - 0.15).toFixed(2))); applyZoom(); });
dom.zoomIn.addEventListener('click', () => { zoomLevel = Math.min(1.6, Number((zoomLevel + 0.15).toFixed(2))); applyZoom(); });
dom.outlineBtn.addEventListener('click', () => {
  outlineVisible = !outlineVisible;
  dom.wordOutline.style.display = outlineVisible ? '' : 'none';
  dom.outlineBtn.classList.toggle('active', outlineVisible);
});
dom.copyBtn.addEventListener('click', async () => {
  const sel = captureSelection() || lastSelection;
  if (!sel?.selectedText) { showToast('请先划选正文内容'); return; }
  const ok = await writeClipboard(sel.selectedText);
  showToast(ok ? `已复制 ${sel.selectedText.length} 字` : '复制失败');
});

document.addEventListener('keydown', (e) => { handleLightboxKey(e); }, true);

globalThis.__agyOfficeViewer = {
  getKind: () => 'word',
  getDoc: () => currentDoc,
  getCurrentSelection: () => captureSelection() || lastSelection,
};

initCommonChrome({
  onRefresh: () => void loadData({ force: true, isAutoRefresh: false }),
  onSseChanged: () => loadData({ force: true, isAutoRefresh: true }),
});

void loadData({ force: false, isAutoRefresh: false });
