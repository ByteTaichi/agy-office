import './app.css';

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
  openLightbox,
  postSelectionToParent,
  setLiveStatus,
  showOverlay,
  showToast,
} from './shared.js';

let currentDoc = null;
let pptMode = 'deck'; // Default: single-slide deck mode
let pptDeckIdx = 0;
let pptShowNotes = false; // Default: notes collapsed
let zoomLevel = 1;
const selectedSlides = new Set();

function buildSelectionContext() {
  if (!currentDoc?.filePath || selectedSlides.size === 0) return null;
  const sorted = [...selectedSlides].sort((a, b) => a - b);
  const allSlides = Array.isArray(currentDoc.slides) ? currentDoc.slides : [];
  const chosenSlides = sorted.map((num) => {
    const found = allSlides.find((s) => s.index === num) || { index: num, title: '', texts: [], notes: '' };
    return {
      index: num,
      title: found.title || '',
      texts: Array.isArray(found.texts) ? found.texts : [],
      notes: found.notes || '',
    };
  });
  const label = sorted.length === 1 ? `第 ${sorted[0]} 页` : `第 ${sorted.join(', ')} 页`;
  const preview = chosenSlides
    .map((s) => `P${s.index}${s.title ? ` ${s.title}` : s.texts[0] ? ` ${s.texts[0].slice(0, 32)}` : ''}`)
    .join(' | ');
  return {
    kind: 'ppt',
    filePath: currentDoc.filePath,
    fileName: currentDoc.fileName,
    locationLabel: label,
    slideIndices: sorted,
    slides: chosenSlides,
    previewText: preview || label,
    updatedAt: Date.now(),
  };
}

function toggleSlideSelection(slideNum) {
  if (selectedSlides.has(slideNum)) selectedSlides.delete(slideNum);
  else selectedSlides.add(slideNum);
  renderPptView();
  postSelectionToParent(buildSelectionContext());
}

function updateMeta() {
  if (!currentDoc) return;
  dom.badge.textContent = currentDoc.ext || 'PPTX';
  dom.name.textContent = currentDoc.fileName || 'PPT';
  dom.name.title = currentDoc.filePath || '';
  const parts = [`${currentDoc.slideCount || 0} 页`];
  if (currentDoc.size) parts.push(fmtSize(currentDoc.size));
  dom.meta.textContent = parts.join(' · ');

  dom.segPpt.style.display = '';
  dom.zoomGroup.style.display = '';
  dom.pptWrap.style.display = '';
}

function renderPptView() {
  if (!currentDoc) return;
  const total = currentDoc.slideCount || 0;
  if (pptDeckIdx >= total) pptDeckIdx = Math.max(0, total - 1);
  const isImage = currentDoc.renderMode === 'image';
  const slides = Array.isArray(currentDoc.slides) ? currentDoc.slides : [];
  const maxW = Math.round(900 * zoomLevel);
  dom.zoomPct.textContent = `${Math.round(zoomLevel * 100)}%`;

  const hasNotes = slides.some((s) => s.notes && s.notes.trim());
  dom.notesBtn.style.display = hasNotes ? '' : 'none';
  dom.notesBtn.classList.toggle('active', pptShowNotes);

  if (!isImage) {
    dom.pptBanner.style.display = '';
    dom.pptBanner.textContent = '当前以纯 JS 结构化大纲模式预览（零外部依赖，支持选页人机双写）；安装 LibreOffice + Poppler 后自动切换像素级高清渲染。';
  } else {
    dom.pptBanner.style.display = 'none';
  }

  dom.pptScroll.classList.toggle('active', pptMode === 'scroll');
  dom.pptDeck.classList.toggle('active', pptMode === 'deck');
  dom.pptStage.classList.toggle('deck', pptMode === 'deck');

  const indices = pptMode === 'deck'
    ? (total > 0 ? [pptDeckIdx] : [])
    : Array.from({ length: total }, (_, i) => i);

  const vTag = `${currentDoc.mtimeMs || 0}_${currentDoc.size || 0}`;
  const cardsHtml = indices.map((i) => {
    const slideNum = i + 1;
    const s = slides[i] || { index: slideNum, title: '', texts: [], notes: '' };
    const isSel = selectedSlides.has(slideNum);
    const imgUrl = isImage ? apiUrl('/api/slide-image', { cacheKey: currentDoc.cacheKey, index: i, v: vTag }) : '';
    const noteHtml = pptShowNotes && s.notes
      ? `<div class="ao-notes"><b>演讲者备注：</b>${escHtml(s.notes)}</div>`
      : '';

    const frameInner = isImage
      ? `<img src="${imgUrl}" alt="第 ${slideNum} 页" decoding="async" />`
      : `<div class="ao-outline-slide">
          <h3>${escHtml(s.title || `第 ${slideNum} 页`)}</h3>
          ${s.texts?.length ? `<ul>${s.texts.map((t) => `<li>${escHtml(t)}</li>`).join('')}</ul>` : '<div style="color:var(--ao-sub);font-size:12.5px">（本页无文本内容）</div>'}
        </div>`;

    const navHtml = pptMode === 'deck'
      ? `<span style="display:inline-flex;gap:5px">
           <button type="button" class="ao-btn" data-ppt-nav="prev" ${i <= 0 ? 'disabled' : ''}>← 上一页</button>
           <button type="button" class="ao-btn" data-ppt-nav="next" ${i >= total - 1 ? 'disabled' : ''}>下一页 →</button>
         </span>`
      : '';

    return `
      <div class="ao-slide-card" style="max-width:${maxW}px">
        <div class="ao-slide-head">
          <span>第 ${slideNum} 页 / 共 ${total} 页</span>
          <span style="display:inline-flex;align-items:center;gap:6px">
            ${navHtml}
            <button type="button" class="ao-slide-select ${isSel ? 'selected' : ''}" data-slide-sel="${slideNum}">
              ${isSel ? '✓ 已联动对话' : '+ 联动此页'}
            </button>
          </span>
        </div>
        <div class="ao-frame ${isSel ? 'selected' : ''}" data-slide-lb="${isImage ? i : ''}" title="${isImage ? '点击全屏放大' : ''}">
          ${frameInner}
        </div>
        ${noteHtml}
      </div>
    `;
  }).join('');

  dom.pptStage.innerHTML = cardsHtml || '<div class="ao-overlay-text">演示文稿为空</div>';

  for (const btn of dom.pptStage.querySelectorAll('[data-slide-sel]')) {
    btn.addEventListener('click', (e) => {
      e.stopPropagation();
      toggleSlideSelection(Number(btn.dataset.slideSel));
    });
  }
  dom.pptStage.querySelector('[data-ppt-nav="prev"]')?.addEventListener('click', () => {
    if (pptDeckIdx > 0) { pptDeckIdx -= 1; renderPptView(); }
  });
  dom.pptStage.querySelector('[data-ppt-nav="next"]')?.addEventListener('click', () => {
    if (pptDeckIdx < total - 1) { pptDeckIdx += 1; renderPptView(); }
  });

  if (isImage) {
    const allLb = Array.from({ length: total }, (_, idx) => ({
      src: apiUrl('/api/slide-image', { cacheKey: currentDoc.cacheKey, index: idx, v: vTag }),
      label: `第 ${idx + 1} / ${total} 页`,
    }));
    for (const fr of dom.pptStage.querySelectorAll('.ao-frame[data-slide-lb]')) {
      const idx = fr.dataset.slideLb;
      if (idx !== '') fr.addEventListener('click', () => openLightbox(allLb, Number(idx)));
    }
  }

  if (pptMode === 'deck' && total > 1) {
    dom.pptThumbs.style.display = '';
    dom.pptThumbs.innerHTML = Array.from({ length: total }, (_, i) =>
      `<button type="button" class="ao-th ${i === pptDeckIdx ? 'active' : ''}" data-tidx="${i}">${i + 1}</button>`
    ).join('');
    for (const th of dom.pptThumbs.querySelectorAll('.ao-th')) {
      th.addEventListener('click', () => { pptDeckIdx = Number(th.dataset.tidx) || 0; renderPptView(); });
    }
  } else {
    dom.pptThumbs.style.display = 'none';
  }
}

async function loadData({ force = false, isAutoRefresh = false } = {}) {
  if (!isAutoRefresh) showOverlay('正在渲染幻灯片…');
  try {
    const focusSlide = pptDeckIdx + 1;
    const res = await fetch(apiUrl('/api/doc', {
      file: FILE_PARAM,
      kind: 'ppt',
      force: force ? '1' : '0',
      focus: focusSlide,
    })).then((r) => r.json());
    if (!res?.ok) {
      if (!isAutoRefresh) showOverlay(res?.error || 'PPT 加载失败', true);
      else showToast(res?.error || '自动刷新失败');
      return;
    }
    currentDoc = res;
    updateMeta();
    renderPptView();
    hideOverlay();

    if (isAutoRefresh) {
      setLiveStatus(true, `已自动更新 ${fmtTime()}`);
      if (selectedSlides.size > 0) postSelectionToParent(buildSelectionContext());
    }
  } catch (err) {
    if (!isAutoRefresh) showOverlay(err?.message || '加载失败', true);
  }
}

dom.pptScroll.addEventListener('click', () => { pptMode = 'scroll'; renderPptView(); });
dom.pptDeck.addEventListener('click', () => { pptMode = 'deck'; renderPptView(); });
dom.zoomOut.addEventListener('click', () => { zoomLevel = Math.max(0.6, Number((zoomLevel - 0.15).toFixed(2))); renderPptView(); });
dom.zoomIn.addEventListener('click', () => { zoomLevel = Math.min(1.6, Number((zoomLevel + 0.15).toFixed(2))); renderPptView(); });
dom.notesBtn.addEventListener('click', () => { pptShowNotes = !pptShowNotes; renderPptView(); });

document.addEventListener('keydown', (e) => {
  if (handleLightboxKey(e)) return;
  if (pptMode === 'deck' && currentDoc?.slideCount) {
    if (e.key === 'ArrowLeft' && pptDeckIdx > 0) { pptDeckIdx -= 1; renderPptView(); }
    else if (e.key === 'ArrowRight' && pptDeckIdx < currentDoc.slideCount - 1) { pptDeckIdx += 1; renderPptView(); }
  }
}, true);

globalThis.__agyOfficeViewer = {
  getKind: () => 'ppt',
  getDoc: () => currentDoc,
  getCurrentSelection: () => buildSelectionContext(),
  selectSlide: (slideNum) => { toggleSlideSelection(Number(slideNum)); return buildSelectionContext(); },
};

initCommonChrome({
  onRefresh: () => void loadData({ force: true, isAutoRefresh: false }),
  onSseChanged: () => loadData({ force: true, isAutoRefresh: true }),
});

void loadData({ force: false, isAutoRefresh: false });
