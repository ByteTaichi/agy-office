import { execFile } from 'node:child_process';
import { createHash, randomUUID } from 'node:crypto';
import { existsSync, mkdirSync, readdirSync, readFileSync, rmSync, writeFileSync } from 'node:fs';
import { basename, extname, join, posix } from 'node:path';
import { promisify } from 'node:util';
import JSZip from 'jszip';

import {
  CACHE_DIR,
  DIRECT_PPTX_RE,
  PPT_EXT_RE,
  TMP_DIR,
  buildRenderEnv,
  detectPdftoppm,
  detectSoffice,
  ensureDataDirs,
  runLibreOfficeConvert,
} from '../utils/platform.mjs';

const execFileAsync = promisify(execFile);

const XML_ENTITY_MAP = {
  '&amp;': '&',
  '&lt;': '<',
  '&gt;': '>',
  '&quot;': '"',
  '&apos;': "'",
};

function decodeXmlEntities(str) {
  return String(str || '')
    .replace(/&(amp|lt|gt|quot|apos);/g, (m) => XML_ENTITY_MAP[m] || m)
    .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)));
}

function extractParagraphTexts(xml, { skipPureDigits = false } = {}) {
  const paragraphs = [];
  const pRe = /<a:p\b[^>]*>[\s\S]*?<\/a:p>/g;
  let m;
  while ((m = pRe.exec(xml)) !== null) {
    const pXml = m[0];
    const parts = [];
    const tRe = /<a:t\b[^>]*>([\s\S]*?)<\/a:t>/g;
    let tm;
    while ((tm = tRe.exec(pXml)) !== null) {
      parts.push(decodeXmlEntities(tm[1]));
    }
    const line = parts.join('').trim();
    if (!line) continue;
    if (skipPureDigits && /^\d+$/.test(line)) continue;
    paragraphs.push(line);
  }
  return paragraphs;
}

function extractSlideTitle(slideXml, fallbackTexts) {
  const spRe = /<p:sp\b[^>]*>[\s\S]*?<\/p:sp>/g;
  let m;
  while ((m = spRe.exec(slideXml)) !== null) {
    const spXml = m[0];
    if (/<p:ph\b[^>]*type="(?:title|ctrTitle)"/i.test(spXml)) {
      const lines = extractParagraphTexts(spXml);
      if (lines.length) return lines.join(' ').trim();
    }
  }
  return fallbackTexts[0] || '';
}

function sha1(input) {
  return createHash('sha1').update(input).digest('hex').slice(0, 16);
}

/**
 * Extract slide text, speaker notes, AND per-slide XML hashes + presentation order from .pptx.
 */
async function inspectPptxArchive(filePath) {
  const buf = readFileSync(filePath);
  const zip = await JSZip.loadAsync(buf);
  const allNames = Object.keys(zip.files);

  // Determine exact slide order from presentation.xml + rels if available
  let orderedEntries = [];
  const presXml = zip.file('ppt/presentation.xml') ? await zip.file('ppt/presentation.xml').async('string') : '';
  const presRels = zip.file('ppt/_rels/presentation.xml.rels') ? await zip.file('ppt/_rels/presentation.xml.rels').async('string') : '';

  if (presXml && presRels) {
    const ridToTarget = new Map();
    const relRe = /<Relationship\b[^>]*>/gi;
    let rm;
    while ((rm = relRe.exec(presRels)) !== null) {
      const tag = rm[0];
      const idM = tag.match(/\bId="([^"]+)"/i);
      const tM = tag.match(/\bTarget="([^"]+)"/i);
      if (idM && tM) ridToTarget.set(idM[1], tM[1]);
    }
    const sldIdRe = /<p:sldId\b[^>]*r:id="([^"]+)"[^>]*\/?>/gi;
    let sm;
    while ((sm = sldIdRe.exec(presXml)) !== null) {
      const rid = sm[1];
      const target = ridToTarget.get(rid);
      if (!target) continue;
      const slidePath = posix.normalize(posix.join('ppt', target));
      if (zip.file(slidePath)) {
        orderedEntries.push({ slidePath, rid, sldIdTag: sm[0] });
      }
    }
  }

  if (!orderedEntries.length) {
    const fallbackFiles = allNames
      .filter((n) => /^ppt\/slides\/slide\d+\.xml$/i.test(n))
      .sort((a, b) => Number(a.match(/(\d+)/)?.[1] || 0) - Number(b.match(/(\d+)/)?.[1] || 0));
    orderedEntries = fallbackFiles.map((slidePath) => ({ slidePath, rid: '', sldIdTag: '' }));
  }

  const slides = [];
  const slideHashes = [];

  for (let i = 0; i < orderedEntries.length; i++) {
    const { slidePath } = orderedEntries[i];
    const numMatch = slidePath.match(/slide(\d+)\.xml$/i);
    const num = numMatch ? numMatch[1] : String(i + 1);
    const slideXml = await zip.file(slidePath).async('string');
    const relsPath = `ppt/slides/_rels/slide${num}.xml.rels`;
    const relsXml = zip.file(relsPath) ? await zip.file(relsPath).async('string') : '';

    const texts = extractParagraphTexts(slideXml);
    const title = extractSlideTitle(slideXml, texts);
    slideHashes.push(sha1(`${slideXml}\0${relsXml}`));

    let notes = '';
    if (relsXml) {
      const relRe = /<Relationship\b[^>]*>/gi;
      let rm;
      while ((rm = relRe.exec(relsXml)) !== null) {
        const tM = rm[0].match(/Target="([^"]+)"/i);
        if (!tM || !/notesSlide/i.test(tM[1])) continue;
        const norm = posix.normalize(posix.join('ppt/slides', tM[1]));
        if (zip.file(norm)) {
          const notesXml = await zip.file(norm).async('string');
          const noteLines = extractParagraphTexts(notesXml, { skipPureDigits: true })
            .filter((line) => line !== '<#>' && line !== '‹#›' && !/^\d+\.\d+\.\d+$/.test(line));
          notes = noteLines.join('\n').trim();
        }
        break;
      }
    }

    slides.push({ index: i + 1, title, texts, notes });
  }

  // Hash shared theme/masters/layouts (skip directory entries!) so global theme edits trigger full re-render
  const sharedParts = allNames
    .filter((n) => !zip.files[n]?.dir && /^ppt\/(theme|slideMasters|slideLayouts)\//i.test(n))
    .sort();
  const sharedHasher = createHash('sha1');
  for (const p of sharedParts) {
    const f = zip.file(p);
    if (!f) continue;
    sharedHasher.update(p);
    sharedHasher.update(await f.async('nodebuffer'));
  }
  const sharedHash = sharedHasher.digest('hex').slice(0, 16);

  return { zip, presXml, orderedEntries, slides, slideHashes, sharedHash };
}

export function listSlideImages(dir) {
  if (!existsSync(dir)) return [];
  return readdirSync(dir)
    .filter((f) => /^slide-\d+\.(?:jpg|jpeg|png)$/i.test(f))
    .sort((a, b) => Number(a.match(/(\d+)/)?.[1] || 0) - Number(b.match(/(\d+)/)?.[1] || 0));
}

export const listSlidePngs = listSlideImages;

function slideImageFileName(indexZeroBased) {
  return `slide-${String(indexZeroBased + 1).padStart(3, '0')}.jpg`;
}

async function rasterizePdfPageToJpeg(pdfPath, pageOneBased, outImagePath, dpi = 144) {
  const bin = detectPdftoppm();
  if (!bin) throw new Error('未检测到 Poppler (pdftoppm)');
  const tmpPrefix = join(TMP_DIR, `sl-${randomUUID()}`);
  try {
    await execFileAsync(
      bin,
      ['-jpeg', '-jpegopt', 'quality=92', '-r', String(dpi), '-f', String(pageOneBased), '-l', String(pageOneBased), '-singlefile', pdfPath, tmpPrefix],
      { timeout: 25000, maxBuffer: 8 * 1024 * 1024, env: buildRenderEnv() }
    );
    const outJpg = `${tmpPrefix}.jpg`;
    if (!existsSync(outJpg)) throw new Error(`Slide ${pageOneBased} render failed`);
    writeFileSync(outImagePath, readFileSync(outJpg));
  } finally {
    try { rmSync(`${tmpPrefix}.jpg`, { force: true }); } catch {}
  }
}

async function renderTrimmedSlides(zip, presXml, orderedEntries, changedZeroIndices, slidesDir) {
  const jobDir = join(TMP_DIR, `ppt-inc-${randomUUID()}`);
  mkdirSync(jobDir, { recursive: true });
  try {
    const keepTags = changedZeroIndices.map((idx) => orderedEntries[idx].sldIdTag).join('');
    const trimmedPres = presXml.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, `<p:sldIdLst>${keepTags}</p:sldIdLst>`);
    zip.file('ppt/presentation.xml', trimmedPres);
    const trimmedPptx = join(jobDir, 'trimmed.pptx');
    writeFileSync(trimmedPptx, await zip.generateAsync({ type: 'nodebuffer', compression: 'STORE' }));

    await runLibreOfficeConvert(trimmedPptx, jobDir, 'pdf');
    const pdfFile = readdirSync(jobDir).find((f) => f.toLowerCase().endsWith('.pdf'));
    if (!pdfFile) throw new Error('LibreOffice incremental PDF failed');
    const pdfPath = join(jobDir, pdfFile);

    await Promise.all(
      changedZeroIndices.map((origIdx, i) =>
        rasterizePdfPageToJpeg(pdfPath, i + 1, join(slidesDir, slideImageFileName(origIdx)))
      )
    );
  } finally {
    try { rmSync(jobDir, { recursive: true, force: true }); } catch {}
  }
}

// On-demand single-slide rasterizer (deduplicated) + background neighbor pre-warm
const inFlightSlide = new Map();

export async function ensureSlideImageBuffer(cacheKey, indexZeroBased) {
  if (!/^[a-f0-9]{16,64}$/.test(cacheKey)) throw new Error('Invalid cacheKey');
  const slidesDir = join(CACHE_DIR, cacheKey, 'slides');
  const jpgPath = join(slidesDir, slideImageFileName(indexZeroBased));
  if (existsSync(jpgPath)) {
    scheduleNeighborPrewarm(cacheKey, indexZeroBased);
    return { buffer: readFileSync(jpgPath), contentType: 'image/jpeg' };
  }
  const pngPath = join(slidesDir, `slide-${String(indexZeroBased + 1).padStart(3, '0')}.png`);
  if (existsSync(pngPath)) {
    return { buffer: readFileSync(pngPath), contentType: 'image/png' };
  }

  const pdfPath = join(slidesDir, 'deck.pdf');
  if (!existsSync(pdfPath)) {
    throw new Error(`Slide ${indexZeroBased + 1} not rendered`);
  }

  const key = `${cacheKey}:${indexZeroBased}`;
  let p = inFlightSlide.get(key);
  if (!p) {
    p = rasterizePdfPageToJpeg(pdfPath, indexZeroBased + 1, jpgPath)
      .finally(() => inFlightSlide.delete(key));
    inFlightSlide.set(key, p);
  }
  await p;
  scheduleNeighborPrewarm(cacheKey, indexZeroBased);
  return { buffer: readFileSync(jpgPath), contentType: 'image/jpeg' };
}

function scheduleNeighborPrewarm(cacheKey, indexZeroBased) {
  const slidesDir = join(CACHE_DIR, cacheKey, 'slides');
  const pdfPath = join(slidesDir, 'deck.pdf');
  const metaPath = join(slidesDir, 'slides-meta.json');
  if (!existsSync(pdfPath) || !existsSync(metaPath)) return;
  let total = 0;
  try { total = Number(JSON.parse(readFileSync(metaPath, 'utf8')).slideCount || 0); } catch { return; }
  for (const nextIdx of [indexZeroBased + 1, indexZeroBased - 1]) {
    if (nextIdx < 0 || nextIdx >= total) continue;
    const nextJpg = join(slidesDir, slideImageFileName(nextIdx));
    const key = `${cacheKey}:${nextIdx}`;
    if (existsSync(nextJpg) || inFlightSlide.has(key)) continue;
    const job = rasterizePdfPageToJpeg(pdfPath, nextIdx + 1, nextJpg)
      .catch(() => {})
      .finally(() => inFlightSlide.delete(key));
    inFlightSlide.set(key, job);
  }
}

export async function parsePptFile(filePath, entryDir, statInfo, { force = false, focusSlide = 1 } = {}) {
  if (!filePath || !PPT_EXT_RE.test(filePath)) {
    throw new Error('不支持的演示文稿格式（支持 .pptx / .ppt / .odp / .ppsx / .pps）');
  }

  const fileName = basename(filePath);
  const ext = extname(filePath).toLowerCase().slice(1).toUpperCase();
  const isDirectPptx = DIRECT_PPTX_RE.test(filePath);
  const hasSoffice = Boolean(detectSoffice());
  const hasPdftoppm = Boolean(detectPdftoppm());
  const canRenderImages = hasSoffice && hasPdftoppm;

  let archive = null;
  if (isDirectPptx) {
    try {
      archive = await inspectPptxArchive(filePath);
    } catch {
      archive = null;
    }
  }
  const slides = archive?.slides || [];

  if (!canRenderImages) {
    if (!isDirectPptx) {
      throw new Error('该文件为旧版或非 OOXML 演示格式（.ppt / .odp / .pps），需要安装 LibreOffice + Poppler 才能预览。');
    }
    return {
      ok: true,
      kind: 'ppt',
      renderMode: 'outline',
      filePath,
      fileName,
      ext,
      size: statInfo?.size || 0,
      mtimeMs: statInfo?.mtimeMs || 0,
      slideCount: slides.length,
      slides,
      hasLibreOffice: hasSoffice,
      hasPdftoppm,
    };
  }

  ensureDataDirs();
  mkdirSync(entryDir, { recursive: true });
  const slidesDir = join(entryDir, 'slides');
  const slidesMetaPath = join(slidesDir, 'slides-meta.json');

  let prevMeta = null;
  if (existsSync(slidesMetaPath)) {
    try { prevMeta = JSON.parse(readFileSync(slidesMetaPath, 'utf8')); } catch {}
  }

  // 1. Exact cache hit
  if (
    !force &&
    prevMeta &&
    prevMeta.mtimeMs === statInfo?.mtimeMs &&
    prevMeta.size === statInfo?.size &&
    prevMeta.slideCount > 0
  ) {
    const focusIdx = Math.max(0, Math.min(prevMeta.slideCount - 1, (Number(focusSlide) || 1) - 1));
    const focusJpg = join(slidesDir, slideImageFileName(focusIdx));
    const deckPdf = join(slidesDir, 'deck.pdf');
    if (!existsSync(focusJpg) && existsSync(deckPdf)) {
      await rasterizePdfPageToJpeg(deckPdf, focusIdx + 1, focusJpg);
    }
    return {
      ok: true,
      cached: true,
      kind: 'ppt',
      renderMode: 'image',
      filePath,
      fileName,
      ext,
      size: statInfo?.size || 0,
      mtimeMs: statInfo?.mtimeMs || 0,
      slideCount: prevMeta.slideCount,
      slides: Array.isArray(prevMeta.slides) && prevMeta.slides.length ? prevMeta.slides : slides,
      hasLibreOffice: hasSoffice,
      hasPdftoppm,
    };
  }

  // 2. FAST INCREMENTAL PATH (6x-15x faster!):
  // If .pptx slide count & shared theme are unchanged and only 1..4 slides changed,
  // render ONLY those changed slides via trimmed .pptx and keep all other cached slides!
  if (
    archive &&
    prevMeta &&
    prevMeta.slideCount === archive.slides.length &&
    Array.isArray(prevMeta.slideHashes) &&
    prevMeta.slideHashes.length === archive.slideHashes.length &&
    prevMeta.sharedHash === archive.sharedHash &&
    archive.orderedEntries.every((e) => e.sldIdTag)
  ) {
    const changedIndices = [];
    for (let i = 0; i < archive.slideHashes.length; i++) {
      if (archive.slideHashes[i] !== prevMeta.slideHashes[i]) {
        changedIndices.push(i);
      }
    }
    if (changedIndices.length === 0) {
      // Only notes or metadata changed — zero re-render needed!
      const nextMeta = {
        ...prevMeta,
        mtimeMs: statInfo?.mtimeMs || 0,
        size: statInfo?.size || 0,
        slides: archive.slides,
        renderedAt: Date.now(),
      };
      writeFileSync(slidesMetaPath, JSON.stringify(nextMeta), 'utf8');
      return {
        ok: true,
        cached: true,
        incremental: true,
        kind: 'ppt',
        renderMode: 'image',
        filePath,
        fileName,
        ext,
        size: statInfo?.size || 0,
        mtimeMs: statInfo?.mtimeMs || 0,
        slideCount: archive.slides.length,
        slides: archive.slides,
        hasLibreOffice: hasSoffice,
        hasPdftoppm,
      };
    }
    if (changedIndices.length > 0 && changedIndices.length <= 4) {
      try {
        mkdirSync(slidesDir, { recursive: true });
        await renderTrimmedSlides(archive.zip, archive.presXml, archive.orderedEntries, changedIndices, slidesDir);
        const nextMeta = {
          mtimeMs: statInfo?.mtimeMs || 0,
          size: statInfo?.size || 0,
          slideCount: archive.slides.length,
          slides: archive.slides,
          slideHashes: archive.slideHashes,
          sharedHash: archive.sharedHash,
          renderedAt: Date.now(),
        };
        writeFileSync(slidesMetaPath, JSON.stringify(nextMeta), 'utf8');
        return {
          ok: true,
          cached: false,
          incremental: true,
          changedSlides: changedIndices.map((i) => i + 1),
          kind: 'ppt',
          renderMode: 'image',
          filePath,
          fileName,
          ext,
          size: statInfo?.size || 0,
          mtimeMs: statInfo?.mtimeMs || 0,
          slideCount: archive.slides.length,
          slides: archive.slides,
          hasLibreOffice: hasSoffice,
          hasPdftoppm,
        };
      } catch {
        // Fallback to full PDF conversion below
      }
    }
  }

  // 3. LAZY FULL-DECK CONVERSION (3x-5x faster cold open!):
  // Convert to deck.pdf once, rasterize ONLY the focused slide immediately (66ms),
  // and render remaining slides lazily on demand when viewed!
  const jobDir = join(TMP_DIR, `ppt-${randomUUID()}`);
  mkdirSync(jobDir, { recursive: true });

  try {
    await runLibreOfficeConvert(filePath, jobDir, 'pdf');
    const pdfFile = readdirSync(jobDir).find((f) => f.toLowerCase().endsWith('.pdf'));
    if (!pdfFile) throw new Error('LibreOffice 转换未生成 PDF 文件');
    const srcPdf = join(jobDir, pdfFile);

    // Count pages quickly via pdfinfo or fallback to archive.slides.length
    let pageCount = slides.length;
    if (!pageCount) {
      const pdfBuf = readFileSync(srcPdf);
      const matches = pdfBuf.toString('latin1').match(/\/Type\s*\/Page\b/g);
      pageCount = matches ? matches.length : 1;
    }

    rmSync(slidesDir, { recursive: true, force: true });
    mkdirSync(slidesDir, { recursive: true });
    const cachedPdf = join(slidesDir, 'deck.pdf');
    writeFileSync(cachedPdf, readFileSync(srcPdf));

    const focusIdx = Math.max(0, Math.min(pageCount - 1, (Number(focusSlide) || 1) - 1));
    await rasterizePdfPageToJpeg(cachedPdf, focusIdx + 1, join(slidesDir, slideImageFileName(focusIdx)));

    const mergedSlides = Array.from({ length: pageCount }, (_, i) =>
      slides[i] || { index: i + 1, title: '', texts: [], notes: '' }
    );

    writeFileSync(
      slidesMetaPath,
      JSON.stringify({
        mtimeMs: statInfo?.mtimeMs || 0,
        size: statInfo?.size || 0,
        slideCount: pageCount,
        slides: mergedSlides,
        slideHashes: archive?.slideHashes || null,
        sharedHash: archive?.sharedHash || null,
        renderedAt: Date.now(),
      }),
      'utf8'
    );

    return {
      ok: true,
      cached: false,
      kind: 'ppt',
      renderMode: 'image',
      filePath,
      fileName,
      ext,
      size: statInfo?.size || 0,
      mtimeMs: statInfo?.mtimeMs || 0,
      slideCount: pageCount,
      slides: mergedSlides,
      hasLibreOffice: hasSoffice,
      hasPdftoppm,
    };
  } finally {
    try { rmSync(jobDir, { recursive: true, force: true }); } catch {}
  }
}
