#!/usr/bin/env node
/**
 * Fast surgical Office editor CLI (Excel / Word / PowerPoint) for human-AI co-editing.
 * - Preserves original fonts, sizes, bold styles, paragraph spacing, and media/images.
 * - Supports single replacement AND multi-paragraph rewrite/condense/delete in one command.
 * - Runs in ~35-80ms for Word/PPT (~180ms for Excel) in pure Node.js,
 *   and immediately pushes POST /api/refresh to the active AGY Office preview (proxy-free).
 */
import { existsSync, readFileSync, renameSync, writeFileSync } from 'node:fs';
import { request as httpRequest } from 'node:http';
import { homedir } from 'node:os';
import { dirname, join, resolve } from 'node:path';
import { createRequire } from 'node:module';
import { fileURLToPath } from 'node:url';

const __dirname = dirname(fileURLToPath(import.meta.url));
const daemonRequire = createRequire(join(__dirname, '..', 'sidecars', 'office_daemon', 'package.json'));

const DATA_DIR = join(homedir(), '.gemini', 'antigravity', 'plugin_data', 'agy-office');
const RUNTIME_PATH = process.env.AGY_OFFICE_RUNTIME_PATH || join(DATA_DIR, 'runtime.json');

function parseArgs(argv) {
  const mode = argv[0];
  const filePath = argv[1] ? resolve(argv[1]) : '';
  const opts = {};
  for (let i = 2; i < argv.length; i++) {
    const k = argv[i];
    if (k.startsWith('--')) {
      const name = k.slice(2);
      const val = argv[i + 1];
      if (val !== undefined && !val.startsWith('--')) {
        opts[name] = val;
        i += 1;
      } else {
        opts[name] = true;
      }
    }
  }
  return { mode, filePath, opts };
}

function readStdinText() {
  try {
    return readFileSync(0, 'utf8');
  } catch {
    return '';
  }
}

function escapeXml(str) {
  return String(str)
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&apos;');
}

function decodeXml(str) {
  return String(str || '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&')
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)));
}

function extractWordParaText(pXml) {
  const cleaned = pXml
    .replace(/<w:tab\b[^>]*\/>/g, ' ')
    .replace(/<w:br\b[^>]*\/>/g, '\n')
    .replace(/<w:cr\b[^>]*\/>/g, '\n');
  const out = [];
  const tokenRe = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>|\n/g;
  let m;
  while ((m = tokenRe.exec(cleaned)) !== null) {
    out.push(m[0] === '\n' ? '\n' : decodeXml(m[1]));
  }
  return out.join('').trim();
}

function replaceTextInSingleParagraph(pBlock, tTagName, oldText, newText) {
  const escOld = escapeXml(oldText);
  const escNew = escapeXml(newText);
  if (pBlock.includes(`>${escOld}<`)) {
    const patched = pBlock.replace(`>${escOld}<`, `>${escNew}<`);
    return {
      xml: patched.replace(new RegExp(`<${tTagName}(?=>)`, 'g'), `<${tTagName} xml:space="preserve"`),
      replaced: true,
    };
  }

  const tRe = new RegExp(`(<${tTagName}\\b[^>]*>)([\\s\\S]*?)(<\\/${tTagName}>)`, 'g');
  const runs = [];
  let tm;
  while ((tm = tRe.exec(pBlock)) !== null) {
    runs.push({
      open: tm[1],
      decoded: decodeXml(tm[2]),
      close: tm[3],
      start: tm.index,
      end: tm.index + tm[0].length,
    });
  }
  if (!runs.length) return { xml: pBlock, replaced: false };

  const full = runs.map((r) => r.decoded).join('');
  const hitIdx = full.indexOf(oldText);
  if (hitIdx < 0) return { xml: pBlock, replaced: false };

  // Preserve run formatting where the match occurs: put replacement in the run covering hitIdx
  const matchEnd = hitIdx + oldText.length;
  let pos = 0;
  let out = '';
  let cursor = 0;
  let inserted = false;

  for (const r of runs) {
    const rStart = pos;
    const rEnd = pos + r.decoded.length;
    pos = rEnd;

    out += pBlock.slice(cursor, r.start);
    if (rEnd <= hitIdx || rStart >= matchEnd) {
      out += pBlock.slice(r.start, r.end);
    } else {
      const prefix = rStart < hitIdx ? r.decoded.slice(0, hitIdx - rStart) : '';
      const suffix = rEnd > matchEnd ? r.decoded.slice(matchEnd - rStart) : '';
      const nextChunk = `${prefix}${inserted ? '' : newText}${suffix}`;
      inserted = true;
      const openTag = r.open.includes('xml:space=') ? r.open : r.open.replace('>', ' xml:space="preserve">');
      out += `${openTag}${escapeXml(nextChunk)}${r.close}`;
    }
    cursor = r.end;
  }
  out += pBlock.slice(cursor);
  return { xml: out, replaced: true };
}

function replaceTextInParagraphTag(xml, pTagName, tTagName, oldText, newText, targetNonEmptyIndex = 0) {
  const pRe = new RegExp(`<${pTagName}\\b[^>]*>[\\s\\S]*?<\\/${pTagName}>|<${pTagName}\\b[^>]*\\/>`, 'g');

  // If a specific 1-based non-empty paragraph index is requested, try that paragraph first
  if (targetNonEmptyIndex > 0 && pTagName === 'w:p') {
    let nonEmptyIdx = 0;
    let matched = false;
    const targeted = xml.replace(pRe, (pBlock) => {
      if (matched) return pBlock;
      const txt = extractWordParaText(pBlock);
      if (!txt) return pBlock;
      nonEmptyIdx += 1;
      if (nonEmptyIdx !== targetNonEmptyIndex) return pBlock;
      const res = replaceTextInSingleParagraph(pBlock, tTagName, oldText, newText);
      if (res.replaced) {
        matched = true;
        return res.xml;
      }
      return pBlock;
    });
    if (matched) return { xml: targeted, count: 1 };
  }

  // Fast path across document
  const escOld = escapeXml(oldText);
  const escNew = escapeXml(newText);
  if (xml.includes(`>${escOld}<`)) {
    const idx = xml.indexOf(`>${escOld}<`);
    // Ensure xml:space="preserve" on the opening tag right before `>`
    const openStart = xml.lastIndexOf(`<${tTagName}`, idx);
    if (openStart >= 0 && idx - openStart < 120) {
      const openFrag = xml.slice(openStart, idx + 1);
      const patchedOpen = openFrag.includes('xml:space=')
        ? openFrag
        : openFrag.replace(/>$/, ' xml:space="preserve">');
      return {
        xml: xml.slice(0, openStart) + patchedOpen + escNew + xml.slice(idx + 1 + escOld.length),
        count: 1,
      };
    }
    return { xml: xml.replace(`>${escOld}<`, `>${escNew}<`), count: 1 };
  }

  let replaced = 0;
  const updated = xml.replace(pRe, (pBlock) => {
    if (replaced > 0) return pBlock;
    const res = replaceTextInSingleParagraph(pBlock, tTagName, oldText, newText);
    if (res.replaced) {
      replaced = 1;
      return res.xml;
    }
    return pBlock;
  });

  return { xml: updated, count: replaced };
}

function isBoldRPr(rPrXml) {
  if (!rPrXml) return false;
  if (/<w:b\s+w:val="(?:0|false)"\s*\/>/i.test(rPrXml)) return false;
  return /<w:b(?:\s+w:val="(?:1|true)")?\s*\/>/i.test(rPrXml);
}

function deriveBoldRPr(baseRPr) {
  if (!baseRPr) return '<w:rPr><w:b/></w:rPr>';
  if (/<w:b\b[^>]*\/>/i.test(baseRPr)) {
    return baseRPr.replace(/<w:b\b[^>]*\/>/i, '<w:b/>');
  }
  return baseRPr.replace('</w:rPr>', '<w:b/></w:rPr>');
}

function deriveNormalRPr(baseRPr) {
  if (!baseRPr) return '';
  if (/<w:b\b[^>]*\/>/i.test(baseRPr)) {
    return baseRPr.replace(/<w:b\b[^>]*\/>/i, '<w:b w:val="0"/>');
  }
  return baseRPr;
}

function extractTemplatesFromParagraphs(paraXmlList) {
  let rPrNormal = '';
  let rPrBold = '';
  let pPrNormal = '';

  for (const pXml of paraXmlList) {
    if (!pPrNormal) {
      const pm = pXml.match(/<w:pPr\b[^>]*>[\s\S]*?<\/w:pPr>/);
      if (pm && !/<w:numPr\b/.test(pm[0]) && !/List|Heading|Title/i.test(pm[0])) {
        pPrNormal = pm[0];
      }
    }
    const rPrMatches = pXml.match(/<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>/g) || [];
    for (const rPr of rPrMatches) {
      if (isBoldRPr(rPr)) {
        if (!rPrBold) rPrBold = rPr;
      } else if (!rPrNormal) {
        rPrNormal = rPr;
      }
    }
    if (rPrNormal && rPrBold && pPrNormal) break;
  }

  if (!rPrNormal && rPrBold) rPrNormal = deriveNormalRPr(rPrBold);
  if (!rPrBold && rPrNormal) rPrBold = deriveBoldRPr(rPrNormal);
  return { rPrNormal, rPrBold, pPrNormal };
}

function buildWordParagraphXml(plainOrMdLine, { rPrNormal, rPrBold, pPrNormal }) {
  // Parse inline **bold** segments while preserving spaces via xml:space="preserve"
  const tokens = [];
  const boldRe = /\*\*([^*]+)\*\*/g;
  let last = 0;
  let m;
  while ((m = boldRe.exec(plainOrMdLine)) !== null) {
    if (m.index > last) tokens.push({ text: plainOrMdLine.slice(last, m.index), bold: false });
    tokens.push({ text: m[1], bold: true });
    last = m.index + m[0].length;
  }
  if (last < plainOrMdLine.length) {
    tokens.push({ text: plainOrMdLine.slice(last), bold: false });
  }
  if (!tokens.length) tokens.push({ text: '', bold: false });

  const runsXml = tokens
    .filter((t) => t.text.length > 0)
    .map((t) => {
      const rPr = t.bold ? rPrBold : rPrNormal;
      return `<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(t.text)}</w:t></w:r>`;
    })
    .join('');

  return `<w:p>${pPrNormal}${runsXml}</w:p>`;
}

function replaceWordParagraphRange(xml, rangeSpec, rawNewText) {
  const m = String(rangeSpec || '').trim().match(/^(\d+)(?:\s*[-–—:,]\s*(\d+))?$/);
  if (!m) throw new Error(`Invalid --replace-paras range: "${rangeSpec}" (expected e.g. "29-44" or "29")`);
  const startPara = Number(m[1]);
  const endPara = m[2] ? Number(m[2]) : startPara;
  if (startPara < 1 || endPara < startPara) {
    throw new Error(`Invalid paragraph range: ${startPara}-${endPara}`);
  }

  // Locate every <w:p> (matching parsers/word.mjs 1-based non-empty indexing exactly)
  const pRe = /<w:p\b[^>]*>[\s\S]*?<\/w:p>|<w:p\b[^>]*\/>/g;
  const allParas = [];
  let nonEmptyIdx = 0;
  let pm;
  while ((pm = pRe.exec(xml)) !== null) {
    const pXml = pm[0];
    const text = extractWordParaText(pXml);
    const hasMedia = /<w:drawing\b|<w:pict\b|<v:imagedata\b/.test(pXml);
    if (text) nonEmptyIdx += 1;
    allParas.push({
      xml: pXml,
      start: pm.index,
      end: pm.index + pXml.length,
      text,
      nonEmptyIdx: text ? nonEmptyIdx : 0,
      hasMedia,
    });
  }

  const startPos = allParas.findIndex((p) => p.nonEmptyIdx === startPara);
  const endPos = allParas.findIndex((p) => p.nonEmptyIdx === endPara);
  if (startPos < 0 || endPos < 0 || endPos < startPos) {
    throw new Error(`Paragraph range ${startPara}-${endPara} out of bounds (document has ${nonEmptyIdx} non-empty paragraphs)`);
  }

  const slice = allParas.slice(startPos, endPos + 1);
  // Safety check: ensure we don't cross table cell/row boundaries (</w:tc>, </w:tbl>, <w:tbl)
  const betweenXml = xml.slice(slice[0].start, slice[slice.length - 1].end);
  if (/<\/?w:(?:tbl|tr|tc)\b/.test(betweenXml)) {
    throw new Error(`Paragraph range ${startPara}-${endPara} crosses a table boundary; narrow the range to exclude table cells or use --replace.`);
  }

  const templates = extractTemplatesFromParagraphs(slice.map((p) => p.xml));
  const preservedMediaXml = slice.filter((p) => p.hasMedia).map((p) => p.xml);

  // Interpret literal \n when passed via CLI flag without real newlines
  let normalizedText = String(rawNewText ?? '');
  if (!normalizedText.includes('\n') && normalizedText.includes('\\n')) {
    normalizedText = normalizedText.replace(/\\n/g, '\n');
  }
  normalizedText = normalizedText.replace(/\r\n?/g, '\n').trim();

  let newParaTexts = [];
  if (normalizedText) {
    const blocks = normalizedText.includes('\n\n')
      ? normalizedText.split(/\n{2,}/)
      : normalizedText.split('\n');
    newParaTexts = blocks.map((b) => b.replace(/\n+/g, ' ').trim()).filter(Boolean);
  }

  const replacementXml = [
    ...newParaTexts.map((line) => buildWordParagraphXml(line, templates)),
    ...preservedMediaXml,
  ].join('');

  const nextXml = xml.slice(0, slice[0].start) + replacementXml + xml.slice(slice[slice.length - 1].end);
  return {
    xml: nextXml,
    replacedRange: `${startPara}-${endPara}`,
    removedParas: slice.filter((p) => p.nonEmptyIdx > 0).length,
    insertedParas: newParaTexts.length,
    preservedMedia: preservedMediaXml.length,
    preview: newParaTexts.slice(0, 5),
  };
}

async function editExcel(filePath, opts) {
  const ExcelJS = daemonRequire('exceljs');
  const sheetName = opts.sheet || '';
  const rawSet = opts.stdin ? readStdinText() : (opts.set || '[]');
  const updates = JSON.parse(rawSet);
  if (!Array.isArray(updates) || !updates.length) {
    throw new Error('--set (or --stdin) must be a non-empty JSON array of {ref, v}');
  }

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(filePath);
  const ws = sheetName ? wb.getWorksheet(sheetName) : wb.worksheets[0];
  if (!ws) throw new Error(`Sheet not found: ${sheetName}`);

  for (const item of updates) {
    const cell = ws.getCell(String(item.ref));
    if (item.f) {
      cell.value = { formula: String(item.f).replace(/^=/, ''), result: item.v };
    } else {
      cell.value = item.v === undefined ? null : item.v;
    }
  }

  const tmpPath = `${filePath}.agy-tmp-${Date.now()}.xlsx`;
  await wb.xlsx.writeFile(tmpPath);
  renameSync(tmpPath, filePath);
  return { ok: true, kind: 'excel', filePath, sheet: ws.name, updated: updates.length };
}

async function editWord(filePath, opts) {
  const JSZip = daemonRequire('jszip');
  const zip = await JSZip.loadAsync(readFileSync(filePath));
  const docEntry = zip.file('word/document.xml');
  if (!docEntry) throw new Error('Invalid .docx: missing word/document.xml');
  const xml = await docEntry.async('string');

  let nextXml = xml;
  let resultMeta = {};

  if (opts['replace-paras']) {
    const newText = opts.stdin ? readStdinText() : String(opts.with ?? '');
    const res = replaceWordParagraphRange(xml, opts['replace-paras'], newText);
    nextXml = res.xml;
    resultMeta = {
      mode: 'replace-paras',
      replacedRange: res.replacedRange,
      removedParas: res.removedParas,
      insertedParas: res.insertedParas,
      preservedMedia: res.preservedMedia,
      preview: res.preview,
    };
  } else {
    const oldText = String(opts.replace ?? '');
    const newText = opts.stdin ? readStdinText() : String(opts.with ?? '');
    if (!oldText) throw new Error('Either --replace or --replace-paras is required');
    const paraNum = Number(opts.para || 0);
    const { xml: patched, count } = replaceTextInParagraphTag(xml, 'w:p', 'w:t', oldText, newText, paraNum);
    if (!count) throw new Error('Target text not found in document.xml');
    nextXml = patched;
    resultMeta = { mode: 'replace', replaced: count };
  }

  zip.file('word/document.xml', nextXml, { compression: 'DEFLATE' });
  const tmpPath = `${filePath}.agy-tmp-${Date.now()}.docx`;
  // Keep all untouched media/images in their original compressed form (zero re-compression!)
  writeFileSync(tmpPath, await zip.generateAsync({ type: 'nodebuffer' }));
  renameSync(tmpPath, filePath);
  return { ok: true, kind: 'word', filePath, ...resultMeta };
}

async function editPpt(filePath, opts) {
  const JSZip = daemonRequire('jszip');
  const zip = await JSZip.loadAsync(readFileSync(filePath));

  let editList = [];
  if (opts.edits || opts.stdin) {
    const parsed = JSON.parse(opts.stdin ? readStdinText() : opts.edits);
    if (!Array.isArray(parsed) || !parsed.length) throw new Error('--edits must be a non-empty JSON array');
    const defaultSlide = Number(opts.slide || 0);
    editList = parsed.map((e) => ({
      slide: Number(e.slide || defaultSlide),
      replace: String(e.replace ?? ''),
      with: String(e.with ?? ''),
    }));
  } else {
    const slideNum = Number(opts.slide);
    const oldText = String(opts.replace ?? '');
    const newText = String(opts.with ?? '');
    if (!Number.isInteger(slideNum) || slideNum < 1) throw new Error('--slide <1-based-number> is required');
    if (!oldText) throw new Error('--replace is required');
    editList = [{ slide: slideNum, replace: oldText, with: newText }];
  }

  const slideXmlCache = new Map();
  let totalReplaced = 0;
  const touchedSlides = new Set();

  for (const item of editList) {
    if (!Number.isInteger(item.slide) || item.slide < 1) throw new Error(`Invalid slide number: ${item.slide}`);
    if (!item.replace) throw new Error('Each edit requires non-empty "replace"');
    const slidePath = `ppt/slides/slide${item.slide}.xml`;
    let xml = slideXmlCache.get(slidePath);
    if (xml === undefined) {
      const entry = zip.file(slidePath);
      if (!entry) throw new Error(`Slide XML not found: ${slidePath}`);
      xml = await entry.async('string');
    }
    const { xml: nextXml, count } = replaceTextInParagraphTag(xml, 'a:p', 'a:t', item.replace, item.with);
    if (!count) throw new Error(`Target text not found on slide ${item.slide}: "${item.replace.slice(0, 40)}"`);
    slideXmlCache.set(slidePath, nextXml);
    touchedSlides.add(item.slide);
    totalReplaced += count;
  }

  for (const [slidePath, xml] of slideXmlCache.entries()) {
    zip.file(slidePath, xml, { compression: 'DEFLATE' });
  }
  const tmpPath = `${filePath}.agy-tmp-${Date.now()}.pptx`;
  writeFileSync(tmpPath, await zip.generateAsync({ type: 'nodebuffer' }));
  renameSync(tmpPath, filePath);
  return { ok: true, kind: 'ppt', filePath, slides: [...touchedSlides], replaced: totalReplaced };
}

function postLocalRefresh(port, token, filePath) {
  return new Promise((resolvePromise) => {
    const body = JSON.stringify({ token, files: [filePath] });
    const req = httpRequest(
      {
        hostname: '127.0.0.1',
        port,
        path: '/api/refresh',
        method: 'POST',
        headers: {
          'Content-Type': 'application/json',
          'Content-Length': Buffer.byteLength(body),
          'x-agy-token': token,
        },
        timeout: 400,
      },
      (res) => {
        res.resume();
        res.on('end', resolvePromise);
      }
    );
    req.on('error', resolvePromise);
    req.on('timeout', () => { req.destroy(); resolvePromise(); });
    req.end(body);
  });
}

async function triggerImmediateRefresh(filePath) {
  try {
    if (!existsSync(RUNTIME_PATH)) return;
    const rt = JSON.parse(readFileSync(RUNTIME_PATH, 'utf8'));
    if (!rt?.port || !rt?.token) return;
    await postLocalRefresh(Number(rt.port), String(rt.token), filePath);
  } catch {}
}

async function main() {
  const { mode, filePath, opts } = parseArgs(process.argv.slice(2));
  if (!filePath || !existsSync(filePath)) {
    console.error(JSON.stringify({ ok: false, error: `File not found: ${filePath}` }));
    process.exit(1);
  }
  let res;
  if (mode === 'excel') res = await editExcel(filePath, opts);
  else if (mode === 'word') res = await editWord(filePath, opts);
  else if (mode === 'ppt') res = await editPpt(filePath, opts);
  else throw new Error('Usage: office-edit.mjs <excel|word|ppt> <file> ...');

  await triggerImmediateRefresh(filePath);
  console.log(JSON.stringify(res));
}

main().catch((err) => {
  console.error(JSON.stringify({ ok: false, error: err?.message || String(err) }));
  process.exit(1);
});
