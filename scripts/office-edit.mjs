#!/usr/bin/env node
/**
 * Fast surgical Office editor CLI (Excel / Word / PowerPoint) for human-AI co-editing.
 * Preserves original styles/formatting, runs in ~35-80ms in pure Node.js,
 * and immediately notifies the active AGY Office preview to refresh (bypassing HTTP proxies).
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

function escapeXml(str) {
  return String(str)
    .replaceAll('&', '&amp;')
    .replaceAll('<', '&lt;')
    .replaceAll('>', '&gt;')
    .replaceAll('"', '&quot;')
    .replaceAll("'", '&apos;');
}

function decodeXml(str) {
  return String(str)
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}

function replaceTextInParagraphTag(xml, pTagName, tTagName, oldText, newText) {
  const escOld = escapeXml(oldText);
  const escNew = escapeXml(newText);
  if (xml.includes(`>${escOld}<`)) {
    return { xml: xml.replace(`>${escOld}<`, `>${escNew}<`), count: 1 };
  }
  if (xml.includes(escOld)) {
    return { xml: xml.replace(escOld, escNew), count: 1 };
  }

  const pRe = new RegExp(`<${pTagName}\\b[^>]*>[\\s\\S]*?<\\/${pTagName}>`, 'g');
  const tRe = new RegExp(`(<${tTagName}\\b[^>]*>)([\\s\\S]*?)(<\\/${tTagName}>)`, 'g');
  let replaced = 0;

  const updated = xml.replace(pRe, (pBlock) => {
    if (replaced > 0) return pBlock;
    const runs = [];
    let tm;
    tRe.lastIndex = 0;
    while ((tm = tRe.exec(pBlock)) !== null) {
      runs.push({ open: tm[1], raw: tm[2], decoded: decodeXml(tm[2]), close: tm[3], start: tm.index, end: tm.index + tm[0].length });
    }
    if (!runs.length) return pBlock;
    const full = runs.map((r) => r.decoded).join('');
    const hitIdx = full.indexOf(oldText);
    if (hitIdx < 0) return pBlock;

    const newFull = full.slice(0, hitIdx) + newText + full.slice(hitIdx + oldText.length);
    replaced = 1;
    let out = '';
    let cursor = 0;
    for (let i = 0; i < runs.length; i++) {
      const r = runs[i];
      out += pBlock.slice(cursor, r.start);
      if (i === 0) {
        const openTag = r.open.includes('xml:space=') ? r.open : r.open.replace('>', ' xml:space="preserve">');
        out += `${openTag}${escapeXml(newFull)}${r.close}`;
      } else {
        out += `${r.open}${r.close}`;
      }
      cursor = r.end;
    }
    out += pBlock.slice(cursor);
    return out;
  });

  return { xml: updated, count: replaced };
}

async function editExcel(filePath, opts) {
  const ExcelJS = daemonRequire('exceljs');
  const sheetName = opts.sheet || '';
  const updates = JSON.parse(opts.set || '[]');
  if (!Array.isArray(updates) || !updates.length) throw new Error('--set must be a non-empty JSON array of {ref, v}');

  const wb = new ExcelJS.Workbook();
  await wb.xlsx.readFile(filePath);
  const ws = sheetName ? wb.getWorksheet(sheetName) : wb.worksheets[0];
  if (!ws) throw new Error(`Sheet not found: ${sheetName}`);

  for (const item of updates) {
    const cell = ws.getCell(String(item.ref));
    cell.value = item.f ? { formula: String(item.f).replace(/^=/, ''), result: item.v } : item.v;
  }

  const tmpPath = `${filePath}.agy-tmp-${Date.now()}.xlsx`;
  await wb.xlsx.writeFile(tmpPath);
  renameSync(tmpPath, filePath);
  return { ok: true, kind: 'excel', filePath, sheet: ws.name, updated: updates.length };
}

async function editWord(filePath, opts) {
  const JSZip = daemonRequire('jszip');
  const oldText = String(opts.replace ?? '');
  const newText = String(opts.with ?? '');
  if (!oldText) throw new Error('--replace is required');

  const zip = await JSZip.loadAsync(readFileSync(filePath));
  const docEntry = zip.file('word/document.xml');
  if (!docEntry) throw new Error('Invalid .docx: missing word/document.xml');
  const xml = await docEntry.async('string');

  const { xml: nextXml, count } = replaceTextInParagraphTag(xml, 'w:p', 'w:t', oldText, newText);
  if (!count) throw new Error('Target text not found in document.xml');

  zip.file('word/document.xml', nextXml, { compression: 'DEFLATE' });
  const tmpPath = `${filePath}.agy-tmp-${Date.now()}.docx`;
  // Keep all untouched media/images in their original compressed form (zero re-compression!)
  writeFileSync(tmpPath, await zip.generateAsync({ type: 'nodebuffer' }));
  renameSync(tmpPath, filePath);
  return { ok: true, kind: 'word', filePath, replaced: count };
}

async function editPpt(filePath, opts) {
  const JSZip = daemonRequire('jszip');
  const slideNum = Number(opts.slide);
  const oldText = String(opts.replace ?? '');
  const newText = String(opts.with ?? '');
  if (!Number.isInteger(slideNum) || slideNum < 1) throw new Error('--slide <1-based-number> is required');
  if (!oldText) throw new Error('--replace is required');

  const zip = await JSZip.loadAsync(readFileSync(filePath));
  const slidePath = `ppt/slides/slide${slideNum}.xml`;
  const slideEntry = zip.file(slidePath);
  if (!slideEntry) throw new Error(`Slide XML not found: ${slidePath}`);
  const xml = await slideEntry.async('string');

  const { xml: nextXml, count } = replaceTextInParagraphTag(xml, 'a:p', 'a:t', oldText, newText);
  if (!count) throw new Error(`Target text not found on slide ${slideNum}`);

  zip.file(slidePath, nextXml, { compression: 'DEFLATE' });
  const tmpPath = `${filePath}.agy-tmp-${Date.now()}.pptx`;
  writeFileSync(tmpPath, await zip.generateAsync({ type: 'nodebuffer' }));
  renameSync(tmpPath, filePath);
  return { ok: true, kind: 'ppt', filePath, slide: slideNum, replaced: count };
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
