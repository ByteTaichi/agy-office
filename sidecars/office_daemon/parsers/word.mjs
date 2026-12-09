import { copyFileSync, existsSync, mkdirSync, readdirSync, readFileSync } from 'node:fs';
import { basename, extname, join } from 'node:path';
import JSZip from 'jszip';
import {
  DIRECT_DOCX_RE,
  WORD_EXT_RE,
  detectSoffice,
  runLibreOfficeConvert,
} from '../utils/platform.mjs';

function decodeXmlEntities(str) {
  return String(str || '')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, '&')
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(Number(d)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)));
}

function extractTagText(xmlFragment) {
  // Replace w:tab and w:br with readable spaces/newlines, then collect w:t text runs
  let cleaned = xmlFragment
    .replace(/<w:tab\b[^>]*\/>/g, ' ')
    .replace(/<w:br\b[^>]*\/>/g, '\n')
    .replace(/<w:cr\b[^>]*\/>/g, '\n');

  const out = [];
  const tokenRe = /<w:t\b[^>]*>([\s\S]*?)<\/w:t>|\n/g;
  let m;
  while ((m = tokenRe.exec(cleaned)) !== null) {
    if (m[0] === '\n') {
      out.push('\n');
    } else {
      out.push(decodeXmlEntities(m[1]));
    }
  }
  return out.join('').trim();
}

function detectHeadingLevel(pXml, stylesXml) {
  const pStyleMatch = pXml.match(/<w:pStyle\b[^>]*w:val="([^"]+)"/i);
  if (pStyleMatch) {
    const styleId = pStyleMatch[1];
    const directNum = styleId.match(/^(?:Heading|heading|标题|Title)(\d+)$/i);
    if (directNum) {
      return Math.max(1, Math.min(6, Number(directNum[1])));
    }
    if (/^(?:Title|标题)$/i.test(styleId)) {
      return 1;
    }
    if (stylesXml) {
      const escaped = styleId.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      const styleBlockRe = new RegExp(`<w:style\\b[^>]*w:styleId="${escaped}"[^>]*>([\\s\\S]*?)<\\/w:style>`, 'i');
      const sb = stylesXml.match(styleBlockRe);
      if (sb) {
        const nameMatch = sb[1].match(/<w:name\b[^>]*w:val="([^"]+)"/i);
        if (nameMatch) {
          const hm = nameMatch[1].match(/(?:heading|标题)\s*(\d+)/i);
          if (hm) return Math.max(1, Math.min(6, Number(hm[1])));
          if (/^title$/i.test(nameMatch[1])) return 1;
        }
        const outlineMatch = sb[1].match(/<w:outlineLvl\b[^>]*w:val="(\d+)"/i);
        if (outlineMatch) {
          return Math.max(1, Math.min(6, Number(outlineMatch[1]) + 1));
        }
      }
    }
  }

  const inlineOutline = pXml.match(/<w:outlineLvl\b[^>]*w:val="(\d+)"/i);
  if (inlineOutline) {
    return Math.max(1, Math.min(6, Number(inlineOutline[1]) + 1));
  }
  return 0;
}

function countWords(text) {
  const s = String(text || '').trim();
  if (!s) return 0;
  // Count CJK characters individually + ASCII/Latin word tokens
  const cjkMatches = s.match(/[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]/g);
  const cjkCount = cjkMatches ? cjkMatches.length : 0;
  const nonCjk = s.replace(/[\u4e00-\u9fff\u3400-\u4dbf\uf900-\ufaff]+/g, ' ').trim();
  const wordTokens = nonCjk ? nonCjk.split(/\s+/).filter(Boolean).length : 0;
  return cjkCount + wordTokens;
}

export async function parseWordFile(filePath, entryDir, statInfo) {
  if (!filePath || !WORD_EXT_RE.test(filePath)) {
    throw new Error('不支持的文档格式（支持 .docx / .doc / .odt / .rtf）');
  }

  let docxCachePath = filePath;

  if (!DIRECT_DOCX_RE.test(filePath)) {
    if (!detectSoffice()) {
      throw new Error('该文件为旧版或非 OOXML 文档格式（.doc / .odt / .rtf），需要安装 LibreOffice (soffice) 才能自动转换预览。');
    }
    mkdirSync(entryDir, { recursive: true });
    docxCachePath = join(entryDir, 'source.docx');
    await runLibreOfficeConvert(filePath, entryDir, 'docx');
    const converted = readdirSync(entryDir).find((f) => f.toLowerCase().endsWith('.docx') && f !== 'source.docx');
    if (!converted) {
      throw new Error('LibreOffice 转换为 .docx 失败');
    }
    copyFileSync(join(entryDir, converted), docxCachePath);
  }

  const buf = readFileSync(docxCachePath);
  const zip = await JSZip.loadAsync(buf);

  const docEntry = zip.file('word/document.xml');
  if (!docEntry) {
    throw new Error('无效的 .docx 文档：缺少 word/document.xml');
  }
  const docXml = await docEntry.async('string');
  const stylesXml = zip.file('word/styles.xml') ? await zip.file('word/styles.xml').async('string') : '';

  const tableMatches = docXml.match(/<w:tbl\b/g);
  const tableCount = tableMatches ? tableMatches.length : 0;

  const paragraphs = [];
  const headings = [];
  let totalWords = 0;

  const pRe = /<w:p\b[^>]*>[\s\S]*?<\/w:p>|<w:p\b[^>]*\/>/g;
  let m;
  let pIndex = 0;
  while ((m = pRe.exec(docXml)) !== null) {
    const pXml = m[0];
    const text = extractTagText(pXml);
    const heading = detectHeadingLevel(pXml, stylesXml);
    if (text) {
      pIndex += 1;
      totalWords += countWords(text);
      paragraphs.push({
        index: pIndex,
        text,
        heading,
      });
      if (heading > 0) {
        headings.push({
          level: heading,
          text,
          paragraphIndex: pIndex,
        });
      }
    }
  }

  return {
    ok: true,
    kind: 'word',
    filePath,
    fileName: basename(filePath),
    ext: extname(filePath).toLowerCase().slice(1).toUpperCase(),
    size: statInfo?.size || buf.length,
    mtimeMs: statInfo?.mtimeMs || 0,
    docxCachePath,
    paragraphCount: paragraphs.length,
    tableCount,
    wordCount: totalWords,
    headings,
    paragraphs,
  };
}
