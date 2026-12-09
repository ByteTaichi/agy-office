import { execFile } from 'node:child_process';
import { existsSync, mkdirSync, statSync, writeFileSync } from 'node:fs';
import { homedir } from 'node:os';
import { delimiter, dirname, join, resolve } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { promisify } from 'node:util';

const execFileAsync = promisify(execFile);

export const DATA_DIR = join(homedir(), '.gemini', 'antigravity', 'plugin_data', 'agy-office');
export const CACHE_DIR = join(DATA_DIR, 'cache');
export const TMP_DIR = join(DATA_DIR, 'tmp');
export const LO_PROFILE_DIR = join(DATA_DIR, 'lo-profile');
export const FC_CACHE_DIR = join(DATA_DIR, 'fc-cache');
export const FONTS_CONF_PATH = join(DATA_DIR, 'fonts.conf');
export const RUNTIME_PATH = process.env.AGY_OFFICE_RUNTIME_PATH || join(DATA_DIR, 'runtime.json');
export const SELECTIONS_PATH = process.env.AGY_OFFICE_SELECTIONS_PATH || join(DATA_DIR, 'selections.json');

export const EXCEL_EXT_RE = /\.(xlsx|xlsm|xltx|xltm|xls|xlsb|ods|et)$/i;
export const DIRECT_XLSX_RE = /\.(xlsx|xlsm|xltx|xltm)$/i;
export const WORD_EXT_RE = /\.(docx|doc|odt|rtf)$/i;
export const DIRECT_DOCX_RE = /\.docx$/i;
export const PPT_EXT_RE = /\.(pptx|ppt|odp|ppsx|pps)$/i;
export const DIRECT_PPTX_RE = /\.(pptx|ppsx)$/i;
export const OFFICE_EXT_RE = /\.(xlsx|xlsm|xltx|xltm|xls|xlsb|ods|et|docx|doc|odt|rtf|pptx|ppt|odp|ppsx|pps)$/i;

export function ensureDataDirs() {
  mkdirSync(CACHE_DIR, { recursive: true });
  mkdirSync(TMP_DIR, { recursive: true });
  mkdirSync(LO_PROFILE_DIR, { recursive: true });
  mkdirSync(FC_CACHE_DIR, { recursive: true });
}

export function detectDocumentKind(filePath) {
  const clean = String(filePath || '').split(/[?#]/)[0];
  if (EXCEL_EXT_RE.test(clean)) return 'excel';
  if (WORD_EXT_RE.test(clean)) return 'word';
  if (PPT_EXT_RE.test(clean)) return 'ppt';
  return '';
}

export function resolveLocalFilePath(rawUri) {
  let s = String(rawUri || '').trim();
  if (!s) return '';
  s = s.split(/[?#]/)[0];
  if (s.startsWith('file://')) {
    try {
      return fileURLToPath(s);
    } catch {
      s = s.replace(/^file:\/\//i, '');
    }
  }
  try {
    s = decodeURIComponent(s);
  } catch {}
  return resolve(s);
}

function isRegularFile(p) {
  try {
    return existsSync(p) && statSync(p).isFile();
  } catch {
    return false;
  }
}

export function findExecutable(name, extraCandidates = []) {
  const checked = new Set();
  const candidates = [];

  for (const c of extraCandidates) {
    if (c && !checked.has(c)) {
      checked.add(c);
      candidates.push(c);
    }
  }

  const rawPath = process.env.PATH || '';
  const dirs = rawPath.split(delimiter).filter(Boolean);
  const exts = process.platform === 'win32'
    ? (process.env.PATHEXT || '.EXE;.CMD;.BAT;.COM').split(';').filter(Boolean)
    : [''];

  for (const dir of dirs) {
    for (const ext of exts) {
      const hasExt = ext && name.toLowerCase().endsWith(ext.toLowerCase());
      const full = join(dir, hasExt ? name : `${name}${ext}`);
      if (!checked.has(full)) {
        checked.add(full);
        candidates.push(full);
      }
    }
  }

  for (const candidate of candidates) {
    if (isRegularFile(candidate)) {
      return candidate;
    }
  }
  return null;
}

export function detectSoffice() {
  if (process.env.AGY_OFFICE_SOFFICE_BIN !== undefined) {
    const custom = process.env.AGY_OFFICE_SOFFICE_BIN.trim();
    if (!custom) return null;
    return isRegularFile(custom) ? custom : null;
  }
  const extra =
    process.platform === 'darwin'
      ? [
          '/opt/homebrew/bin/soffice',
          '/usr/local/bin/soffice',
          '/Applications/LibreOffice.app/Contents/MacOS/soffice',
        ]
      : process.platform === 'win32'
        ? [
            'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
            'C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe',
          ]
        : ['/usr/bin/soffice', '/usr/local/bin/soffice', '/snap/bin/libreoffice'];
  return findExecutable(process.platform === 'win32' ? 'soffice.exe' : 'soffice', extra);
}

export function detectPdftoppm() {
  if (process.env.AGY_OFFICE_PDFTOPPM_BIN !== undefined) {
    const custom = process.env.AGY_OFFICE_PDFTOPPM_BIN.trim();
    if (!custom) return null;
    return isRegularFile(custom) ? custom : null;
  }
  const extra =
    process.platform === 'darwin'
      ? ['/opt/homebrew/bin/pdftoppm', '/usr/local/bin/pdftoppm']
      : process.platform === 'win32'
        ? []
        : ['/usr/bin/pdftoppm', '/usr/local/bin/pdftoppm'];
  return findExecutable(process.platform === 'win32' ? 'pdftoppm.exe' : 'pdftoppm', extra);
}

export function ensureFontsConf() {
  if (process.platform !== 'darwin') {
    return null;
  }
  ensureDataDirs();
  const mapFont = (from, to) => `  <match target="pattern">
    <test qual="any" name="family"><string>${from}</string></test>
    <edit name="family" mode="assign" binding="strong"><string>${to}</string></edit>
  </match>`;
  const sansMap = [
    '微软雅黑', 'Microsoft YaHei', 'Microsoft YaHei UI', 'Microsoft YaHei Light',
    'PingFang SC', '苹方-简', '苹方', '等线', 'DengXian', '等线 Light',
    '思源黑体', '思源黑体 CN', 'Source Han Sans CN', 'Source Han Sans SC', 'Noto Sans CJK SC', 'Noto Sans SC',
    'STHeiti', '华文黑体', '华文细黑', 'STXihei', '幼圆', 'YouYuan',
  ];
  const heitiMap = ['黑体', 'SimHei', '方正黑体', '方正兰亭黑简体'];
  const serifMap = ['宋体', 'SimSun', 'NSimSun', '新宋体', '仿宋', 'FangSong', 'STFangsong', '华文仿宋', '方正书宋', '思源宋体'];
  const kaiMap = ['楷体', 'KaiTi', 'STKaiti', '华文楷体', '楷体_GB2312'];

  const xml = `<?xml version="1.0"?>
<!DOCTYPE fontconfig SYSTEM "urn:fontconfig:fonts.dtd">
<fontconfig>
  <dir>/System/Library/Fonts</dir>
  <dir>/System/Library/Fonts/Supplemental</dir>
  <dir>/Library/Fonts</dir>
  <dir>${join(homedir(), 'Library', 'Fonts')}</dir>
  <cachedir>${FC_CACHE_DIR}</cachedir>
${sansMap.map((f) => mapFont(f, 'Hiragino Sans GB')).join('\n')}
${heitiMap.map((f) => mapFont(f, 'Heiti SC')).join('\n')}
${serifMap.map((f) => mapFont(f, 'Songti SC')).join('\n')}
${kaiMap.map((f) => mapFont(f, 'Songti SC')).join('\n')}
  <alias>
    <family>sans-serif</family>
    <prefer>
      <family>Hiragino Sans GB</family>
      <family>Heiti SC</family>
      <family>Arial Unicode MS</family>
    </prefer>
  </alias>
  <alias>
    <family>serif</family>
    <prefer>
      <family>Songti SC</family>
      <family>Source Han Serif CN</family>
      <family>Hiragino Sans GB</family>
    </prefer>
  </alias>
</fontconfig>
`;
  writeFileSync(FONTS_CONF_PATH, xml, 'utf8');
  return FONTS_CONF_PATH;
}

export function buildRenderEnv() {
  const env = { ...process.env };
  if (process.platform === 'darwin') {
    if (!existsSync(FONTS_CONF_PATH)) {
      try { ensureFontsConf(); } catch {}
    }
    if (existsSync(FONTS_CONF_PATH)) {
      env.FONTCONFIG_FILE = FONTS_CONF_PATH;
    }
  }
  return env;
}

export async function runLibreOfficeConvert(filePath, outDir, targetFormat, { timeoutMs = 60000 } = {}) {
  const soffice = detectSoffice();
  if (!soffice) {
    throw new Error('未检测到 LibreOffice (soffice)，无法转换该格式或生成打印视图。可前往 https://www.libreoffice.org 安装后重试。');
  }
  ensureDataDirs();
  const profileUri = pathToFileURL(LO_PROFILE_DIR).href;
  await execFileAsync(
    soffice,
    [
      '--headless',
      '--nologo',
      '--nodefault',
      '--norestore',
      `-env:UserInstallation=${profileUri}`,
      '--convert-to',
      targetFormat,
      '--outdir',
      outDir,
      filePath,
    ],
    {
      timeout: timeoutMs,
      maxBuffer: 8 * 1024 * 1024,
      env: buildRenderEnv(),
    }
  );
}

export async function runPdftoppm(pdfPath, outPrefix, { dpi = 160, timeoutMs = 60000 } = {}) {
  const pdftoppm = detectPdftoppm();
  if (!pdftoppm) {
    throw new Error('未检测到 Poppler (pdftoppm)，无法渲染高清页面图片。');
  }
  await execFileAsync(
    pdftoppm,
    ['-png', '-r', String(dpi), pdfPath, outPrefix],
    {
      timeout: timeoutMs,
      maxBuffer: 8 * 1024 * 1024,
      env: buildRenderEnv(),
    }
  );
}

export async function openExternal(filePath) {
  if (process.platform === 'darwin') {
    await execFileAsync('open', [filePath], { timeout: 5000 });
  } else if (process.platform === 'win32') {
    await execFileAsync('cmd', ['/c', 'start', '', filePath], { timeout: 5000 });
  } else {
    await execFileAsync('xdg-open', [filePath], { timeout: 5000 });
  }
}

export async function revealInFileManager(filePath) {
  if (process.platform === 'darwin') {
    await execFileAsync('open', ['-R', filePath], { timeout: 5000 });
  } else if (process.platform === 'win32') {
    await execFileAsync('explorer', [`/select,${filePath}`], { timeout: 5000 });
  } else {
    await execFileAsync('xdg-open', [dirname(filePath)], { timeout: 5000 });
  }
}
