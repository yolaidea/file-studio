import fs from 'node:fs';
import fsp from 'node:fs/promises';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import readline from 'node:readline';
import { spawn } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { z } from 'zod';

let _xlsxMod = null;
async function getXlsx() {
  if (!_xlsxMod) _xlsxMod = await import('xlsx');
  return _xlsxMod;
}

const __dirname = path.dirname(fileURLToPath(import.meta.url));

// ==========================================
// 轻重分离 UI 资源 URI 与路径
// ==========================================
const EDITOR_URI = 'ui://file-studio/editor.html';
const SHEET_URI = 'ui://file-studio/sheet.html';
const OFFICE_URI = 'ui://file-studio/office.html';
const PPT_URI = 'ui://file-studio/ppt.html';
const APP_MIME = 'text/html;profile=mcp-app';

const EDITOR_HTML_PATH =
  process.env.FILE_STUDIO_EDITOR_HTML || path.join(__dirname, 'ui', 'dist-editor.html');
const SHEET_HTML_PATH =
  process.env.FILE_STUDIO_SHEET_HTML || path.join(__dirname, 'ui', 'dist-sheet.html');
const OFFICE_HTML_PATH =
  process.env.FILE_STUDIO_OFFICE_HTML || path.join(__dirname, 'ui', 'dist-office.html');
const PPT_HTML_PATH =
  process.env.FILE_STUDIO_PPT_HTML || path.join(__dirname, 'ui', 'dist-ppt.html');
const ENGINE_PY = path.join(__dirname, 'scripts', 'doc_engine.py');

const MAX_TEXT_BYTES = 8 * 1024 * 1024;
const MAX_IMAGE_BYTES = 15 * 1024 * 1024;
const MAX_RECENT = 40;
const CHUNK_SIZE = 512 * 1024;
const MAX_OUTPUT_BYTES = 200 * 1024;

// ==========================================
// 70+ 支持扩展名分组
// ==========================================
const IMAGE_EXTS = new Set(['.png', '.jpg', '.jpeg', '.gif', '.webp', '.bmp', '.ico']);

const TEXT_EXTS = [
  // Markdown & 文档
  '.md', '.mdx', '.txt', '.log', '.tex',
  // 配置与数据
  '.json', '.jsonc', '.yaml', '.yml', '.toml', '.ini', '.cfg', '.conf', '.env', '.properties',
  '.csv', '.tsv', '.gitignore', '.editorconfig',
  // 编程与脚本
  '.py', '.pyw', '.c', '.h', '.cpp', '.cc', '.cxx', '.hpp', '.hh', '.cs',
  '.java', '.kt', '.go', '.rs', '.js', '.mjs', '.cjs', '.ts', '.tsx', '.jsx',
  '.php', '.rb', '.swift', '.dart', '.lua', '.r', '.m', '.sql',
  '.sh', '.bash', '.zsh', '.ps1', '.bat', '.cmd',
  // 前端与标记
  '.html', '.htm', '.css', '.scss', '.less', '.vue', '.svelte', '.xml', '.svg',
  // 图片预览
  '.png', '.jpg', '.jpeg', '.gif', '.webp', '.bmp', '.ico',
];

const SHEET_EXTS = ['.xlsx', '.xls', '.xlsm', '.ods'];
const OFFICE_EXTS = ['.pdf', '.docx', '.doc', '.rtf', '.odt'];
const PPT_EXTS = ['.pptx', '.ppt', '.odp'];
const OFFICE_INSTANT_EXTS = new Set(['.docx', '.pptx']);
const ALL_DOC_EXTS = new Set([...OFFICE_EXTS, ...PPT_EXTS, ...SHEET_EXTS]);

const IMAGE_MIME_MAP = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.bmp': 'image/bmp',
  '.ico': 'image/x-icon',
};

// ==========================================
// 数据目录与路径
// ==========================================
function parseDataDir() {
  const idx = process.argv.indexOf('--data-dir');
  if (idx >= 0 && process.argv[idx + 1] && !process.argv[idx + 1].includes('${PLUGIN_DATA}')) {
    return path.resolve(process.argv[idx + 1]);
  }
  return path.resolve(
    process.env.FILE_STUDIO_DATA_DIR ||
      path.join(process.env.USERPROFILE || process.env.HOME || __dirname, '.gemini', 'file-studio-data'),
  );
}

const DATA_DIR = parseDataDir();
const CACHE_ROOT = path.join(DATA_DIR, 'cache');
const UPLOADS_DIR = path.join(DATA_DIR, 'uploads');
const RUN_TMP_DIR = path.join(DATA_DIR, 'run_tmp');
const RECENT_PATH = path.join(DATA_DIR, 'recent.json');
const PATH_CACHE_PATH = path.join(DATA_DIR, 'path-cache.json');
const URI_CACHE_PATH = path.join(DATA_DIR, 'uri-path-cache.json');
const SETTINGS_PATH = path.join(DATA_DIR, 'settings.json');
const OFFICE_EDIT_LOG = path.join(DATA_DIR, 'office-edit.log');
const MAX_OFFICE_EDIT_LOG_BYTES = 200 * 1024;

function appendOfficeEditLog(stage, detail = {}) {
  try {
    fs.mkdirSync(DATA_DIR, { recursive: true });
    if (fs.existsSync(OFFICE_EDIT_LOG)) {
      const st = fs.statSync(OFFICE_EDIT_LOG);
      if (st.size > MAX_OFFICE_EDIT_LOG_BYTES) {
        const raw = fs.readFileSync(OFFICE_EDIT_LOG, 'utf8');
        fs.writeFileSync(OFFICE_EDIT_LOG, raw.slice(Math.floor(raw.length / 2)), 'utf8');
      }
    }
    const line = `[${new Date().toISOString()}] [${String(stage || 'event')}] ${JSON.stringify(detail)}\n`;
    fs.appendFileSync(OFFICE_EDIT_LOG, line, 'utf8');
  } catch {
    // 日志异常不得影响主流程
  }
}

const DEFAULT_CONDA_PY = path.join(os.homedir(), 'miniconda3', 'python.exe');
const PYTHON_CMD =
  process.env.FILE_STUDIO_PYTHON ||
  (fs.existsSync(DEFAULT_CONDA_PY)
    ? DEFAULT_CONDA_PY
    : process.platform === 'win32'
      ? 'python'
      : 'python3');

const PYTORCH_PYTHON =
  process.env.FILE_STUDIO_PYTORCH_PYTHON ||
  path.join(os.homedir(), 'miniconda3', 'envs', 'pytorch', 'python.exe');

function ensureDirs() {
  fs.mkdirSync(CACHE_ROOT, { recursive: true });
  fs.mkdirSync(UPLOADS_DIR, { recursive: true });
  fs.mkdirSync(RUN_TMP_DIR, { recursive: true });
}

// ==========================================
// HTML 资源内存缓存 (mtimeMs + size)
// ==========================================
const htmlCache = new Map();
function readHtmlCached(filePath, fallbackHtml) {
  try {
    if (!fs.existsSync(filePath)) return fallbackHtml;
    const stat = fs.statSync(filePath);
    const cached = htmlCache.get(filePath);
    if (cached && cached.mtimeMs === stat.mtimeMs && cached.size === stat.size) {
      return cached.html;
    }
    const html = fs.readFileSync(filePath, 'utf8');
    htmlCache.set(filePath, { mtimeMs: stat.mtimeMs, size: stat.size, html });
    return html;
  } catch {
    return fallbackHtml;
  }
}

// ==========================================
// 通用工具函数
// ==========================================
function resolveUserPath(rawPath) {
  const cleaned = String(rawPath || '').trim().replace(/^["']|["']$/g, '');
  if (!cleaned) return '';
  if (/^file:\/\//i.test(cleaned)) {
    try {
      const u = new URL(cleaned);
      let p = decodeURIComponent(u.pathname);
      if (process.platform === 'win32' && /^\/[a-zA-Z]:/.test(p)) p = p.slice(1);
      return path.resolve(p);
    } catch {
      return path.resolve(cleaned.replace(/^file:\/\/\//i, ''));
    }
  }
  let resolved = cleaned;
  try {
    if (cleaned.includes('%')) {
      const decoded = decodeURIComponent(cleaned);
      if (fs.existsSync(decoded)) resolved = decoded;
    }
  } catch {
    // keep cleaned
  }
  return path.resolve(resolved);
}

function isProbablyBinary(buf) {
  const sampleLen = Math.min(buf.length, 4096);
  for (let i = 0; i < sampleLen; i++) {
    if (buf[i] === 0) return true;
  }
  return false;
}

function detectEol(text) {
  const crlf = (text.match(/\r\n/g) || []).length;
  const lfOnly = (text.match(/(?<!\r)\n/g) || []).length;
  if (crlf === 0 && lfOnly === 0) return 'LF';
  return crlf >= lfOnly ? 'CRLF' : 'LF';
}

function decodeBufferAuto(buf) {
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(buf);
  } catch {
    try {
      return new TextDecoder('gbk').decode(buf);
    } catch {
      return buf.toString('utf8');
    }
  }
}

function sha256NormalizedText(text) {
  return crypto.createHash('sha256').update(text.replace(/\r\n/g, '\n'), 'utf8').digest('hex');
}

function detectKindByExt(ext) {
  const e = (ext || '').toLowerCase();
  if (e === '.pdf') return 'pdf';
  if (['.docx', '.doc', '.rtf', '.odt'].includes(e)) return 'word';
  if (['.pptx', '.ppt', '.odp'].includes(e)) return 'ppt';
  if (SHEET_EXTS.includes(e)) return 'excel';
  if (IMAGE_EXTS.has(e)) return 'image';
  if (e === '.md' || e === '.mdx') return 'markdown';
  if (e === '.html' || e === '.htm') return 'html';
  if (e === '.svg') return 'svg';
  if (e === '.csv' || e === '.tsv') return 'csv';
  return 'text';
}

function atomicWriteJson(targetPath, data) {
  ensureDirs();
  const tmp = `${targetPath}.tmp-${process.pid}`;
  fs.writeFileSync(tmp, JSON.stringify(data, null, 2), 'utf8');
  fs.renameSync(tmp, targetPath);
}

// ==========================================
// 统一最近记录 / 设置 / 路径缓存
// ==========================================
function loadSettings() {
  try {
    if (fs.existsSync(SETTINGS_PATH)) {
      const parsed = JSON.parse(fs.readFileSync(SETTINGS_PATH, 'utf8'));
      if (parsed && typeof parsed === 'object') {
        return { searchRoots: Array.isArray(parsed.searchRoots) ? parsed.searchRoots : [] };
      }
    }
  } catch {
    // ignore
  }
  return { searchRoots: [] };
}

function saveSettings(settings) {
  atomicWriteJson(SETTINGS_PATH, settings);
}

function loadRecent() {
  try {
    if (fs.existsSync(RECENT_PATH)) {
      const parsed = JSON.parse(fs.readFileSync(RECENT_PATH, 'utf8'));
      if (Array.isArray(parsed)) return parsed;
    }
  } catch {
    // ignore
  }
  return [];
}

function getRecentWithStatus() {
  return loadRecent().map((item) => ({
    ...item,
    exists: Boolean(item.path && fs.existsSync(item.path)),
  }));
}

function recordRecent({ filePath, name, ext, kind, size = 0, pageCount = 0, docId = null }) {
  if (!filePath) return;
  const abs = path.resolve(filePath);
  const low = abs.toLowerCase();
  const next = loadRecent().filter((item) => item && String(item.path || '').toLowerCase() !== low);
  next.unshift({
    path: abs,
    filePath: abs,
    name: name || path.basename(abs),
    fileName: name || path.basename(abs),
    ext: (ext || path.extname(abs)).toLowerCase(),
    kind: kind || detectKindByExt(ext || path.extname(abs)),
    fileType: kind || detectKindByExt(ext || path.extname(abs)),
    size: typeof size === 'number' ? size : 0,
    sizeBytes: typeof size === 'number' ? size : 0,
    pageCount: pageCount || 0,
    docId: docId || undefined,
    openedAt: new Date().toISOString(),
  });
  atomicWriteJson(RECENT_PATH, next.slice(0, MAX_RECENT));
  rememberPathCache(abs);
}

let pathCacheMem = null;
function loadPathCache() {
  if (pathCacheMem) return pathCacheMem;
  try {
    if (fs.existsSync(PATH_CACHE_PATH)) {
      const parsed = JSON.parse(fs.readFileSync(PATH_CACHE_PATH, 'utf8'));
      if (parsed && typeof parsed === 'object') {
        pathCacheMem = parsed;
        return pathCacheMem;
      }
    }
  } catch {
    // ignore
  }
  pathCacheMem = {};
  return pathCacheMem;
}

function rememberPathCache(absPath) {
  try {
    const cache = loadPathCache();
    const key = path.basename(absPath).toLowerCase();
    const arr = Array.isArray(cache[key]) ? cache[key] : [];
    const low = absPath.toLowerCase();
    const next = [absPath, ...arr.filter((p) => String(p).toLowerCase() !== low)].slice(0, 8);
    cache[key] = next;
    atomicWriteJson(PATH_CACHE_PATH, cache);
  } catch {
    // ignore
  }
}

let uriCacheMem = null;
function loadUriCache() {
  if (uriCacheMem) return uriCacheMem;
  try {
    if (fs.existsSync(URI_CACHE_PATH)) {
      const parsed = JSON.parse(fs.readFileSync(URI_CACHE_PATH, 'utf8'));
      if (parsed && typeof parsed === 'object') {
        uriCacheMem = parsed;
        return uriCacheMem;
      }
    }
  } catch {
    // ignore
  }
  uriCacheMem = {};
  return uriCacheMem;
}

function rememberUriCache(resourceUri, absPath) {
  const uri = String(resourceUri || '').trim();
  if (!uri || !absPath) return;
  try {
    const cache = loadUriCache();
    delete cache[uri];
    cache[uri] = { path: path.resolve(absPath), updatedAt: Date.now() };
    const keys = Object.keys(cache);
    if (keys.length > 500) {
      for (const oldKey of keys.slice(0, keys.length - 500)) {
        delete cache[oldKey];
      }
    }
    atomicWriteJson(URI_CACHE_PATH, cache);
  } catch {
    // ignore
  }
}

// ==========================================
// 异步非阻塞路径定位 + SHA-256 精确匹配
// ==========================================
const SKIP_DIR_NAMES = new Set([
  'node_modules', '.git', '.svn', '.hg', '$recycle.bin', 'system volume information',
  'windows', 'program files', 'program files (x86)', 'programdata', 'appdata',
  'perflogs', 'recovery', '__pycache__', '.venv', 'venv', 'anaconda3', 'miniconda3',
  '.cache', 'dist', 'build', 'target',
]);

const ALLOWED_DOT_DIRS = new Set(['.gemini', '.agents']);

function getDefaultDriveRoots() {
  if (process.platform !== 'win32') return [];
  const drives = [];
  for (const letter of ['D', 'E', 'F', 'G', 'H']) {
    const root = `${letter}:\\`;
    try {
      if (fs.existsSync(root)) drives.push(root);
    } catch {
      // ignore
    }
  }
  return drives;
}

async function computeFileHashInfo(absPath) {
  const st = await fsp.stat(absPath);
  if (!st.isFile()) return null;
  const info = {
    path: absPath,
    filePath: absPath,
    name: path.basename(absPath),
    fileName: path.basename(absPath),
    sizeBytes: st.size,
    size: st.size,
    mtimeMs: st.mtimeMs,
    sha256: null,
    eol: 'LF',
    hasBom: false,
    encoding: 'UTF-8',
  };
  if (st.size <= MAX_TEXT_BYTES) {
    const buf = await fsp.readFile(absPath);
    if (!isProbablyBinary(buf)) {
      const hasBom = buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf;
      const rawText = decodeBufferAuto(hasBom ? buf.subarray(3) : buf);
      info.hasBom = hasBom;
      info.encoding = hasBom ? 'UTF-8 BOM' : 'UTF-8';
      info.eol = detectEol(rawText);
      info.sha256 = sha256NormalizedText(rawText);
    }
  }
  return info;
}

async function locateAndMatchAsync({ fileName, resourceUri = null, sha256 = null, sizeBytes = null, timeBudgetMs = 150, maxMatches = 16 }) {
  const t0 = Date.now();
  const cleanName = path.basename(String(fileName || '').trim());
  if (!cleanName) {
    return { ok: true, fileName: '', exactMatches: [], nameMatches: [], cacheHit: false, uriCacheHit: false, elapsedMs: 0 };
  }
  const targetLow = cleanName.toLowerCase();
  const exactMatches = [];
  const nameMatches = [];
  const seenFiles = new Set();

  const tryCandidate = async (fp) => {
    const low = path.resolve(fp).toLowerCase();
    if (seenFiles.has(low)) return false;
    seenFiles.add(low);
    try {
      const info = await computeFileHashInfo(fp);
      if (!info) return false;
      nameMatches.push(info);
      if (sha256 && info.sha256 === sha256) {
        exactMatches.push(info);
        rememberPathCache(info.path);
        if (resourceUri) rememberUriCache(resourceUri, info.path);
        return true;
      }
      if (!sha256 && typeof sizeBytes === 'number' && info.sizeBytes === sizeBytes) {
        exactMatches.push(info);
        rememberPathCache(info.path);
        if (resourceUri) rememberUriCache(resourceUri, info.path);
        return true;
      }
    } catch {
      // ignore
    }
    return false;
  };

  // Priority -1: resourceUri -> 绝对路径持久缓存直达（<10ms 秒回）
  const cleanUri = String(resourceUri || '').trim();
  if (cleanUri) {
    const uriEntry = loadUriCache()[cleanUri];
    const uriPath = typeof uriEntry === 'string' ? uriEntry : uriEntry?.path;
    if (uriPath && fs.existsSync(uriPath)) {
      const matched = await tryCandidate(uriPath);
      if (matched || (!sha256 && typeof sizeBytes !== 'number' && nameMatches.length === 1)) {
        return {
          ok: true,
          fileName: cleanName,
          exactMatches,
          nameMatches,
          cacheHit: true,
          uriCacheHit: true,
          elapsedMs: Date.now() - t0,
        };
      }
    }
  }

  // Priority 0: 持久化路径缓存命中（<10ms 秒回）
  const pathCache = loadPathCache();
  const cachedPaths = Array.isArray(pathCache[targetLow]) ? pathCache[targetLow] : [];
  for (const cp of cachedPaths) {
    if (fs.existsSync(cp)) {
      const matched = await tryCandidate(cp);
      if (matched && (sha256 || typeof sizeBytes === 'number')) {
        return {
          ok: true,
          fileName: cleanName,
          exactMatches,
          nameMatches,
          cacheHit: true,
          uriCacheHit: false,
          elapsedMs: Date.now() - t0,
        };
      }
    }
  }

  // Priority 1~5: 异步 BFS（不堵主线程事件循环）
  const deadline = t0 + timeBudgetMs;
  const dataDirLow = path.resolve(DATA_DIR).toLowerCase();
  const seenDirs = new Set();
  const queue = [];

  const enqueue = (dirPath, maxDepth) => {
    if (!dirPath) return;
    let resolved;
    try {
      resolved = path.resolve(dirPath);
    } catch {
      return;
    }
    const low = resolved.toLowerCase();
    if (seenDirs.has(low) || low === dataDirLow || low.startsWith(dataDirLow + path.sep)) return;
    if (!fs.existsSync(resolved)) return;
    seenDirs.add(low);
    queue.push({ dir: resolved, depth: 0, maxDepth });
  };

  // Priority 1: 用户自定义搜索目录
  for (const r of loadSettings().searchRoots) enqueue(r, 5);

  // Priority 2: 最近打开文件所在目录与父目录
  for (const h of loadRecent().slice(0, 15)) {
    const p = h?.path || h?.filePath;
    if (!p) continue;
    const parent = path.dirname(p);
    enqueue(parent, 2);
    enqueue(path.dirname(parent), 2);
  }

  // Priority 3: 当前工作目录
  enqueue(process.cwd(), 4);

  // Priority 4: 常见本机开发目录与用户目录（包含 .gemini 白名单）
  const home = process.env.USERPROFILE || process.env.HOME || '';
  if (home) {
    enqueue(path.join(home, 'python__work'), 5);
    enqueue(path.join(home, 'WorkBuddy'), 4);
    enqueue(path.join(home, '.gemini', 'config'), 4);
    enqueue(path.join(home, '.gemini', 'antigravity', 'scratch'), 4);
    for (const sub of ['Desktop', 'Documents', 'Downloads']) {
      enqueue(path.join(home, sub), 4);
    }
  }

  // Priority 5: 非系统盘浅层
  for (const drv of getDefaultDriveRoots()) enqueue(drv, 3);

  let head = 0;
  let firstExactDeadline = null;
  while (head < queue.length && Date.now() < deadline && nameMatches.length < maxMatches) {
    if (firstExactDeadline && Date.now() >= firstExactDeadline) break;
    const { dir, depth, maxDepth } = queue[head++];
    let entries;
    try {
      entries = await fsp.readdir(dir, { withFileTypes: true });
    } catch {
      continue;
    }

    for (const ent of entries) {
      if (Date.now() >= deadline) break;
      if (firstExactDeadline && Date.now() >= firstExactDeadline) break;
      const nameLow = ent.name.toLowerCase();
      const fullPath = path.join(dir, ent.name);

      if (ent.isFile()) {
        if (nameLow === targetLow) {
          const hit = await tryCandidate(fullPath);
          if (hit && sha256 && !firstExactDeadline) {
            firstExactDeadline = Date.now() + 80;
          }
        }
      } else if (ent.isDirectory() && depth < maxDepth) {
        if (SKIP_DIR_NAMES.has(nameLow)) continue;
        if (ent.name.startsWith('.') && !ALLOWED_DOT_DIRS.has(nameLow)) continue;
        const low = fullPath.toLowerCase();
        if (seenDirs.has(low) || low === dataDirLow || low.startsWith(dataDirLow + path.sep)) continue;
        seenDirs.add(low);
        queue.push({ dir: fullPath, depth: depth + 1, maxDepth });
      }
    }
  }

  nameMatches.sort((a, b) => (b.mtimeMs || 0) - (a.mtimeMs || 0));
  exactMatches.sort((a, b) => (b.mtimeMs || 0) - (a.mtimeMs || 0));
  return {
    ok: true,
    fileName: cleanName,
    exactMatches,
    nameMatches,
    cacheHit: false,
    elapsedMs: Date.now() - t0,
  };
}

// ==========================================
// 常驻 Python Worker（避免每次 import fitz 冷启动）
// ==========================================
const WORKER_IDLE_MS = Math.max(0, Number(process.env.FILE_STUDIO_WORKER_IDLE_MS || 0) || 0);

class PythonWorker {
  constructor() {
    this.proc = null;
    this.rl = null;
    this.readyPromise = null;
    this.pending = new Map();
    this.nextId = 1;
    this.idleTimer = null;
    this.pid = null;
    this.isReady = false;
    this.bootMs = null;
  }

  getStatus() {
    return {
      ready: Boolean(this.isReady && this.proc),
      pid: this.pid,
      pending: this.pending.size,
      idleMs: WORKER_IDLE_MS,
      bootMs: this.bootMs,
    };
  }

  _resetIdleTimer() {
    if (this.idleTimer) clearTimeout(this.idleTimer);
    if (WORKER_IDLE_MS <= 0) return;
    this.idleTimer = setTimeout(() => {
      if (this.pending.size === 0) this.stop();
    }, WORKER_IDLE_MS);
    this.idleTimer.unref?.();
  }

  _failAll(err) {
    for (const [, entry] of this.pending) {
      clearTimeout(entry.timer);
      entry.reject(err);
    }
    this.pending.clear();
  }

  ensureStarted() {
    if (this.proc && this.readyPromise) return this.readyPromise;
    const tBoot0 = Date.now();
    this.readyPromise = new Promise((resolve, reject) => {
      let settled = false;
      const proc = spawn(PYTHON_CMD, [ENGINE_PY, '--daemon'], {
        stdio: ['pipe', 'pipe', 'pipe'],
        windowsHide: true,
        env: {
          ...process.env,
          PYTHONIOENCODING: 'utf-8',
          PYTHONUTF8: '1',
        },
      });
      this.proc = proc;
      this.pid = proc.pid;

      const rl = readline.createInterface({ input: proc.stdout });
      this.rl = rl;

      let stderrBuf = '';
      proc.stderr.on('data', (chunk) => {
        stderrBuf = (stderrBuf + chunk.toString('utf8')).slice(-2000);
      });

      const bootTimer = setTimeout(() => {
        if (!settled) {
          settled = true;
          this.stop();
          reject(new Error(`Python Worker 启动超时: ${stderrBuf}`));
        }
      }, 30000);

      rl.on('line', (line) => {
        const trimmed = line.trim();
        if (!trimmed) return;
        let msg;
        try {
          msg = JSON.parse(trimmed);
        } catch {
          return;
        }
        if (msg.ready) {
          this.pid = msg.pid || proc.pid;
          this.isReady = true;
          this.bootMs = Date.now() - tBoot0;
          if (!settled) {
            settled = true;
            clearTimeout(bootTimer);
            resolve(true);
          }
          return;
        }
        const entry = this.pending.get(msg.id);
        if (entry) {
          this.pending.delete(msg.id);
          clearTimeout(entry.timer);
          entry.resolve(msg.result);
        }
      });

      proc.on('error', (err) => {
        clearTimeout(bootTimer);
        if (!settled) {
          settled = true;
          reject(err);
        }
        this._cleanup();
        this._failAll(err);
      });

      proc.on('exit', (code) => {
        clearTimeout(bootTimer);
        const err = new Error(`Python Worker 已退出 (code=${code}) ${stderrBuf ? '| ' + stderrBuf : ''}`);
        if (!settled) {
          settled = true;
          reject(err);
        }
        this._cleanup();
        this._failAll(err);
      });
    });
    return this.readyPromise;
  }

  _cleanup() {
    if (this.idleTimer) {
      clearTimeout(this.idleTimer);
      this.idleTimer = null;
    }
    if (this.rl) {
      try { this.rl.close(); } catch {}
      this.rl = null;
    }
    this.proc = null;
    this.readyPromise = null;
    this.pid = null;
    this.isReady = false;
  }

  stop() {
    const p = this.proc;
    this._cleanup();
    if (p) {
      try { p.stdin.write(JSON.stringify({ id: 0, args: ['quit'] }) + '\n'); } catch {}
      setTimeout(() => {
        try { p.kill(); } catch {}
      }, 300).unref?.();
    }
  }

  async run(args, timeoutMs = 120000) {
    ensureDirs();
    await this.ensureStarted();
    this._resetIdleTimer();
    const id = this.nextId++;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(id);
        reject(new Error(`引擎命令超时 (${timeoutMs} ms): ${args[0]}`));
      }, timeoutMs);
      this.pending.set(id, { resolve, reject, timer });
      try {
        this.proc.stdin.write(JSON.stringify({ id, args }) + '\n');
      } catch (err) {
        clearTimeout(timer);
        this.pending.delete(id);
        reject(err);
      }
    });
  }
}

const pyWorker = new PythonWorker();
process.on('exit', () => pyWorker.stop());

// ==========================================
// 常驻文档池（file_id 复用）与渲染页内存 LRU 缓存
// ==========================================
const DOC_POOL_MAX = 64;
const PAGE_CACHE_MAX_BYTES = 128 * 1024 * 1024;
const docPoolByPath = new Map(); // lowPath -> { fileId, docId, path, sizeBytes, mtimeMs, meta, updatedAt }
const docPoolById = new Map();   // fileId -> entry
const pageRenderCache = new Map(); // `${docId}:${page}:${quality}` -> { res, bytes }
let pageRenderCacheBytes = 0;

function getPoolEntryByPath(resolvedPath) {
  const key = path.resolve(resolvedPath).toLowerCase();
  const entry = docPoolByPath.get(key);
  if (!entry) return null;
  try {
    const st = fs.statSync(entry.path);
    if (!st.isFile()) return null;
    const mtimeMs = Math.round(st.mtimeMs);
    if (st.size === entry.sizeBytes && mtimeMs === entry.mtimeMs && (!entry.meta?.pdfPath || fs.existsSync(entry.meta.pdfPath))) {
      // LRU refresh
      docPoolByPath.delete(key);
      entry.updatedAt = Date.now();
      docPoolByPath.set(key, entry);
      return entry;
    }
  } catch {
    // ignore
  }
  invalidatePoolByPath(entry.path);
  return null;
}

function putPoolEntry(resolvedPath, meta) {
  const abs = path.resolve(resolvedPath);
  const key = abs.toLowerCase();
  let sizeBytes = meta.sizeBytes || 0;
  let mtimeMs = meta.mtimeMs || 0;
  try {
    const st = fs.statSync(abs);
    sizeBytes = st.size;
    mtimeMs = Math.round(st.mtimeMs);
  } catch {
    // ignore
  }
  const existing = docPoolByPath.get(key);
  const fileId = existing?.fileId || crypto.randomUUID();
  const entry = { fileId, docId: meta.docId, path: abs, sizeBytes, mtimeMs, meta, updatedAt: Date.now() };
  if (existing) docPoolByPath.delete(key);
  docPoolByPath.set(key, entry);
  docPoolById.set(fileId, entry);
  while (docPoolByPath.size > DOC_POOL_MAX) {
    const oldestKey = docPoolByPath.keys().next().value;
    const oldest = docPoolByPath.get(oldestKey);
    docPoolByPath.delete(oldestKey);
    if (oldest) {
      docPoolById.delete(oldest.fileId);
      invalidatePageRenderByDocId(oldest.docId);
    }
  }
  return entry;
}

function invalidatePageRenderByDocId(docId) {
  if (!docId) return;
  const prefix = `${docId}:`;
  for (const [k, v] of pageRenderCache.entries()) {
    if (k.startsWith(prefix)) {
      pageRenderCacheBytes -= v.bytes || 0;
      pageRenderCache.delete(k);
    }
  }
  if (pageRenderCacheBytes < 0) pageRenderCacheBytes = 0;
}

function invalidatePoolByPath(resolvedPath) {
  if (!resolvedPath) return;
  const key = path.resolve(resolvedPath).toLowerCase();
  const entry = docPoolByPath.get(key);
  if (entry) {
    docPoolByPath.delete(key);
    docPoolById.delete(entry.fileId);
    invalidatePageRenderByDocId(entry.docId);
  }
}

function getPageRenderCached(docId, page, quality) {
  const k = `${docId}:${page}:${quality}`;
  const hit = pageRenderCache.get(k);
  if (!hit) return null;
  pageRenderCache.delete(k);
  pageRenderCache.set(k, hit);
  return hit.res;
}

function putPageRenderCached(docId, page, quality, res) {
  if (!res?.ok || !res.dataUrl) return;
  const k = `${docId}:${page}:${quality}`;
  const bytes = Buffer.byteLength(res.dataUrl, 'utf8');
  if (bytes > PAGE_CACHE_MAX_BYTES / 2) return;
  const prev = pageRenderCache.get(k);
  if (prev) {
    pageRenderCacheBytes -= prev.bytes || 0;
    pageRenderCache.delete(k);
  }
  while (pageRenderCacheBytes + bytes > PAGE_CACHE_MAX_BYTES && pageRenderCache.size > 0) {
    const oldestKey = pageRenderCache.keys().next().value;
    const oldest = pageRenderCache.get(oldestKey);
    pageRenderCache.delete(oldestKey);
    pageRenderCacheBytes -= oldest?.bytes || 0;
  }
  pageRenderCache.set(k, { res, bytes });
  pageRenderCacheBytes += bytes;
}

// ==========================================
// 文本 / 图片读写
// ==========================================
function readTextOrImageFile(rawPath) {
  const abs = resolveUserPath(rawPath);
  if (!abs) return { ok: false, error: '文件路径为空' };
  if (!fs.existsSync(abs)) return { ok: false, error: `文件不存在：${abs}` };
  const stat = fs.statSync(abs);
  if (!stat.isFile()) return { ok: false, error: `不是普通文件：${abs}` };
  const ext = path.extname(abs).toLowerCase();
  const kind = detectKindByExt(ext);

  if (IMAGE_EXTS.has(ext)) {
    if (stat.size > MAX_IMAGE_BYTES) {
      return { ok: false, error: `图片过大（${(stat.size / 1024 / 1024).toFixed(2)} MB），上限 15 MB` };
    }
    const buf = fs.readFileSync(abs);
    const mime = IMAGE_MIME_MAP[ext] || 'image/png';
    recordRecent({ filePath: abs, name: path.basename(abs), ext, kind: 'image', size: stat.size });
    return {
      ok: true,
      kind: 'image',
      ext,
      path: abs,
      name: path.basename(abs),
      size: stat.size,
      mtimeMs: stat.mtimeMs,
      mimeType: mime,
      dataUrl: `data:${mime};base64,${buf.toString('base64')}`,
    };
  }

  if (stat.size > MAX_TEXT_BYTES) {
    return {
      ok: false,
      error: `文件过大（${(stat.size / 1024 / 1024).toFixed(2)} MB），上限 8 MB`,
    };
  }
  const buf = fs.readFileSync(abs);
  if (isProbablyBinary(buf)) {
    return { ok: false, error: '检测到二进制文件（含 NUL 字节），为防损坏已拒绝以文本打开' };
  }
  const hasBom = buf.length >= 3 && buf[0] === 0xef && buf[1] === 0xbb && buf[2] === 0xbf;
  const rawText = decodeBufferAuto(hasBom ? buf.subarray(3) : buf);
  const eol = detectEol(rawText);
  const content = rawText.replace(/\r\n/g, '\n');
  recordRecent({ filePath: abs, name: path.basename(abs), ext, kind, size: stat.size });
  return {
    ok: true,
    kind,
    ext,
    path: abs,
    name: path.basename(abs),
    content,
    size: stat.size,
    mtimeMs: stat.mtimeMs,
    eol,
    hasBom,
    encoding: hasBom ? 'UTF-8 BOM' : 'UTF-8',
  };
}

function writeTextFile({ filePath, content, expectedMtimeMs, force, eol, hasBom }) {
  const abs = resolveUserPath(filePath);
  if (!abs) return { ok: false, error: '文件路径为空' };
  if (typeof content !== 'string') return { ok: false, error: '内容必须是字符串' };
  const outBytes = Buffer.byteLength(content, 'utf8');
  if (outBytes > MAX_TEXT_BYTES) {
    return { ok: false, error: `内容过大（${(outBytes / 1024 / 1024).toFixed(2)} MB），上限 8 MB` };
  }

  if (fs.existsSync(abs)) {
    const stat = fs.statSync(abs);
    if (!stat.isFile()) return { ok: false, error: `目标不是普通文件：${abs}` };
    if (!force && typeof expectedMtimeMs === 'number' && expectedMtimeMs > 0 && Math.abs(stat.mtimeMs - expectedMtimeMs) > 5) {
      return {
        ok: false,
        conflict: true,
        diskMtimeMs: stat.mtimeMs,
        error: '检测到文件在外部被修改。请重新加载或点击“强制覆盖”。',
      };
    }
  } else {
    fs.mkdirSync(path.dirname(abs), { recursive: true });
  }

  const normalized = content.replace(/\r\n/g, '\n');
  const finalStr = eol === 'CRLF' ? normalized.replace(/\n/g, '\r\n') : normalized;
  const bodyBuf = Buffer.from(finalStr, 'utf8');
  const finalBuf = hasBom ? Buffer.concat([Buffer.from([0xef, 0xbb, 0xbf]), bodyBuf]) : bodyBuf;

  const tmp = `${abs}.fs-tmp-${process.pid}-${Date.now()}`;
  try {
    fs.writeFileSync(tmp, finalBuf);
    fs.renameSync(tmp, abs);
  } catch (err) {
    try { if (fs.existsSync(tmp)) fs.unlinkSync(tmp); } catch {}
    return { ok: false, error: `保存失败：${err.message}` };
  }

  const nextStat = fs.statSync(abs);
  const ext = path.extname(abs).toLowerCase();
  recordRecent({ filePath: abs, name: path.basename(abs), ext, kind: detectKindByExt(ext), size: nextStat.size });
  return {
    ok: true,
    path: abs,
    name: path.basename(abs),
    size: nextStat.size,
    mtimeMs: nextStat.mtimeMs,
    savedAt: Date.now(),
  };
}

// ==========================================
// Excel 表格读写 (XLSX / XLS / XLSM / ODS)
// ==========================================
async function readSheetFile(rawPath) {
  const abs = resolveUserPath(rawPath);
  if (!abs) return { ok: false, error: '文件路径为空' };
  if (!fs.existsSync(abs)) return { ok: false, error: `文件不存在：${abs}` };
  const stat = fs.statSync(abs);
  if (!stat.isFile()) return { ok: false, error: `不是普通文件：${abs}` };
  try {
    const XLSX = await getXlsx();
    const wb = XLSX.read(fs.readFileSync(abs), { type: 'buffer', cellDates: false });
    const sheetNames = wb.SheetNames.length > 0 ? wb.SheetNames : ['Sheet1'];
    const sheets = {};
    const truncated = {};
    for (const name of sheetNames) {
      const ws = wb.Sheets[name];
      if (!ws) {
        sheets[name] = [['']];
        continue;
      }
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', blankrows: true });
      const MAX_ROWS = 500;
      const MAX_COLS = 60;
      if (rows.length > MAX_ROWS) {
        truncated[name] = { totalRows: rows.length, shownRows: MAX_ROWS };
      }
      const sliced = rows.slice(0, MAX_ROWS).map((r) => {
        const arr = Array.isArray(r) ? r : [];
        return arr.slice(0, MAX_COLS).map((v) => (v === null || v === undefined ? '' : String(v)));
      });
      sheets[name] = sliced.length > 0 ? sliced : [['']];
    }
    const ext = path.extname(abs).toLowerCase();
    recordRecent({ filePath: abs, name: path.basename(abs), ext, kind: 'excel', size: stat.size });
    return {
      ok: true,
      path: abs,
      name: path.basename(abs),
      ext,
      size: stat.size,
      mtimeMs: stat.mtimeMs,
      sheetNames,
      sheets,
      truncated,
    };
  } catch (err) {
    return { ok: false, error: `读取表格失败：${err.message}` };
  }
}

async function saveSheetFile({ filePath, sheets, expectedMtimeMs, force }) {
  const XLSX = await getXlsx();
  const abs = resolveUserPath(filePath);
  if (!abs) return { ok: false, error: '文件路径为空' };
  if (!sheets || typeof sheets !== 'object') return { ok: false, error: '无效的表格数据' };

  if (fs.existsSync(abs)) {
    const stat = fs.statSync(abs);
    if (!force && typeof expectedMtimeMs === 'number' && expectedMtimeMs > 0 && Math.abs(stat.mtimeMs - expectedMtimeMs) > 5) {
      return {
        ok: false,
        conflict: true,
        diskMtimeMs: stat.mtimeMs,
        error: '表格在外部被修改，请重新加载或点击“强制覆盖”。',
      };
    }
  } else {
    fs.mkdirSync(path.dirname(abs), { recursive: true });
  }

  let wb;
  try {
    wb = fs.existsSync(abs) ? XLSX.read(fs.readFileSync(abs), { type: 'buffer' }) : XLSX.utils.book_new();
  } catch {
    wb = XLSX.utils.book_new();
  }

  for (const [sheetName, rows] of Object.entries(sheets)) {
    if (!Array.isArray(rows)) continue;
    let ws = wb.Sheets[sheetName];
    if (!ws) {
      ws = XLSX.utils.aoa_to_sheet(rows);
      XLSX.utils.book_append_sheet(wb, ws, sheetName);
    } else {
      // 逐单元格更新，尽量保留原工作簿中其他未编辑区域与 Sheet 结构
      let maxR = 0;
      let maxC = 0;
      for (let r = 0; r < rows.length; r++) {
        const row = Array.isArray(rows[r]) ? rows[r] : [];
        if (r > maxR) maxR = r;
        for (let c = 0; c < row.length; c++) {
          if (c > maxC) maxC = c;
          const addr = XLSX.utils.encode_cell({ r, c });
          const raw = row[c] === null || row[c] === undefined ? '' : String(row[c]);
          if (raw === '') {
            if (ws[addr]) delete ws[addr];
          } else {
            const num = raw.trim() !== '' && !/^0\d+/.test(raw.trim()) ? Number(raw) : NaN;
            if (Number.isFinite(num) && String(num) === raw.trim()) {
              ws[addr] = { t: 'n', v: num };
            } else {
              ws[addr] = { t: 's', v: raw };
            }
          }
        }
      }
      const prevRange = ws['!ref'] ? XLSX.utils.decode_range(ws['!ref']) : { s: { r: 0, c: 0 }, e: { r: 0, c: 0 } };
      ws['!ref'] = XLSX.utils.encode_range({
        s: { r: 0, c: 0 },
        e: { r: Math.max(prevRange.e.r, maxR), c: Math.max(prevRange.e.c, maxC) },
      });
    }
  }

  const ext = path.extname(abs).toLowerCase();
  const bookType = ext === '.xls' ? 'xls' : ext === '.ods' ? 'ods' : 'xlsx';
  const tmp = `${abs}.fs-tmp-${process.pid}-${Date.now()}${ext || '.xlsx'}`;
  try {
    const outBuf = XLSX.write(wb, { type: 'buffer', bookType });
    fs.writeFileSync(tmp, outBuf);
    fs.renameSync(tmp, abs);
  } catch (err) {
    try { if (fs.existsSync(tmp)) fs.unlinkSync(tmp); } catch {}
    return { ok: false, error: `保存表格失败：${err.message}` };
  }

  const nextStat = fs.statSync(abs);
  recordRecent({ filePath: abs, name: path.basename(abs), ext, kind: 'excel', size: nextStat.size });
  return {
    ok: true,
    path: abs,
    name: path.basename(abs),
    size: nextStat.size,
    mtimeMs: nextStat.mtimeMs,
    savedAt: Date.now(),
  };
}

// ==========================================
// 本机代码运行器 (Python / C / C++ / Node / PowerShell)
// ==========================================
const activeRuns = new Map();

let cachedRuntimes = null;
function detectRuntimes() {
  if (cachedRuntimes) return cachedRuntimes;
  const candidates = [
    {
      id: 'python-base',
      label: 'Python (base)',
      cmd: PYTHON_CMD,
      exts: ['.py', '.pyw'],
      kind: 'python',
    },
    {
      id: 'python-pytorch',
      label: 'Python (PyTorch)',
      cmd: PYTORCH_PYTHON,
      exts: ['.py', '.pyw'],
      kind: 'python',
    },
    {
      id: 'gcc',
      label: 'C (GCC)',
      cmd: 'C:\\mingw64\\bin\\gcc.exe',
      exts: ['.c'],
      kind: 'c',
    },
    {
      id: 'g++',
      label: 'C++ (G++)',
      cmd: 'C:\\mingw64\\bin\\g++.exe',
      exts: ['.cpp', '.cc', '.cxx'],
      kind: 'cpp',
    },
    {
      id: 'node',
      label: 'Node.js',
      cmd: process.execPath,
      exts: ['.js', '.mjs', '.cjs'],
      kind: 'node',
    },
    {
      id: 'powershell',
      label: 'PowerShell',
      cmd: process.platform === 'win32' ? 'powershell.exe' : 'pwsh',
      exts: ['.ps1'],
      kind: 'ps1',
    },
  ];
  cachedRuntimes = candidates.map((c) => {
    let available = false;
    if (c.id === 'powershell' && process.platform === 'win32') {
      available = true;
    } else if (path.isAbsolute(c.cmd)) {
      available = fs.existsSync(c.cmd);
    } else {
      available = true;
    }
    return { ...c, available };
  });
  return cachedRuntimes;
}

function killProcessTree(pid) {
  if (!pid) return;
  try {
    if (process.platform === 'win32') {
      spawn('taskkill', ['/T', '/F', '/PID', String(pid)], { windowsHide: true, stdio: 'ignore' });
    } else {
      process.kill(-pid, 'SIGKILL');
    }
  } catch {
    try { process.kill(pid, 'SIGKILL'); } catch {}
  }
}

function runSubprocess({ runId, cmd, args, cwd, env, stdin, timeoutMs }) {
  return new Promise((resolve) => {
    const t0 = Date.now();
    const outChunks = [];
    const errChunks = [];
    let outLen = 0;
    let errLen = 0;
    let truncated = false;
    let timedOut = false;
    let stopped = false;

    const child = spawn(cmd, args, {
      cwd,
      env,
      windowsHide: true,
      stdio: ['pipe', 'pipe', 'pipe'],
    });

    activeRuns.set(runId, {
      child,
      stop: () => {
        stopped = true;
        killProcessTree(child.pid);
      },
    });

    const timer = setTimeout(() => {
      timedOut = true;
      killProcessTree(child.pid);
    }, timeoutMs);

    child.stdout.on('data', (chunk) => {
      if (outLen < MAX_OUTPUT_BYTES) {
        const take = chunk.subarray(0, MAX_OUTPUT_BYTES - outLen);
        outChunks.push(take);
        outLen += take.length;
        if (take.length < chunk.length) truncated = true;
      } else {
        truncated = true;
      }
    });

    child.stderr.on('data', (chunk) => {
      if (errLen < MAX_OUTPUT_BYTES) {
        const take = chunk.subarray(0, MAX_OUTPUT_BYTES - errLen);
        errChunks.push(take);
        errLen += take.length;
        if (take.length < chunk.length) truncated = true;
      } else {
        truncated = true;
      }
    });

    if (typeof stdin === 'string' && stdin.length > 0) {
      try { child.stdin.write(stdin); } catch {}
    }
    try { child.stdin.end(); } catch {}

    const finish = (exitCode, spawnError) => {
      clearTimeout(timer);
      activeRuns.delete(runId);
      const stdout = decodeBufferAuto(Buffer.concat(outChunks));
      const stderr = decodeBufferAuto(Buffer.concat(errChunks)) + (spawnError ? `\n${spawnError}` : '');
      resolve({
        ok: exitCode === 0 && !timedOut && !stopped && !spawnError,
        exitCode: exitCode ?? -1,
        stdout,
        stderr,
        truncated,
        timedOut,
        stopped,
        elapsedMs: Date.now() - t0,
      });
    };

    child.on('error', (err) => finish(-1, String(err)));
    child.on('close', (code) => finish(code, null));
  });
}

async function runCode({ filePath, content, ext, runtimeId, stdin = '', timeoutMs = 15000, runId }) {
  ensureDirs();
  const id = runId || `run_${Date.now()}_${crypto.randomBytes(3).toString('hex')}`;
  const clampedTimeout = Math.max(500, Math.min(60000, Number(timeoutMs) || 15000));
  const runtimes = detectRuntimes().filter((r) => r.available);
  const resolvedExt = (ext || (filePath ? path.extname(filePath) : '.py')).toLowerCase();

  let rt = runtimeId ? runtimes.find((r) => r.id === runtimeId) : null;
  if (!rt) rt = runtimes.find((r) => r.exts.includes(resolvedExt));
  if (!rt) {
    return { ok: false, runId: id, error: `未找到适合 ${resolvedExt} 的本机运行环境`, exitCode: -1, stdout: '', stderr: '' };
  }

  let targetFile = filePath ? resolveUserPath(filePath) : '';
  let cleanupFiles = [];
  let cwd = RUN_TMP_DIR;

  if (targetFile && fs.existsSync(targetFile) && fs.statSync(targetFile).isFile()) {
    cwd = path.dirname(targetFile);
    // 如果传入了尚未保存的新内容，写临时文件跑（避免污染磁盘原文件）
    if (typeof content === 'string') {
      const diskBuf = fs.readFileSync(targetFile);
      const diskText = decodeBufferAuto(diskBuf).replace(/\r\n/g, '\n');
      if (content.replace(/\r\n/g, '\n') !== diskText) {
        const scratch = path.join(RUN_TMP_DIR, `unsaved_${id}${resolvedExt}`);
        fs.writeFileSync(scratch, content, 'utf8');
        targetFile = scratch;
        cleanupFiles.push(scratch);
      }
    }
  } else {
    if (typeof content !== 'string') {
      return { ok: false, runId: id, error: '没有可运行的代码内容', exitCode: -1, stdout: '', stderr: '' };
    }
    const scratch = path.join(RUN_TMP_DIR, `scratch_${id}${resolvedExt}`);
    fs.writeFileSync(scratch, content, 'utf8');
    targetFile = scratch;
    cleanupFiles.push(scratch);
  }

  const baseEnv = { ...process.env };
  try {
    if (rt.kind === 'python') {
      const pySource = typeof content === 'string'
        ? content
        : (fs.existsSync(targetFile) ? decodeBufferAuto(fs.readFileSync(targetFile)) : '');
      const usesPlot = /\b(matplotlib|pyplot|plt|seaborn|sns)\b/.test(pySource);
      let pyCmdArgs = ['-u', targetFile];
      let pyEnv = { ...baseEnv, PYTHONUTF8: '1', PYTHONIOENCODING: 'utf-8' };
      let plotDir = null;

      if (usesPlot) {
        plotDir = path.join(RUN_TMP_DIR, `plots_${id}`);
        fs.mkdirSync(plotDir, { recursive: true });
        const wrapperPath = path.join(RUN_TMP_DIR, `mpl_wrap_${id}.py`);
        const wrapperCode = [
          'import os, sys, runpy',
          'os.environ["MPLBACKEND"] = "Agg"',
          '_plot_dir = os.environ["FS_PLOT_DIR"]',
          '_target = os.environ["FS_TARGET_PY"]',
          'try:',
          '    import matplotlib',
          '    matplotlib.use("Agg", force=True)',
          '    import matplotlib.pyplot as plt',
          '    _idx = [0]',
          '    def _fs_show(*args, **kwargs):',
          '        for num in list(plt.get_fignums()):',
          '            if _idx[0] >= 6:',
          '                break',
          '            _idx[0] += 1',
          '            fig = plt.figure(num)',
          '            fig.savefig(os.path.join(_plot_dir, f"plot_{_idx[0]:02d}.png"), dpi=120, bbox_inches="tight")',
          '        plt.close("all")',
          '    plt.show = _fs_show',
          'except Exception:',
          '    pass',
          'sys.argv = [_target]',
          'sys.path.insert(0, os.path.dirname(os.path.abspath(_target)))',
          'runpy.run_path(_target, run_name="__main__")',
        ].join('\n');
        fs.writeFileSync(wrapperPath, wrapperCode, 'utf8');
        cleanupFiles.push(wrapperPath);
        pyCmdArgs = ['-u', wrapperPath];
        pyEnv = { ...pyEnv, FS_PLOT_DIR: plotDir, FS_TARGET_PY: targetFile };
      }

      const res = await runSubprocess({
        runId: id,
        cmd: rt.cmd,
        args: pyCmdArgs,
        cwd,
        env: pyEnv,
        stdin,
        timeoutMs: clampedTimeout,
      });

      const images = [];
      if (plotDir && fs.existsSync(plotDir)) {
        try {
          const files = fs.readdirSync(plotDir).filter((f) => f.toLowerCase().endsWith('.png')).sort().slice(0, 6);
          for (const f of files) {
            const buf = fs.readFileSync(path.join(plotDir, f));
            images.push({ name: f, dataUrl: `data:image/png;base64,${buf.toString('base64')}` });
          }
        } catch {}
        try { fs.rmSync(plotDir, { recursive: true, force: true }); } catch {}
      }

      return { ...res, runId: id, runtime: rt.label, stage: 'run', images };
    }

    if (rt.kind === 'node') {
      const res = await runSubprocess({
        runId: id,
        cmd: rt.cmd,
        args: [targetFile],
        cwd,
        env: baseEnv,
        stdin,
        timeoutMs: clampedTimeout,
      });
      return { ...res, runId: id, runtime: rt.label, stage: 'run' };
    }

    if (rt.kind === 'ps1') {
      const wrapped = `[Console]::OutputEncoding=[System.Text.Encoding]::UTF8; & '${targetFile.replace(/'/g, "''")}'`;
      const res = await runSubprocess({
        runId: id,
        cmd: rt.cmd,
        args: ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-Command', wrapped],
        cwd,
        env: baseEnv,
        stdin,
        timeoutMs: clampedTimeout,
      });
      return { ...res, runId: id, runtime: rt.label, stage: 'run' };
    }

    if (rt.kind === 'c' || rt.kind === 'cpp') {
      const exePath = path.join(RUN_TMP_DIR, `bin_${id}.exe`);
      cleanupFiles.push(exePath);
      const compRes = await runSubprocess({
        runId: `${id}_cc`,
        cmd: rt.cmd,
        args: [targetFile, '-fexec-charset=UTF-8', '-o', exePath],
        cwd,
        env: baseEnv,
        stdin: '',
        timeoutMs: 25000,
      });
      if (!compRes.ok || !fs.existsSync(exePath)) {
        return {
          ...compRes,
          runId: id,
          runtime: rt.label,
          stage: 'compile',
          stderr: compRes.stderr || '编译失败',
        };
      }
      const runRes = await runSubprocess({
        runId: id,
        cmd: exePath,
        args: [],
        cwd,
        env: baseEnv,
        stdin,
        timeoutMs: clampedTimeout,
      });
      return {
        ...runRes,
        runId: id,
        runtime: rt.label,
        stage: 'run',
        compileMs: compRes.elapsedMs,
        elapsedMs: compRes.elapsedMs + runRes.elapsedMs,
      };
    }

    return { ok: false, runId: id, error: `暂不支持的运行器: ${rt.kind}`, exitCode: -1, stdout: '', stderr: '' };
  } finally {
    for (const f of cleanupFiles) {
      try { if (fs.existsSync(f)) fs.unlinkSync(f); } catch {}
    }
  }
}

// ==========================================
// Office / PDF 缓存与转换
// ==========================================
const docRegistry = new Map();
const uploadSessions = new Map();

function loadCachedDocMeta(docId) {
  if (docRegistry.has(docId)) return docRegistry.get(docId);
  const metaPath = path.join(CACHE_ROOT, docId, 'meta.json');
  if (fs.existsSync(metaPath)) {
    try {
      const meta = JSON.parse(fs.readFileSync(metaPath, 'utf8'));
      if (meta && meta.ok && meta.pdfPath) {
        docRegistry.set(docId, meta);
        return meta;
      }
    } catch {
      // ignore
    }
  }
  return null;
}

function compactDocMeta(meta) {
  return {
    docId: meta.docId,
    fileName: meta.fileName,
    filePath: meta.filePath,
    ext: meta.ext,
    fileType: meta.fileType,
    defaultViewMode: meta.defaultViewMode,
    pageCount: meta.pageCount,
    pageSizes: meta.pageSizes,
    toc: meta.toc || [],
    engine: meta.engine,
    cached: Boolean(meta.cached),
    convertedMs: meta.convertedMs,
    sizeBytes: meta.sizeBytes,
    mtimeMs: meta.mtimeMs,
  };
}

async function prepareDocument(rawPath, { force = false, displayName = null } = {}) {
  const resolved = resolveUserPath(rawPath);
  if (!resolved) return { ok: false, error: '请提供本地文件路径' };
  if (!force) {
    const pooled = getPoolEntryByPath(resolved);
    if (pooled?.meta) {
      const hit = { ...pooled.meta, fileId: pooled.fileId, poolHit: true, cached: true };
      if (displayName) hit.fileName = displayName;
      docRegistry.set(hit.docId, hit);
      return hit;
    }
  } else {
    invalidatePoolByPath(resolved);
  }
  const res = await pyWorker.run(['prepare', resolved, CACHE_ROOT, force ? '1' : '0'], 150000);
  if (res && res.ok) {
    if (displayName) res.fileName = displayName;
    const entry = putPoolEntry(resolved, res);
    res.fileId = entry.fileId;
    res.poolHit = false;
    docRegistry.set(res.docId, res);
    recordRecent({
      filePath: res.filePath,
      name: res.fileName,
      ext: res.ext,
      kind: res.fileType,
      size: res.sizeBytes,
      pageCount: res.pageCount,
      docId: res.docId,
    });
  }
  return res;
}

function inspectInstantFile(rawPath) {
  const resolved = resolveUserPath(rawPath);
  if (!resolved || !fs.existsSync(resolved) || !fs.statSync(resolved).isFile()) {
    return { ok: false, error: `文件不存在: ${resolved || rawPath}` };
  }
  const stat = fs.statSync(resolved);
  const ext = path.extname(resolved).toLowerCase();
  const fileType = detectKindByExt(ext);
  const canInstant = OFFICE_INSTANT_EXTS.has(ext) && stat.size <= 100 * 1024 * 1024;
  const info = {
    ok: true,
    fileName: path.basename(resolved),
    filePath: resolved,
    ext,
    fileType,
    sizeBytes: stat.size,
    mtimeMs: Math.round(stat.mtimeMs),
    canInstant,
    chunkSize: CHUNK_SIZE,
    chunkCount: Math.max(1, Math.ceil(stat.size / CHUNK_SIZE)),
    defaultViewMode: fileType === 'ppt' ? 'slide' : 'scroll',
  };
  recordRecent({
    filePath: info.filePath,
    name: info.fileName,
    ext: info.ext,
    kind: info.fileType,
    size: info.sizeBytes,
  });
  return info;
}

function openExternalPath(filePath, revealInFolder = false) {
  const abs = resolveUserPath(filePath);
  if (!abs || !fs.existsSync(abs)) return { ok: false, error: '文件不存在' };
  try {
    if (process.platform === 'win32') {
      if (revealInFolder) {
        const child = spawn('explorer.exe', ['/select,', abs], { detached: true, stdio: 'ignore' });
        child.unref();
      } else {
        const child = spawn('cmd.exe', ['/c', 'start', '', abs], { detached: true, stdio: 'ignore', windowsHide: true });
        child.unref();
      }
      return { ok: true };
    }
    const opener = process.platform === 'darwin' ? 'open' : 'xdg-open';
    const child = spawn(opener, [revealInFolder ? path.dirname(abs) : abs], { detached: true, stdio: 'ignore' });
    child.unref();
    return { ok: true };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// ==========================================
// MCP Server 与资源注册
// ==========================================
const server = new McpServer(
  { name: 'file-studio', version: '1.0.0' },
  { capabilities: { tools: {}, resources: {} } },
);

server.registerResource(
  'file-studio-editor',
  EDITOR_URI,
  {
    description: 'Lightweight code/text/Markdown/HTML/SVG/CSV/image editor & runner UI',
    mimeType: APP_MIME,
    _meta: { ui: { prefersBorder: false } },
  },
  async () => ({
    contents: [{
      uri: EDITOR_URI,
      mimeType: APP_MIME,
      text: readHtmlCached(EDITOR_HTML_PATH, '<!doctype html><html><body>请运行 npm run build</body></html>'),
      _meta: { ui: { prefersBorder: false } },
    }],
  }),
);

server.registerResource(
  'file-studio-sheet',
  SHEET_URI,
  {
    description: 'Dedicated Excel/ODS spreadsheet viewer and cell editor UI',
    mimeType: APP_MIME,
    _meta: { ui: { prefersBorder: false } },
  },
  async () => ({
    contents: [{
      uri: SHEET_URI,
      mimeType: APP_MIME,
      text: readHtmlCached(SHEET_HTML_PATH, '<!doctype html><html><body>请运行 npm run build</body></html>'),
      _meta: { ui: { prefersBorder: false } },
    }],
  }),
);

server.registerResource(
  'file-studio-office',
  OFFICE_URI,
  {
    description: 'Dedicated Word/PDF viewer UI (no echarts/pptx/xlsx bloat)',
    mimeType: APP_MIME,
    _meta: { ui: { prefersBorder: false } },
  },
  async () => ({
    contents: [{
      uri: OFFICE_URI,
      mimeType: APP_MIME,
      text: readHtmlCached(OFFICE_HTML_PATH, '<!doctype html><html><body>请运行 npm run build</body></html>'),
      _meta: { ui: { prefersBorder: false } },
    }],
  }),
);

server.registerResource(
  'file-studio-ppt',
  PPT_URI,
  {
    description: 'Dedicated PowerPoint viewer UI',
    mimeType: APP_MIME,
    _meta: { ui: { prefersBorder: false } },
  },
  async () => ({
    contents: [{
      uri: PPT_URI,
      mimeType: APP_MIME,
      text: readHtmlCached(PPT_HTML_PATH, '<!doctype html><html><body>请运行 npm run build</body></html>'),
      _meta: { ui: { prefersBorder: false } },
    }],
  }),
);

// ==========================================
// 模型可见工具
// ==========================================
server.registerTool(
  'open_in_studio',
  {
    title: '文件工作台',
    description: '在右侧边栏打开统一轻量的文件工作台（70+ 文本/代码/MD/HTML/SVG/CSV/图片预览编辑、分屏与本机代码运行）。留空显示首页与统一最近记录。',
    inputSchema: {
      path: z.string().optional().describe('要打开的本地文件绝对路径；留空显示首页。'),
    },
    _meta: {
      ui: { resourceUri: EDITOR_URI },
      'com.google.antigravity/ui': {
        entrypoints: [
          { type: 'aux_pane', title: '文件工作台', hideFloatingComposer: true },
          { type: 'global', title: '文件工作台' },
        ],
      },
    },
  },
  async ({ path: filePath }) => {
    const recent = getRecentWithStatus();
    if (!filePath || !String(filePath).trim()) {
      return {
        content: [{ type: 'text', text: `已打开文件工作台首页（最近记录 ${recent.length} 条）。` }],
        structuredContent: { mode: 'home', recent, runtimes: detectRuntimes() },
      };
    }
    const res = readTextOrImageFile(filePath);
    if (!res.ok) {
      return {
        content: [{ type: 'text', text: `打开失败：${res.error}` }],
        structuredContent: { mode: 'home', error: res.error, recent, runtimes: detectRuntimes() },
      };
    }
    const tooLarge = res.kind === 'image' ? false : (res.size > 512 * 1024);
    return {
      content: [{ type: 'text', text: `已在文件工作台打开：${res.path}（${res.kind}，${res.size} B）` }],
      structuredContent: {
        mode: 'file',
        file: tooLarge ? { ...res, content: null, deferred: true } : res,
        recent: getRecentWithStatus(),
        runtimes: detectRuntimes(),
      },
    };
  },
);

server.registerTool(
  'open_text_studio',
  {
    title: '文本/代码工作台',
    description: 'Antigravity custom file viewer entrypoint for 70+ code, text, config, Markdown, HTML, SVG, CSV, and image files.',
    inputSchema: {
      file: z.object({ name: z.string(), resourceUri: z.string() }).optional(),
    },
    _meta: {
      ui: { resourceUri: EDITOR_URI },
      'com.google.antigravity/ui': {
        entrypoints: [{ type: 'file', title: '文件工作台', extensions: TEXT_EXTS }],
      },
    },
  },
  async ({ file }) => ({
    content: [{ type: 'text', text: file ? `正在文件工作台打开：${file.name}` : '文件工作台已就绪' }],
    structuredContent: { mode: 'file_viewer', file: file || null, runtimes: detectRuntimes() },
  }),
);

server.registerTool(
  'open_sheet_studio',
  {
    title: '表格工作台',
    description: 'Antigravity custom file viewer & editor entrypoint for Excel (.xlsx/.xls/.xlsm/.ods) files.',
    inputSchema: {
      file: z.object({ name: z.string(), resourceUri: z.string() }).optional(),
    },
    _meta: {
      ui: { resourceUri: SHEET_URI },
      'com.google.antigravity/ui': {
        entrypoints: [{ type: 'file', title: '表格编辑', extensions: SHEET_EXTS }],
      },
    },
  },
  async ({ file }) => ({
    content: [{ type: 'text', text: file ? `正在表格工作台打开：${file.name}` : '表格工作台已就绪' }],
    structuredContent: { mode: 'sheet_file_viewer', file: file || null },
  }),
);

server.registerTool(
  'open_office_studio',
  {
    title: '文档预览',
    description: 'Antigravity custom file viewer entrypoint for Word and PDF files.',
    inputSchema: {
      file: z.object({ name: z.string(), resourceUri: z.string() }).optional(),
    },
    _meta: {
      ui: { resourceUri: OFFICE_URI },
      'com.google.antigravity/ui': {
        entrypoints: [{ type: 'file', title: '文档预览', extensions: OFFICE_EXTS }],
      },
    },
  },
  async ({ file }) => ({
    content: [{ type: 'text', text: file ? `正在文档预览器打开：${file.name}` : '文档预览器已就绪' }],
    structuredContent: { mode: 'file_viewer', file: file || null },
  }),
);

server.registerTool(
  'open_ppt_studio',
  {
    title: 'PPT 预览',
    description: 'Antigravity custom file viewer entrypoint for PowerPoint (.pptx/.ppt/.odp) files.',
    inputSchema: {
      file: z.object({ name: z.string(), resourceUri: z.string() }).optional(),
    },
    _meta: {
      ui: { resourceUri: PPT_URI },
      'com.google.antigravity/ui': {
        entrypoints: [{ type: 'file', title: 'PPT 预览', extensions: PPT_EXTS }],
      },
    },
  },
  async ({ file }) => ({
    content: [{ type: 'text', text: file ? `正在 PPT 预览器打开：${file.name}` : 'PPT 预览器已就绪' }],
    structuredContent: { mode: 'file_viewer', file: file || null },
  }),
);

server.registerTool(
  'preview_document',
  {
    title: '文档预览',
    description: '兼容入口：在右侧边栏预览本地 Word (.docx/.doc)、PPT (.pptx/.ppt)、PDF 文档（常驻引擎高速渲染）。',
    inputSchema: {
      path: z.string().optional().describe('本地文档绝对路径'),
      page: z.number().int().min(1).optional(),
      view_mode: z.enum(['auto', 'scroll', 'slide']).optional(),
      render_engine: z.enum(['instant', 'office']).optional(),
      force_refresh: z.boolean().optional(),
    },
    _meta: {
      ui: { resourceUri: OFFICE_URI },
    },
  },
  async ({ path: filePath, page, view_mode, render_engine, force_refresh }) => {
    const recent = getRecentWithStatus();
    if (!filePath || !filePath.trim()) {
      return {
        content: [{ type: 'text', text: `已打开文档预览器首页（最近记录 ${recent.length} 个文件）。` }],
        structuredContent: { mode: 'home', recent },
      };
    }
    if (render_engine !== 'office') {
      const fast = inspectInstantFile(filePath);
      if (fast.ok && fast.canInstant) {
        return {
          content: [{ type: 'text', text: `已在极速模式打开「${fast.fileName}」：${fast.filePath}` }],
          structuredContent: {
            mode: 'instant_path',
            fileInfo: fast,
            viewMode: view_mode && view_mode !== 'auto' ? view_mode : fast.defaultViewMode,
            recent: getRecentWithStatus(),
          },
        };
      }
    }
    const res = await prepareDocument(filePath, { force: Boolean(force_refresh) });
    if (!res.ok) {
      return {
        isError: true,
        content: [{ type: 'text', text: `预览失败：${res.error || '无法打开'}` }],
        structuredContent: { mode: 'error', error: res.error || '无法打开', requestedPath: filePath, recent },
      };
    }
    const compact = compactDocMeta(res);
    const initialPage = page ? Math.max(1, Math.min(compact.pageCount, page)) : 1;
    const resolvedViewMode = view_mode && view_mode !== 'auto' ? view_mode : compact.defaultViewMode;
    // 首屏不再同步阻塞渲染图片，直接秒返元数据，由前端异步并发拉取
    return {
      content: [{ type: 'text', text: `已打开「${compact.fileName}」（共 ${compact.pageCount} 页，引擎：${compact.engine}，耗时 ${compact.convertedMs} ms）` }],
      structuredContent: {
        mode: 'viewer',
        doc: compact,
        initialPage,
        viewMode: resolvedViewMode,
        initialPageImage: null,
        recent: getRecentWithStatus(),
      },
    };
  },
);

server.registerTool(
  'list_recent_files',
  {
    title: '列出最近文件',
    description: '列出文件工作台中统一记录的最近打开/编辑文件列表。',
    inputSchema: {},
  },
  async () => {
    const recent = getRecentWithStatus();
    return { content: [{ type: 'text', text: JSON.stringify({ total: recent.length, recent }, null, 2) }] };
  },
);

// ==========================================
// App-only Tools (hidden from model)
// ==========================================
const APP_ONLY = { ui: { visibility: ['app'] } };

server.registerTool(
  'app_read_file',
  { title: 'App Read Text/Image', description: 'Read text or image file', inputSchema: { path: z.string() }, _meta: APP_ONLY },
  async ({ path: filePath }) => {
    const res = readTextOrImageFile(filePath);
    return { content: [{ type: 'text', text: res.ok ? `OK ${res.path}` : `ERR ${res.error}` }], structuredContent: res };
  },
);

server.registerTool(
  'app_save_file',
  {
    title: 'App Save Text',
    description: 'Atomically save text file with mtime conflict check',
    inputSchema: {
      path: z.string(),
      content: z.string(),
      expectedMtimeMs: z.number().optional(),
      force: z.boolean().optional(),
      eol: z.enum(['LF', 'CRLF']).optional(),
      hasBom: z.boolean().optional(),
    },
    _meta: APP_ONLY,
  },
  async (args) => {
    const res = writeTextFile({
      filePath: args.path,
      content: args.content,
      expectedMtimeMs: args.expectedMtimeMs,
      force: args.force,
      eol: args.eol,
      hasBom: args.hasBom,
    });
    return { content: [{ type: 'text', text: res.ok ? `SAVED ${res.path}` : `ERR ${res.error}` }], structuredContent: res };
  },
);

server.registerTool(
  'app_list_dir',
  {
    title: 'App List Directory',
    description: 'List directory entries for the embedded file tree sidebar',
    inputSchema: {
      dir: z.string().optional(),
    },
    _meta: APP_ONLY,
  },
  async ({ dir }) => {
    try {
      let targetDir = '';
      if (dir && String(dir).trim()) {
        targetDir = resolveUserPath(dir);
      } else {
        const recent = loadRecent();
        const firstPath = recent[0]?.path || recent[0]?.filePath;
        targetDir = firstPath && fs.existsSync(firstPath) ? path.dirname(firstPath) : process.cwd();
      }
      if (!targetDir || !fs.existsSync(targetDir)) {
        return { content: [{ type: 'text', text: 'DIR_NOT_FOUND' }], structuredContent: { ok: false, error: `目录不存在：${targetDir}` } };
      }
      const st = fs.statSync(targetDir);
      if (!st.isDirectory()) targetDir = path.dirname(targetDir);
      const dirents = fs.readdirSync(targetDir, { withFileTypes: true });
      const entries = [];
      for (const ent of dirents) {
        const name = ent.name;
        const nameLow = name.toLowerCase();
        if (name.includes('.fs-tmp-')) continue;
        if (ent.isDirectory() && SKIP_DIR_NAMES.has(nameLow)) continue;
        const fullPath = path.join(targetDir, name);
        let size = 0;
        if (!ent.isDirectory()) {
          try { size = fs.statSync(fullPath).size; } catch {}
        }
        const ext = ent.isDirectory() ? '' : path.extname(name).toLowerCase();
        entries.push({
          name,
          path: fullPath,
          isDir: ent.isDirectory(),
          ext,
          kind: ent.isDirectory() ? 'dir' : detectKindByExt(ext),
          size,
        });
      }
      entries.sort((a, b) => {
        if (a.isDir !== b.isDir) return a.isDir ? -1 : 1;
        return a.name.toLowerCase().localeCompare(b.name.toLowerCase());
      });
      const parent = path.dirname(targetDir);
      const payload = {
        ok: true,
        dir: targetDir,
        parent: parent !== targetDir ? parent : null,
        entries: entries.slice(0, 250),
        truncated: entries.length > 250,
      };
      return { content: [{ type: 'text', text: `${payload.entries.length} entries` }], structuredContent: payload };
    } catch (err) {
      return { content: [{ type: 'text', text: 'ERR' }], structuredContent: { ok: false, error: String(err?.message || err) } };
    }
  },
);

server.registerTool(
  'app_locate_and_match',
  {
    title: 'App Locate & Match',
    description: 'Async non-blocking local file locator with persistent URI/path cache and SHA-256 verification',
    inputSchema: {
      fileName: z.string(),
      resourceUri: z.string().optional(),
      sha256: z.string().optional(),
      sizeBytes: z.number().optional(),
      timeBudgetMs: z.number().int().min(20).max(2000).optional(),
    },
    _meta: APP_ONLY,
  },
  async ({ fileName, resourceUri, sha256, sizeBytes, timeBudgetMs }) => {
    const res = await locateAndMatchAsync({
      fileName,
      resourceUri: resourceUri || null,
      sha256,
      sizeBytes,
      ...(typeof timeBudgetMs === 'number' ? { timeBudgetMs } : {}),
    });
    return { content: [{ type: 'text', text: JSON.stringify({ exact: res.exactMatches.length, name: res.nameMatches.length, cacheHit: res.cacheHit, uriCacheHit: Boolean(res.uriCacheHit), elapsedMs: res.elapsedMs }) }], structuredContent: res };
  },
);

server.registerTool(
  'app_worker_status',
  {
    title: 'App Worker Status',
    description: 'Inspect persistent PythonWorker and in-memory document pool status',
    inputSchema: {},
    _meta: APP_ONLY,
  },
  async () => {
    const status = {
      ok: true,
      worker: pyWorker.getStatus(),
      poolCount: docPoolByPath.size,
      pageCacheEntries: pageRenderCache.size,
      pageCacheBytes: pageRenderCacheBytes,
    };
    return { content: [{ type: 'text', text: JSON.stringify(status) }], structuredContent: status };
  },
);

server.registerTool(
  'app_get_pool_status',
  {
    title: 'App Get Pool Status',
    description: 'Look up an existing file_id / docId in the in-memory document pool by path',
    inputSchema: { path: z.string().optional() },
    _meta: APP_ONLY,
  },
  async ({ path: filePath }) => {
    if (filePath) {
      const resolved = resolveUserPath(filePath);
      const entry = resolved ? getPoolEntryByPath(resolved) : null;
      const out = entry
        ? { ok: true, found: true, fileId: entry.fileId, docId: entry.docId, path: entry.path, sizeBytes: entry.sizeBytes, mtimeMs: entry.mtimeMs }
        : { ok: true, found: false };
      return { content: [{ type: 'text', text: JSON.stringify(out) }], structuredContent: out };
    }
    const items = Array.from(docPoolByPath.values()).map((e) => ({
      fileId: e.fileId,
      docId: e.docId,
      path: e.path,
      sizeBytes: e.sizeBytes,
      mtimeMs: e.mtimeMs,
      updatedAt: e.updatedAt,
    }));
    return { content: [{ type: 'text', text: JSON.stringify({ ok: true, count: items.length }) }], structuredContent: { ok: true, count: items.length, items } };
  },
);

server.registerTool(
  'app_list_recent',
  { title: 'App List Recent', description: 'List unified recent files', inputSchema: {}, _meta: APP_ONLY },
  async () => {
    const recent = getRecentWithStatus();
    return { content: [{ type: 'text', text: `${recent.length} recent` }], structuredContent: { recent } };
  },
);

server.registerTool(
  'app_remove_history',
  { title: 'App Remove History', description: 'Remove item from recent list', inputSchema: { filePath: z.string() }, _meta: APP_ONLY },
  async ({ filePath }) => {
    const low = String(filePath || '').toLowerCase();
    const next = loadRecent().filter((i) => String(i.path || i.filePath || '').toLowerCase() !== low);
    atomicWriteJson(RECENT_PATH, next);
    return { content: [{ type: 'text', text: 'OK' }], structuredContent: { ok: true, recent: getRecentWithStatus() } };
  },
);

server.registerTool(
  'app_open_external',
  { title: 'App Open External', description: 'Open file with OS app or reveal in Explorer', inputSchema: { path: z.string(), reveal: z.boolean().optional() }, _meta: APP_ONLY },
  async ({ path: filePath, reveal }) => {
    const res = openExternalPath(filePath, Boolean(reveal));
    return { isError: !res.ok, content: [{ type: 'text', text: JSON.stringify(res) }], structuredContent: res };
  },
);

server.registerTool(
  'app_manage_search_roots',
  { title: 'App Manage Search Roots', description: 'Manage custom search roots', inputSchema: { action: z.enum(['get', 'add', 'remove']), dir: z.string().optional() }, _meta: APP_ONLY },
  async ({ action, dir }) => {
    const settings = loadSettings();
    if (action === 'add' && dir) {
      const resolved = resolveUserPath(dir);
      if (!resolved || !fs.existsSync(resolved) || !fs.statSync(resolved).isDirectory()) {
        return { isError: true, content: [{ type: 'text', text: '目录不存在' }], structuredContent: { ok: false, error: `目录不存在: ${dir}`, searchRoots: settings.searchRoots } };
      }
      if (!settings.searchRoots.some((r) => r.toLowerCase() === resolved.toLowerCase())) {
        settings.searchRoots.unshift(resolved);
        saveSettings(settings);
      }
    } else if (action === 'remove' && dir) {
      settings.searchRoots = settings.searchRoots.filter((r) => r.toLowerCase() !== dir.toLowerCase());
      saveSettings(settings);
    }
    return { content: [{ type: 'text', text: 'OK' }], structuredContent: { ok: true, searchRoots: settings.searchRoots } };
  },
);

// 表格工具
server.registerTool(
  'app_read_sheet',
  { title: 'App Read Sheet', description: 'Read spreadsheet sheets as 2D arrays', inputSchema: { path: z.string() }, _meta: APP_ONLY },
  async ({ path: filePath }) => {
    const res = await readSheetFile(filePath);
    return { isError: !res.ok, content: [{ type: 'text', text: res.ok ? `OK ${res.name}` : res.error }], structuredContent: res };
  },
);

server.registerTool(
  'app_save_sheet',
  {
    title: 'App Save Sheet',
    description: 'Atomically save edited spreadsheet cells back to disk',
    inputSchema: {
      path: z.string(),
      sheets: z.record(z.array(z.array(z.union([z.string(), z.number(), z.null()])))),
      expectedMtimeMs: z.number().optional(),
      force: z.boolean().optional(),
    },
    _meta: APP_ONLY,
  },
  async ({ path: filePath, sheets, expectedMtimeMs, force }) => {
    const res = await saveSheetFile({ filePath, sheets, expectedMtimeMs, force });
    return { isError: !res.ok, content: [{ type: 'text', text: res.ok ? `SAVED ${res.path}` : res.error }], structuredContent: res };
  },
);

// 代码运行器工具
server.registerTool(
  'app_list_runtimes',
  { title: 'App List Runtimes', description: 'Detect local code runtimes', inputSchema: {}, _meta: APP_ONLY },
  async () => {
    const runtimes = detectRuntimes();
    return { content: [{ type: 'text', text: JSON.stringify(runtimes) }], structuredContent: { ok: true, runtimes } };
  },
);

server.registerTool(
  'app_run_code',
  {
    title: 'App Run Code',
    description: 'Execute code using local runtime (Python/C/C++/Node/PowerShell)',
    inputSchema: {
      filePath: z.string().optional(),
      content: z.string().optional(),
      ext: z.string().optional(),
      runtimeId: z.string().optional(),
      stdin: z.string().optional(),
      timeoutMs: z.number().optional(),
      runId: z.string().optional(),
    },
    _meta: APP_ONLY,
  },
  async (args) => {
    const res = await runCode(args);
    return { content: [{ type: 'text', text: `exit=${res.exitCode} elapsed=${res.elapsedMs}ms` }], structuredContent: res };
  },
);

server.registerTool(
  'app_stop_run',
  { title: 'App Stop Run', description: 'Stop a running code execution by runId', inputSchema: { runId: z.string() }, _meta: APP_ONLY },
  async ({ runId }) => {
    const entry = activeRuns.get(runId);
    if (entry) {
      entry.stop();
      return { content: [{ type: 'text', text: 'STOPPED' }], structuredContent: { ok: true, stopped: true } };
    }
    return { content: [{ type: 'text', text: 'NOT_FOUND' }], structuredContent: { ok: true, stopped: false } };
  },
);

server.registerTool(
  'app_run_shell',
  {
    title: 'App Run Shell Command',
    description: 'Run a single lightweight PowerShell command in cwd',
    inputSchema: {
      command: z.string(),
      cwd: z.string().optional(),
      timeoutMs: z.number().optional(),
      runId: z.string().optional(),
    },
    _meta: APP_ONLY,
  },
  async ({ command, cwd: rawCwd, timeoutMs, runId }) => {
    const id = runId || `sh_${Date.now()}_${crypto.randomBytes(3).toString('hex')}`;
    const cmdText = String(command || '').trim();
    if (!cmdText) {
      return { content: [{ type: 'text', text: 'EMPTY' }], structuredContent: { ok: false, runId: id, exitCode: -1, stdout: '', stderr: '命令为空', elapsedMs: 0, cwd: '' } };
    }
    let workDir = process.cwd();
    if (rawCwd) {
      const resolved = resolveUserPath(rawCwd);
      if (resolved && fs.existsSync(resolved)) {
        const st = fs.statSync(resolved);
        workDir = st.isDirectory() ? resolved : path.dirname(resolved);
      }
    }
    const clampedTimeout = Math.max(500, Math.min(60000, Number(timeoutMs) || 15000));
    const psCmd = process.platform === 'win32' ? 'powershell.exe' : 'pwsh';
    const psArgs = [
      '-NoProfile',
      '-Command',
      `[Console]::OutputEncoding=[System.Text.Encoding]::UTF8; ${cmdText}`,
    ];
    const res = await runSubprocess({
      runId: id,
      cmd: psCmd,
      args: psArgs,
      cwd: workDir,
      env: { ...process.env, PYTHONUTF8: '1', PYTHONIOENCODING: 'utf-8' },
      stdin: '',
      timeoutMs: clampedTimeout,
    });
    return {
      content: [{ type: 'text', text: `shell exit=${res.exitCode} elapsed=${res.elapsedMs}ms` }],
      structuredContent: { ...res, runId: id, cwd: workDir },
    };
  },
);

// Office / PDF 工具（对接常驻 PythonWorker）
server.registerTool(
  'app_get_state',
  { title: 'App Get State', description: 'Fetch recent documents', inputSchema: {}, _meta: APP_ONLY },
  async () => {
    const recent = getRecentWithStatus();
    return { content: [{ type: 'text', text: JSON.stringify({ mode: 'home', recent }) }], structuredContent: { mode: 'home', recent } };
  },
);

server.registerTool(
  'app_inspect_instant',
  { title: 'App Inspect Instant', description: 'Inspect local file for instant office preview', inputSchema: { path: z.string() }, _meta: APP_ONLY },
  async ({ path: filePath }) => {
    const info = inspectInstantFile(filePath);
    const payload = info.ok ? { ...info, recent: getRecentWithStatus() } : info;
    return { isError: !info.ok, content: [{ type: 'text', text: JSON.stringify(payload) }], structuredContent: payload };
  },
);

server.registerTool(
  'app_read_file_chunk',
  {
    title: 'App Read File Chunk',
    description: 'Read binary chunk for instant preview',
    inputSchema: { path: z.string(), offset: z.number().int().min(0), length: z.number().int().min(1).max(600 * 1024) },
    _meta: APP_ONLY,
  },
  async ({ path: filePath, offset, length }) => {
    const resolved = resolveUserPath(filePath);
    if (!resolved || !fs.existsSync(resolved)) return { isError: true, content: [{ type: 'text', text: '文件不存在' }] };
    const stat = fs.statSync(resolved);
    if (offset >= stat.size) {
      return { content: [{ type: 'text', text: '{"ok":true,"bytes":0}' }], structuredContent: { ok: true, offset, bytes: 0, base64: '' } };
    }
    const toRead = Math.min(length, stat.size - offset);
    const buf = Buffer.allocUnsafe(toRead);
    const fd = fs.openSync(resolved, 'r');
    try { fs.readSync(fd, buf, 0, toRead, offset); } finally { fs.closeSync(fd); }
    const payload = { ok: true, offset, bytes: toRead, total: stat.size, base64: buf.toString('base64') };
    return { content: [{ type: 'text', text: JSON.stringify({ ok: true, bytes: toRead }) }], structuredContent: payload };
  },
);

server.registerTool(
  'app_open_document',
  {
    title: 'App Open Document',
    description: 'Prepare and open a local Office/PDF document',
    inputSchema: { path: z.string(), force: z.boolean().optional(), viewMode: z.enum(['auto', 'scroll', 'slide']).optional() },
    _meta: APP_ONLY,
  },
  async ({ path: filePath, force, viewMode }) => {
    const res = await prepareDocument(filePath, { force: Boolean(force) });
    if (!res.ok) {
      return { isError: true, content: [{ type: 'text', text: res.error || '打开失败' }], structuredContent: { ok: false, error: res.error || '打开失败' } };
    }
    const compact = compactDocMeta(res);
    const payload = {
      ok: true,
      mode: 'viewer',
      doc: compact,
      viewMode: viewMode && viewMode !== 'auto' ? viewMode : compact.defaultViewMode,
      recent: getRecentWithStatus(),
    };
    return { content: [{ type: 'text', text: JSON.stringify({ ok: true, docId: compact.docId }) }], structuredContent: payload };
  },
);

server.registerTool(
  'app_render_page',
  {
    title: 'App Render Page',
    description: 'Render a page via in-memory LRU cache or persistent PythonWorker',
    inputSchema: { docId: z.string(), page: z.number().int().min(1), quality: z.enum(['thumb', 'normal', 'hd']).optional() },
    _meta: APP_ONLY,
  },
  async ({ docId, page, quality }) => {
    const q = quality || 'normal';
    const memHit = getPageRenderCached(docId, page, q);
    if (memHit) {
      const out = { ...memHit, cached: true, memCached: true };
      return { content: [{ type: 'text', text: JSON.stringify({ ok: true, page: out.page, cached: true, memCached: true }) }], structuredContent: out };
    }
    const meta = loadCachedDocMeta(docId);
    if (!meta) return { isError: true, content: [{ type: 'text', text: '文档会话已过期' }] };
    const cacheDir = path.join(CACHE_ROOT, docId);
    const res = await pyWorker.run(['render', meta.pdfPath, String(page), q, cacheDir], 60000);
    if (!res?.ok) return { isError: true, content: [{ type: 'text', text: res?.error || '渲染失败' }] };
    putPageRenderCached(docId, page, q, res);
    return { content: [{ type: 'text', text: JSON.stringify({ ok: true, page: res.page, cached: res.cached, memCached: false }) }], structuredContent: res };
  },
);

server.registerTool(
  'app_search_document',
  { title: 'App Search Document', description: 'Search text inside PDF via persistent PythonWorker', inputSchema: { docId: z.string(), query: z.string() }, _meta: APP_ONLY },
  async ({ docId, query }) => {
    const meta = loadCachedDocMeta(docId);
    if (!meta) return { isError: true, content: [{ type: 'text', text: '文档未加载' }] };
    const res = await pyWorker.run(['search', meta.pdfPath, query], 45000);
    return { content: [{ type: 'text', text: JSON.stringify(res) }], structuredContent: res };
  },
);

server.registerTool(
  'app_get_page_text',
  { title: 'App Get Page Text', description: 'Extract text from PDF page', inputSchema: { docId: z.string(), page: z.number().int().min(1) }, _meta: APP_ONLY },
  async ({ docId, page }) => {
    const meta = loadCachedDocMeta(docId);
    if (!meta) return { isError: true, content: [{ type: 'text', text: '文档未加载' }] };
    const res = await pyWorker.run(['text', meta.pdfPath, String(page)], 30000);
    return { content: [{ type: 'text', text: JSON.stringify(res) }], structuredContent: res };
  },
);

server.registerTool(
  'app_extract_office_blocks',
  {
    title: 'App Extract Office Blocks',
    description: 'Extract editable text blocks from .docx or .pptx while preserving layout metadata',
    inputSchema: { path: z.string() },
    _meta: APP_ONLY,
  },
  async ({ path: filePath }) => {
    const t0 = Date.now();
    const resolved = resolveUserPath(filePath);
    appendOfficeEditLog('extract_start', { path: filePath, resolved });
    if (!resolved) {
      appendOfficeEditLog('extract_fail', { path: filePath, error: '路径为空', elapsedMs: Date.now() - t0 });
      return { isError: true, content: [{ type: 'text', text: '路径为空' }], structuredContent: { ok: false, error: '路径为空' } };
    }
    const res = await pyWorker.run(['extract_blocks', resolved], 30000);
    appendOfficeEditLog(res?.ok ? 'extract_ok' : 'extract_fail', {
      resolved,
      ok: Boolean(res?.ok),
      blocks: res?.blocks?.length ?? 0,
      totalBlocks: res?.totalBlocks ?? 0,
      truncated: Boolean(res?.truncated),
      sizeBytes: res?.sizeBytes ?? null,
      error: res?.ok ? undefined : String(res?.error || 'ERR'),
      elapsedMs: Date.now() - t0,
    });
    return { isError: !res?.ok, content: [{ type: 'text', text: res?.ok ? `blocks=${res.blocks?.length ?? 0}` : String(res?.error || 'ERR') }], structuredContent: res };
  },
);

server.registerTool(
  'app_apply_office_edits',
  {
    title: 'App Apply Office Edits',
    description: 'Apply in-place text edits to .docx or .pptx preserving original formatting',
    inputSchema: {
      path: z.string(),
      edits: z.array(z.object({ id: z.string(), text: z.string() })),
    },
    _meta: APP_ONLY,
  },
  async ({ path: filePath, edits }) => {
    const t0 = Date.now();
    const resolved = resolveUserPath(filePath);
    appendOfficeEditLog('apply_start', { path: filePath, resolved, editCount: Array.isArray(edits) ? edits.length : 0 });
    if (!resolved) {
      appendOfficeEditLog('apply_fail', { path: filePath, error: '路径为空', elapsedMs: Date.now() - t0 });
      return { isError: true, content: [{ type: 'text', text: '路径为空' }], structuredContent: { ok: false, error: '路径为空' } };
    }
    // 借鉴 WorkBuddy 写前备份理念：二进制文档写盘前留一份轻量 .bak 到插件数据目录
    try {
      if (fs.existsSync(resolved)) {
        const bakDir = path.join(DATA_DIR, 'backups');
        fs.mkdirSync(bakDir, { recursive: true });
        fs.copyFileSync(resolved, path.join(bakDir, `${path.basename(resolved)}.bak`));
      }
    } catch {
      // 备份失败不阻塞正常保存
    }
    const res = await pyWorker.run(['apply_edits', resolved, JSON.stringify(edits)], 60000);
    if (res?.ok) {
      const ext = path.extname(resolved).toLowerCase();
      invalidatePoolByPath(resolved);
      rememberPathCache(resolved);
      recordRecent({ filePath: resolved, name: path.basename(resolved), ext, kind: detectKindByExt(ext), size: res.sizeBytes || 0 });
    }
    appendOfficeEditLog(res?.ok ? 'apply_ok' : 'apply_fail', {
      resolved,
      ok: Boolean(res?.ok),
      updated: res?.updated ?? 0,
      sizeBytes: res?.sizeBytes ?? null,
      mtimeMs: res?.mtimeMs ?? null,
      error: res?.ok ? undefined : String(res?.error || 'ERR'),
      elapsedMs: Date.now() - t0,
    });
    return { isError: !res?.ok, content: [{ type: 'text', text: res?.ok ? `updated=${res.updated}` : String(res?.error || 'ERR') }], structuredContent: res };
  },
);

server.registerTool(
  'app_log_office_edit',
  {
    title: 'App Log Office Edit Event',
    description: 'Append structured client-side office edit diagnostic event to office-edit.log',
    inputSchema: {
      stage: z.string(),
      detail: z.record(z.any()).optional(),
    },
    _meta: APP_ONLY,
  },
  async ({ stage, detail }) => {
    appendOfficeEditLog(`ui:${stage}`, detail || {});
    return { content: [{ type: 'text', text: 'ok' }], structuredContent: { ok: true, logPath: OFFICE_EDIT_LOG } };
  },
);

server.registerTool(
  'app_upload_document',
  {
    title: 'App Upload Document',
    description: 'Save dropped/blob document and open for preview',
    inputSchema: { filename: z.string(), base64Data: z.string(), force: z.boolean().optional(), fromFileViewer: z.boolean().optional() },
    _meta: APP_ONLY,
  },
  async ({ filename, base64Data, force, fromFileViewer }) => {
    ensureDirs();
    const displayName = path.basename(filename || 'document.pdf');
    const safeBase = displayName.replace(/[<>:"/\\|?*]/g, '_');
    const ext = path.extname(safeBase).toLowerCase();
    if (!ALL_DOC_EXTS.has(ext)) {
      return { isError: true, content: [{ type: 'text', text: `暂不支持 (${ext})` }], structuredContent: { ok: false, error: `暂不支持 (${ext})` } };
    }
    const buf = Buffer.from(base64Data, 'base64');
    if (buf.length === 0 || buf.length > 60 * 1024 * 1024) {
      return { isError: true, content: [{ type: 'text', text: '文件为空或超过 60 MB' }], structuredContent: { ok: false, error: '文件为空或超过 60 MB' } };
    }
    const hash = crypto.createHash('sha256').update(buf).digest('hex').slice(0, 12);
    const stem = path.basename(safeBase, ext).slice(0, 60);
    const targetDir = fromFileViewer ? path.join(DATA_DIR, 'fileview') : UPLOADS_DIR;
    fs.mkdirSync(targetDir, { recursive: true });
    const outPath = path.join(targetDir, `${stem}_${hash}${ext}`);
    if (!fs.existsSync(outPath) || fs.statSync(outPath).size !== buf.length) fs.writeFileSync(outPath, buf);
    const res = await prepareDocument(outPath, { force: Boolean(force), displayName });
    if (!res.ok) return { isError: true, content: [{ type: 'text', text: res.error || '转换失败' }], structuredContent: { ok: false, error: res.error || '转换失败' } };
    const compact = compactDocMeta(res);
    return {
      content: [{ type: 'text', text: JSON.stringify({ ok: true, docId: compact.docId }) }],
      structuredContent: { ok: true, mode: 'viewer', doc: compact, viewMode: compact.defaultViewMode, initialPageImage: null, recent: getRecentWithStatus() },
    };
  },
);

server.registerTool(
  'app_upload_chunk_init',
  { title: 'App Upload Chunk Init', description: 'Init chunked upload', inputSchema: { filename: z.string() }, _meta: APP_ONLY },
  async ({ filename }) => {
    ensureDirs();
    const displayName = path.basename(filename || 'document.pdf');
    const safeBase = displayName.replace(/[<>:"/\\|?*]/g, '_');
    const ext = path.extname(safeBase).toLowerCase();
    const sessionId = crypto.randomBytes(8).toString('hex');
    const tmpPath = path.join(UPLOADS_DIR, `${path.basename(safeBase, ext).slice(0, 60)}_${sessionId}${ext}`);
    fs.writeFileSync(tmpPath, Buffer.alloc(0));
    uploadSessions.set(sessionId, { displayName, tmpPath, ext, bytes: 0 });
    return { content: [{ type: 'text', text: JSON.stringify({ ok: true, sessionId }) }], structuredContent: { ok: true, sessionId } };
  },
);

server.registerTool(
  'app_upload_chunk_part',
  { title: 'App Upload Chunk Part', description: 'Append chunk', inputSchema: { sessionId: z.string(), base64Data: z.string() }, _meta: APP_ONLY },
  async ({ sessionId, base64Data }) => {
    const sess = uploadSessions.get(sessionId);
    if (!sess) return { isError: true, content: [{ type: 'text', text: '会话不存在' }] };
    const buf = Buffer.from(base64Data, 'base64');
    sess.bytes += buf.length;
    fs.appendFileSync(sess.tmpPath, buf);
    return { content: [{ type: 'text', text: JSON.stringify({ ok: true, bytes: sess.bytes }) }], structuredContent: { ok: true, bytes: sess.bytes } };
  },
);

server.registerTool(
  'app_upload_chunk_finish',
  { title: 'App Upload Chunk Finish', description: 'Finish chunked upload', inputSchema: { sessionId: z.string(), force: z.boolean().optional() }, _meta: APP_ONLY },
  async ({ sessionId, force }) => {
    const sess = uploadSessions.get(sessionId);
    if (!sess) return { isError: true, content: [{ type: 'text', text: '会话不存在' }] };
    uploadSessions.delete(sessionId);
    const res = await prepareDocument(sess.tmpPath, { force: Boolean(force), displayName: sess.displayName });
    if (!res.ok) return { isError: true, content: [{ type: 'text', text: res.error || '转换失败' }], structuredContent: { ok: false, error: res.error || '转换失败' } };
    const compact = compactDocMeta(res);
    return {
      content: [{ type: 'text', text: JSON.stringify({ ok: true, docId: compact.docId }) }],
      structuredContent: { ok: true, mode: 'viewer', doc: compact, viewMode: compact.defaultViewMode, initialPageImage: null, recent: getRecentWithStatus() },
    };
  },
);

server.registerTool(
  'app_find_local_file',
  {
    title: 'App Find Local File (Compat)',
    description: 'Compat wrapper using async locator',
    inputSchema: {
      fileName: z.string(),
      resourceUri: z.string().optional(),
      sizeBytes: z.number().optional(),
    },
    _meta: APP_ONLY,
  },
  async ({ fileName, resourceUri, sizeBytes }) => {
    const res = await locateAndMatchAsync({
      fileName,
      resourceUri: resourceUri || null,
      sizeBytes: typeof sizeBytes === 'number' ? sizeBytes : null,
    });
    appendOfficeEditLog('find_local', {
      fileName,
      sizeBytes: typeof sizeBytes === 'number' ? sizeBytes : null,
      matchesCount: res.nameMatches.length,
      exactCount: res.exactMatches.length,
      cacheHit: Boolean(res.cacheHit),
      uriCacheHit: Boolean(res.uriCacheHit),
      elapsedMs: res.elapsedMs,
    });
    return {
      content: [{ type: 'text', text: JSON.stringify({ ok: true, matches: res.nameMatches.length, exact: res.exactMatches.length }) }],
      structuredContent: {
        ok: true,
        fileName,
        matches: res.nameMatches,
        exactMatches: res.exactMatches,
        cacheHit: Boolean(res.cacheHit),
        uriCacheHit: Boolean(res.uriCacheHit),
        elapsedMs: res.elapsedMs,
        searchRoots: loadSettings().searchRoots,
      },
    };
  },
);

const transport = new StdioServerTransport();
await server.connect(transport);

// MCP 连接建立后后台异步预热 Python Worker（不阻塞首屏握手）
if (process.env.FILE_STUDIO_NO_PREWARM !== '1') {
  pyWorker.ensureStarted().catch(() => {});
}
