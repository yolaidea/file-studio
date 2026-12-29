import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from './mcp-lite';

const BOOT_T0 = performance.now();
let firstBootMs: number | null = null;
let bootPerfShown = false;

const ICONS = {
  home: '<svg class="ico" viewBox="0 0 24 24"><path d="M4 6h16M4 12h16M4 18h16"/></svg>',
  sidebar: '<svg class="ico" viewBox="0 0 24 24"><rect x="3" y="4" width="18" height="16" rx="2"/><path d="M9 4v16"/></svg>',
  edit: '<svg class="ico" viewBox="0 0 24 24"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4z"/></svg>',
  search: '<svg class="ico" viewBox="0 0 24 24"><circle cx="11" cy="11" r="7"/><path d="m20 20-3.5-3.5"/></svg>',
  copy: '<svg class="ico" viewBox="0 0 24 24"><rect x="9" y="9" width="12" height="12" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>',
  bolt: '<svg class="ico ico-sm" viewBox="0 0 24 24"><path d="M13 2 4 14h7l-1 8 9-12h-7z"/></svg>',
  office: '<svg class="ico ico-sm" viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M8 13h8M8 17h5"/></svg>',
  refresh: '<svg class="ico" viewBox="0 0 24 24"><path d="M21 12a9 9 0 1 1-2.6-6.4L21 8"/><path d="M21 3v5h-5"/></svg>',
  external: '<svg class="ico" viewBox="0 0 24 24"><path d="M14 3h7v7"/><path d="M10 14 21 3"/><path d="M19 14v5a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7a2 2 0 0 1 2-2h5"/></svg>',
  folder: '<svg class="ico" viewBox="0 0 24 24"><path d="M3 7a2 2 0 0 1 2-2h5l2 2h7a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z"/></svg>',
  fileLg: '<svg class="ico ico-lg" viewBox="0 0 24 24"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6M8 13h8M8 17h6"/></svg>',
  uploadLg: '<svg class="ico ico-lg" viewBox="0 0 24 24"><path d="M12 16V4m0 0-4 4m4-4 4 4"/><path d="M4 16v3a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-3"/></svg>',
  pin: '<svg class="ico" viewBox="0 0 24 24"><path d="M12 17v5"/><path d="M9 10.76a2 2 0 0 1-1.11 1.79l-1.78.9A2 2 0 0 0 5 15.24V16a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1v-.76a2 2 0 0 0-1.11-1.79l-1.78-.9A2 2 0 0 1 15 10.76V7a1 1 0 0 1 1-1 1 1 0 0 0 0-2H8a1 1 0 0 0 0 2 1 1 0 0 1 1 1z"/></svg>',
  warn: '<svg class="ico" viewBox="0 0 24 24"><path d="M10.3 3.9 1.8 18a2 2 0 0 0 1.7 3h17a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0z"/><path d="M12 9v4M12 17h.01"/></svg>',
};
import {
  arrayBufferToBase64,
  base64ToArrayBuffer,
  highlightDomMatches,
  isInstantExt,
  mountInstantDocx,
  mountInstantExcel,
  mountInstantPptx,
  type ExcelController,
  type InstantSource,
  type PptxController,
} from './office-instant';

interface PageSize {
  w: number;
  h: number;
}

interface TocItem {
  level: number;
  title: string;
  page: number;
}

interface DocMeta {
  docId: string;
  fileName: string;
  filePath: string;
  ext: string;
  fileType: 'pdf' | 'word' | 'ppt' | 'excel' | 'unknown';
  defaultViewMode: 'scroll' | 'slide';
  pageCount: number;
  pageSizes: PageSize[];
  toc: TocItem[];
  engine: string;
  cached: boolean;
  convertedMs: number;
  sizeBytes: number;
  mtimeMs: number;
}

interface RecentItem {
  docId: string;
  fileName: string;
  filePath: string;
  ext: string;
  fileType: string;
  pageCount: number;
  sizeBytes: number;
  openedAt: string;
  exists?: boolean;
}

interface SearchMatchPage {
  page: number;
  count: number;
  snippet: string;
  rects: Array<[number, number, number, number]>;
}

interface InitialImage {
  page: number;
  quality: 'thumb' | 'normal' | 'hd';
  dataUrl: string;
  width: number;
  height: number;
}

interface InstantFileInfo {
  ok: boolean;
  fileName: string;
  filePath: string;
  ext: string;
  fileType: 'word' | 'ppt' | 'excel' | 'pdf' | 'unknown';
  sizeBytes: number;
  mtimeMs: number;
  canInstant: boolean;
  chunkSize: number;
  chunkCount: number;
  defaultViewMode: 'scroll' | 'slide';
}

const app = new App({ name: 'file-studio-office', version: '1.0.0' }, {});
const root = document.getElementById('app')!;

function escapeHtml(str: string): string {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function formatBytes(bytes: number): string {
  if (!bytes || bytes < 0) return '0 B';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function formatTime(iso: string): string {
  if (!iso) return '';
  try {
    const d = new Date(iso);
    const pad = (n: number) => String(n).padStart(2, '0');
    return `${d.getMonth() + 1}/${d.getDate()} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
  } catch {
    return '';
  }
}

function typeLabel(t: string): string {
  switch (t) {
    case 'pdf': return 'PDF';
    case 'word': return 'WORD';
    case 'ppt': return 'PPT';
    case 'excel': return 'EXCEL';
    default: return 'DOC';
  }
}

function getExtFromName(name: string): string {
  const m = String(name || '').toLowerCase().match(/(\.[a-z0-9]+)$/);
  return m ? m[1] : '';
}

function detectTypeFromExt(ext: string): 'pdf' | 'word' | 'ppt' | 'excel' | 'unknown' {
  const e = ext.toLowerCase();
  if (e === '.pdf') return 'pdf';
  if (['.docx', '.doc', '.rtf', '.odt'].includes(e)) return 'word';
  if (['.pptx', '.ppt', '.odp'].includes(e)) return 'ppt';
  if (['.xlsx', '.xls', '.xlsm', '.ods'].includes(e)) return 'excel';
  return 'unknown';
}

function extractPayload(res: any): any {
  if (res?.structuredContent && typeof res.structuredContent === 'object') {
    return res.structuredContent;
  }
  const text = res?.content?.find?.((c: any) => c?.type === 'text')?.text;
  if (typeof text === 'string' && text.trim().startsWith('{')) {
    try {
      return JSON.parse(text);
    } catch {
      // ignore
    }
  }
  return null;
}

// ==========================================
// Concurrency queue (keep <= 3 calls in flight)
// ==========================================
const MAX_CONCURRENT = 3;
let inFlight = 0;
const queue: Array<() => void> = [];

function runQueued<T>(fn: () => Promise<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    const exec = () => {
      inFlight++;
      fn()
        .then(resolve, reject)
        .finally(() => {
          inFlight--;
          const next = queue.shift();
          if (next) next();
        });
    };
    if (inFlight < MAX_CONCURRENT) exec();
    else queue.push(exec);
  });
}

// ==========================================
// Global UI State
// ==========================================
let screenMode: 'loading' | 'converting' | 'home' | 'viewer' | 'instant' | 'error' = 'loading';
let receivedHostEvent = false;
let currentDoc: DocMeta | null = null;
let currentInstant: InstantSource | null = null;
let recentDocs: RecentItem[] = [];
let lastErrorMsg = '';
let lastRequestedPath = '';
let activeOpaqueFile: { name: string; resourceUri: string } | null = null;
let pendingOpaqueFile: { name: string; resourceUri: string } | null = null;

// Instant viewer controllers
let pptxCtrl: PptxController | null = null;
let excelCtrl: ExcelController | null = null;
let instantPptMode: 'slide' | 'list' = 'slide';
let instantPage = 1;
let instantTotalPages = 1;
let instantZoom = 1.0;
let instantSearchVisible = false;
let instantSearchQuery = '';
let instantSearchHits = 0;
let resizeTimer: number | null = null;

interface EditableBlock {
  id: string;
  label: string;
  text: string;
}
let editDrawerOpen = false;
let inlineEditActive = false;
let inlineBoundCount = 0;
let editBlocks: EditableBlock[] = [];
let editFilterQuery = '';
let editTruncated = false;
let editLoading = false;
let editSaving = false;
let editBindPending = false;
let editBindCandidates: LocalMatch[] = [];
let editBindReason = '';
let editBindInputVal = '';
let editActiveFileKey = '';
const pendingEdits = new Map<string, string>();

function resetOfficeEditState(keepOpen = false) {
  if (!keepOpen) {
    editDrawerOpen = false;
    inlineEditActive = false;
    inlineBoundCount = 0;
    clearInlineEditableDom();
  }
  editBlocks = [];
  editFilterQuery = '';
  editTruncated = false;
  editLoading = false;
  editSaving = false;
  editBindPending = false;
  editBindCandidates = [];
  editBindReason = '';
  editBindInputVal = '';
  editActiveFileKey = '';
  pendingEdits.clear();
}

function logOfficeEdit(stage: string, detail: Record<string, unknown> = {}) {
  app
    .callServerTool({
      name: 'app_log_office_edit',
      arguments: { stage, detail },
    })
    .catch(() => {
      // ignore logging error
    });
}

function isEditableOfficeExt(ext: string): boolean {
  const e = String(ext || '').toLowerCase();
  return e === '.docx' || e === '.pptx';
}

function getActiveEditableFilePath(): string | null {
  if (screenMode === 'instant') return currentInstant?.filePath || null;
  if (screenMode === 'viewer') return currentDoc?.filePath || null;
  return null;
}

function getActiveEditableFileInfo(): { fileName: string; ext: string; sizeBytes: number; filePath?: string } | null {
  if (screenMode === 'instant' && currentInstant) {
    return {
      fileName: currentInstant.fileName,
      ext: currentInstant.ext,
      sizeBytes: currentInstant.sizeBytes,
      filePath: currentInstant.filePath,
    };
  }
  if (screenMode === 'viewer' && currentDoc) {
    return {
      fileName: currentDoc.fileName,
      ext: currentDoc.ext,
      sizeBytes: currentDoc.sizeBytes,
      filePath: currentDoc.filePath,
    };
  }
  return null;
}

// PDF / Office viewer state
let currentPage = 1;
let viewMode: 'scroll' | 'slide' = 'scroll';
let zoom = 1.0;
let hdMode = false;
let sidebarOpen = false;
let sidebarTab: 'thumbs' | 'toc' | 'search' = 'thumbs';

let searchQuery = '';
let searchResults: SearchMatchPage[] = [];
let searchTotalMatches = 0;
let searchHighlightMap = new Map<number, Array<[number, number, number, number]>>();
let searchBarVisible = false;

const pageImgCache = new Map<string, string>();
const pageImgInFlight = new Map<string, Promise<string | null>>();

let scrollObserver: IntersectionObserver | null = null;
let thumbObserver: IntersectionObserver | null = null;
let toastTimer: number | null = null;
let isBusyOpening = false;

function showToast(msg: string, isError = false) {
  let el = document.getElementById('toast');
  if (!el) {
    el = document.createElement('div');
    el.id = 'toast';
    el.className = 'toast';
    document.body.appendChild(el);
  }
  el.textContent = msg;
  el.className = `toast show${isError ? ' err' : ''}`;
  if (toastTimer) window.clearTimeout(toastTimer);
  toastTimer = window.setTimeout(() => {
    el?.classList.remove('show');
  }, 2400);
}

function cleanupObservers() {
  if (scrollObserver) {
    scrollObserver.disconnect();
    scrollObserver = null;
  }
  if (thumbObserver) {
    thumbObserver.disconnect();
    thumbObserver = null;
  }
}

function cleanupInstantControllers() {
  if (pptxCtrl) {
    try {
      pptxCtrl.destroy();
    } catch {
      // ignore
    }
    pptxCtrl = null;
  }
  excelCtrl = null;
}

function renderBusyOverlay(message: string) {
  let el = document.getElementById('busy-overlay');
  if (!el) {
    el = document.createElement('div');
    el.id = 'busy-overlay';
    el.className = 'busy-overlay';
    document.body.appendChild(el);
  }
  el.innerHTML = `<div class="busy-card"><div class="spinner"></div><div class="busy-text">${escapeHtml(message)}</div></div>`;
  el.classList.add('visible');
}

function removeBusyOverlay() {
  document.getElementById('busy-overlay')?.classList.remove('visible');
}

async function fetchPageImage(
  docId: string,
  page: number,
  quality: 'thumb' | 'normal' | 'hd',
): Promise<string | null> {
  const key = `${docId}:${page}:${quality}`;
  if (pageImgCache.has(key)) return pageImgCache.get(key)!;
  if (pageImgInFlight.has(key)) return pageImgInFlight.get(key)!;

  const p = runQueued(async () => {
    const res = await app.callServerTool({
      name: 'app_render_page',
      arguments: { docId, page, quality },
    });
    const sc = extractPayload(res);
    if (sc?.ok && sc.dataUrl) {
      pageImgCache.set(key, sc.dataUrl);
      return sc.dataUrl as string;
    }
    return null;
  })
    .catch((err) => {
      console.error('app_render_page failed:', err);
      return null;
    })
    .finally(() => {
      pageImgInFlight.delete(key);
    });

  pageImgInFlight.set(key, p);
  return p;
}

function getPageQuality(): 'normal' | 'hd' {
  return hdMode || zoom >= 1.55 ? 'hd' : 'normal';
}

// ==========================================
// Fast Chunked Local Binary Fetch (for Instant Path Mode)
// ==========================================
async function fetchLocalFileArrayBuffer(info: InstantFileInfo): Promise<ArrayBuffer> {
  const total = info.sizeBytes;
  const chunkSize = info.chunkSize || 512 * 1024;
  const out = new Uint8Array(total);
  const tasks: Array<Promise<void>> = [];

  for (let offset = 0; offset < total; offset += chunkSize) {
    const len = Math.min(chunkSize, total - offset);
    const off = offset;
    tasks.push(
      runQueued(async () => {
        const res = await app.callServerTool({
          name: 'app_read_file_chunk',
          arguments: { path: info.filePath, offset: off, length: len },
        });
        const sc = extractPayload(res);
        if (!sc?.ok || typeof sc.base64 !== 'string') {
          throw new Error('读取文件分片失败');
        }
        const chunkBuf = new Uint8Array(base64ToArrayBuffer(sc.base64));
        out.set(chunkBuf, off);
      }),
    );
  }

  await Promise.all(tasks);
  return out.buffer;
}

// ==========================================
// Open Flows (Instant First + Optional Office High-Fidelity)
// ==========================================
async function openInstantFromInfo(info: InstantFileInfo, initialPptView?: 'scroll' | 'slide') {
  if (isBusyOpening) return;
  if (firstBootMs === null) firstBootMs = Math.max(0, Math.round(performance.now() - BOOT_T0));
  isBusyOpening = true;
  receivedHostEvent = true;
  activeOpaqueFile = null;
  const t0 = performance.now();

  if (screenMode === 'loading' || screenMode === 'converting') {
    screenMode = 'converting';
    root.innerHTML = `<div class="center-loading"><div class="spinner"></div><div>极速加载文档...</div><div class="sub-path">${escapeHtml(info.fileName)}</div></div>`;
  } else {
    renderBusyOverlay(`正在极速加载 ${info.fileName}...`);
  }

  try {
    const arrayBuffer = await fetchLocalFileArrayBuffer(info);
    const elapsedMs = Math.max(1, Math.round(performance.now() - t0));
    const src: InstantSource = {
      fileName: info.fileName,
      ext: info.ext,
      fileType: info.fileType as 'word' | 'ppt' | 'excel',
      sizeBytes: info.sizeBytes,
      arrayBuffer,
      filePath: info.filePath,
      elapsedMs,
    };
    if (initialPptView) {
      instantPptMode = initialPptView === 'scroll' ? 'list' : 'slide';
    } else {
      instantPptMode = 'slide';
    }
    await enterInstantViewer(src);
  } catch (err) {
    // Seamless fallback to Office engine if instant fails
    console.warn('Instant load failed, falling back to Office engine:', err);
    isBusyOpening = false;
    removeBusyOverlay();
    await openPathOffice(info.filePath, false);
    return;
  } finally {
    isBusyOpening = false;
    removeBusyOverlay();
  }
}

async function uploadBufferChunked(filename: string, buf: ArrayBuffer, force = false): Promise<any> {
  const initRes = await app.callServerTool({
    name: 'app_upload_chunk_init',
    arguments: { filename },
  });
  const initSc = extractPayload(initRes);
  if (!initSc?.ok || !initSc.sessionId) {
    throw new Error(initSc?.error || '初始化分片上传失败');
  }
  const sessionId = String(initSc.sessionId);
  const bytes = new Uint8Array(buf);
  const step = 480 * 1024;
  for (let off = 0; off < bytes.length; off += step) {
    const slice = bytes.subarray(off, Math.min(bytes.length, off + step));
    let bin = '';
    for (let i = 0; i < slice.length; i += 0x8000) {
      bin += String.fromCharCode(...slice.subarray(i, i + 0x8000));
    }
    const partRes = await app.callServerTool({
      name: 'app_upload_chunk_part',
      arguments: { sessionId, base64Data: btoa(bin) },
    });
    const partSc = extractPayload(partRes);
    if (!partSc?.ok) {
      throw new Error('上传分片失败');
    }
  }
  const finRes = await app.callServerTool({
    name: 'app_upload_chunk_finish',
    arguments: { sessionId, force },
  });
  return extractPayload(finRes);
}

interface LocalMatch {
  filePath: string;
  fileName: string;
  ext: string;
  sizeBytes: number;
  mtimeMs: number;
}

function renderLargeFilePicker(fileName: string, matches: LocalMatch[], rawErr: string, forceOffice: boolean) {
  cleanupObservers();
  cleanupInstantControllers();
  screenMode = 'error';

  const listHtml =
    matches.length > 0
      ? `
        <div class="section-head">在本地找到 ${matches.length} 个同名文件，点击直接打开（无 10 MiB 限制）：</div>
        <div class="recent-list">
          ${matches
            .map(
              (m) => `
            <div class="recent-item" data-pick-local="${escapeHtml(m.filePath)}">
              <span class="type-pill t-${escapeHtml(detectTypeFromExt(m.ext))}">${typeLabel(detectTypeFromExt(m.ext))}</span>
              <div class="recent-info">
                <div class="recent-name" title="${escapeHtml(m.filePath)}">${escapeHtml(m.fileName)}</div>
                <div class="recent-sub">${escapeHtml(m.filePath)}</div>
              </div>
              <div class="recent-meta">
                <span>${formatBytes(m.sizeBytes)}</span>
                <span>${formatTime(new Date(m.mtimeMs).toISOString())}</span>
              </div>
            </div>
          `,
            )
            .join('')}
        </div>
      `
      : `<div class="empty-hint">未在常见目录自动扫到 <code>${escapeHtml(fileName)}</code>。你可以直接把它拖进本窗口、粘贴路径，或添加一次该文件所在的常用根目录（以后同盘大文件自动秒开）。</div>`;

  root.innerHTML = `
    <div class="home-shell">
      <div class="large-box">
        <div class="large-title">📦 大文件本地直读模式（突破 Antigravity 10 MiB 通道限制）</div>
        <div class="large-sub">Antigravity 宿主文件链接通道单文件上限为 10 MiB；本插件已自动切到本地直读通道，支持最高 300 MB 大文件流畅预览。</div>
        ${listHtml}
        <form class="open-form" id="large-open-form" style="margin-top:8px">
          <input type="text" id="large-path-input" placeholder="直接粘贴 ${escapeHtml(fileName)} 的完整路径..." autocomplete="off" />
          <button type="submit" class="btn btn-primary">打开</button>
        </form>
        <div class="err-actions" style="margin-top:6px;flex-wrap:wrap">
          <label class="btn" style="cursor:pointer">
            选择该本地文件（无 10 MiB 限制）
            <input type="file" id="large-file-picker" accept=".pdf,.doc,.docx,.rtf,.odt,.ppt,.pptx,.odp,.xls,.xlsx,.xlsm,.ods" style="display:none" />
          </label>
          <button class="btn" id="btn-toggle-add-root">添加常用搜索目录</button>
          <button class="btn" id="btn-go-home">返回首页</button>
        </div>
        <form class="open-form hidden" id="add-root-form" style="margin-top:6px">
          <input type="text" id="add-root-input" placeholder="输入常用文档根目录（如 F:\\ 或 D:\\Docs）" autocomplete="off" />
          <button type="submit" class="btn btn-primary">记住并重搜</button>
        </form>
        <details style="margin-top:6px;font-size:11px;color:var(--color-text-tertiary,#888)">
          <summary style="cursor:pointer">技术详情</summary>
          <div style="margin-top:4px;word-break:break-all">${escapeHtml(rawErr)}</div>
        </details>
      </div>
    </div>
  `;

  root.querySelectorAll<HTMLElement>('[data-pick-local]').forEach((el) => {
    el.addEventListener('click', () => {
      const fp = el.getAttribute('data-pick-local');
      if (fp) openPathSmart(fp, forceOffice);
    });
  });

  document.getElementById('large-open-form')?.addEventListener('submit', (e) => {
    e.preventDefault();
    const inp = document.getElementById('large-path-input') as HTMLInputElement | null;
    if (inp?.value) openPathSmart(inp.value, forceOffice);
  });

  const picker = document.getElementById('large-file-picker') as HTMLInputElement | null;
  picker?.addEventListener('change', () => {
    const f = picker.files?.[0];
    if (f) handleDroppedFile(f);
  });

  document.getElementById('btn-toggle-add-root')?.addEventListener('click', () => {
    const form = document.getElementById('add-root-form');
    form?.classList.toggle('hidden');
    if (form && !form.classList.contains('hidden')) {
      (document.getElementById('add-root-input') as HTMLInputElement | null)?.focus();
    }
  });

  document.getElementById('add-root-form')?.addEventListener('submit', async (e) => {
    e.preventDefault();
    const inp = document.getElementById('add-root-input') as HTMLInputElement | null;
    const dir = inp?.value?.trim();
    if (!dir) {
      showToast('请输入常用文档根目录', true);
      return;
    }
    const res = await app.callServerTool({
      name: 'app_manage_search_roots',
      arguments: { action: 'add', dir },
    });
    const sc = extractPayload(res);
    if (sc?.ok) {
      showToast('已记住目录，正在重新定位文件...');
      const findRes = await app.callServerTool({
        name: 'app_find_local_file',
        arguments: { fileName },
      });
      const fsc = extractPayload(findRes);
      const nextMatches: LocalMatch[] = Array.isArray(fsc?.matches) ? fsc.matches : [];
      if (nextMatches.length === 1) {
        await openPathSmart(nextMatches[0].filePath, forceOffice);
      } else {
        renderLargeFilePicker(fileName, nextMatches, rawErr, forceOffice);
      }
    } else {
      showToast(sc?.error || '添加目录失败', true);
    }
  });

  document.getElementById('btn-go-home')?.addEventListener('click', () => renderHome());
}

async function openOpaqueFile(file: { name: string; resourceUri: string }, forceOffice = false) {
  if (!file?.resourceUri) return;
  if (isBusyOpening) return;
  if (firstBootMs === null) firstBootMs = Math.max(0, Math.round(performance.now() - BOOT_T0));
  isBusyOpening = true;
  receivedHostEvent = true;
  activeOpaqueFile = file;
  pendingOpaqueFile = null;
  const t0 = performance.now();

  const ext = getExtFromName(file.name);
  const fType = detectTypeFromExt(ext);
  const useInstant = !forceOffice && isInstantExt(ext);

  if (screenMode === 'loading' || screenMode === 'converting' || screenMode === 'error') {
    screenMode = 'converting';
    root.innerHTML = useInstant
      ? `<div class="center-loading"><div class="spinner"></div><div>⚡ 正在极速打开文档...</div><div class="sub-path">${escapeHtml(file.name)}</div></div>`
      : `<div class="center-loading"><div class="spinner"></div><div>🎨 正在调用本机 Office 高保真转换...</div><div class="sub-path">${escapeHtml(file.name)}</div><div class="sub-path" style="opacity:0.75">首次 Office 转换约需 5–30 秒，转换后会自动缓存</div></div>`;
  } else {
    renderBusyOverlay(
      useInstant
        ? `⚡ 正在极速打开 ${file.name}...`
        : `🎨 正在调用本机 Office 高保真转换 ${file.name}...`,
    );
  }

  try {
    const readRes = await app.readServerResource({ uri: file.resourceUri });
    const first = readRes?.contents?.[0] as { blob?: string; text?: string } | undefined;
    let base64Data = first?.blob || '';
    if (!base64Data && typeof first?.text === 'string') {
      const bytes = new TextEncoder().encode(first.text);
      base64Data = arrayBufferToBase64(bytes.buffer);
    }
    if (!base64Data) {
      throw new Error('宿主返回的文件内容为空');
    }

    if (useInstant && (fType === 'word' || fType === 'ppt' || fType === 'excel')) {
      const arrayBuffer = base64ToArrayBuffer(base64Data);
      const elapsedMs = Math.max(1, Math.round(performance.now() - t0));
      const src: InstantSource = {
        fileName: file.name,
        ext,
        fileType: fType,
        sizeBytes: arrayBuffer.byteLength,
        arrayBuffer,
        base64Data,
        opaqueFile: file,
        elapsedMs,
      };
      instantPptMode = 'slide';
      try {
        await enterInstantViewer(src);
        return;
      } catch (instantErr) {
        console.warn('Instant render failed, falling back to Office:', instantErr);
        // Fall through to backend Office conversion
      }
    }

    // Backend PDF / Office conversion path
    const res = await app.callServerTool({
      name: 'app_upload_document',
      arguments: {
        filename: file.name,
        base64Data,
        force: forceOffice,
        fromFileViewer: true,
      },
    });
    const sc = extractPayload(res);
    if (sc?.ok && sc.doc) {
      if (sc.recent) recentDocs = sc.recent;
      enterViewer(sc.doc, 1, sc.viewMode || sc.doc.defaultViewMode, sc.initialPageImage || null);
      if (forceOffice) showToast('已切换到 Office 原版渲染');
    } else {
      throw new Error(sc?.error || '转换预览失败');
    }
  } catch (err) {
    const rawMsg = String(err);
    // Antigravity host caps antigravity-file:// resources/read at 10 MiB.
    // Automatically locate the same file locally via MCP server and stream via chunks / PyMuPDF!
    try {
      if (screenMode === 'converting' || screenMode === 'loading') {
        root.innerHTML = `<div class="center-loading"><div class="spinner"></div><div>📦 文件超过 10 MiB，正在自动定位本地文件直读...</div><div class="sub-path">${escapeHtml(file.name)}</div></div>`;
      } else {
        renderBusyOverlay(`📦 文件超过 10 MiB，正在自动定位本地文件 ${file.name}...`);
      }
      const findRes = await app.callServerTool({
        name: 'app_find_local_file',
        arguments: { fileName: file.name, resourceUri: file.resourceUri },
      });
      const fsc = extractPayload(findRes);
      const matches: LocalMatch[] = Array.isArray(fsc?.matches) ? fsc.matches : [];
      if (matches.length === 1) {
        isBusyOpening = false;
        removeBusyOverlay();
        await openPathSmart(matches[0].filePath, forceOffice);
        showToast('⚡ 已自动切换本地直读（不受 10 MiB 限制）');
        return;
      }
      isBusyOpening = false;
      removeBusyOverlay();
      renderLargeFilePicker(file.name, matches, rawMsg, forceOffice);
      return;
    } catch {
      lastErrorMsg = `无法读取或转换该文件：${rawMsg}`;
      lastRequestedPath = file.name;
      renderError();
    }
  } finally {
    isBusyOpening = false;
    removeBusyOverlay();
  }
}

async function openPathSmart(filePath: string, forceOffice = false) {
  const trimmed = filePath.trim();
  if (!trimmed) {
    showToast('请输入本地文件路径', true);
    return;
  }
  const ext = getExtFromName(trimmed.replace(/^["']|["']$/g, ''));
  if (!forceOffice && isInstantExt(ext)) {
    const inspectRes = await app.callServerTool({
      name: 'app_inspect_instant',
      arguments: { path: trimmed },
    });
    const info = extractPayload(inspectRes);
    if (info?.ok && info.canInstant) {
      if (info.recent) recentDocs = info.recent;
      await openInstantFromInfo(info);
      return;
    }
  }
  await openPathOffice(trimmed, forceOffice);
}

async function openPathOffice(filePath: string, force = false) {
  const trimmed = filePath.trim();
  if (!trimmed) {
    showToast('请输入本地文件路径', true);
    return;
  }
  if (isBusyOpening) return;
  isBusyOpening = true;
  activeOpaqueFile = null;
  renderBusyOverlay(`🎨 正在调用本机 Office / PyMuPDF 渲染...\n${trimmed}`);
  try {
    const res = await app.callServerTool({
      name: 'app_open_document',
      arguments: { path: trimmed, force },
    });
    const sc = extractPayload(res);
    if (sc?.ok && sc.doc) {
      if (sc.recent) recentDocs = sc.recent;
      if (force) {
        for (const k of Array.from(pageImgCache.keys())) {
          if (k.startsWith(`${sc.doc.docId}:`)) pageImgCache.delete(k);
        }
      }
      enterViewer(sc.doc, 1, sc.viewMode || sc.doc.defaultViewMode, null);
      showToast(force ? '已重新转换并刷新' : `已打开 ${sc.doc.fileName}`);
    } else {
      const msg = sc?.error || '打开文档失败';
      showToast(msg, true);
      if (!currentDoc && !currentInstant) {
        lastErrorMsg = msg;
        lastRequestedPath = trimmed;
        screenMode = 'error';
        renderError();
      }
    }
  } catch (err) {
    showToast(`打开失败: ${String(err)}`, true);
  } finally {
    isBusyOpening = false;
    removeBusyOverlay();
  }
}

async function handleDroppedFile(file: File) {
  if (isBusyOpening) return;
  const ext = getExtFromName(file.name);
  const fType = detectTypeFromExt(ext);
  const t0 = performance.now();

  if (isInstantExt(ext) && (fType === 'word' || fType === 'ppt' || fType === 'excel')) {
    isBusyOpening = true;
    renderBusyOverlay(`⚡ 正在极速打开 ${file.name}...`);
    try {
      const arrayBuffer = await file.arrayBuffer();
      const src: InstantSource = {
        fileName: file.name,
        ext,
        fileType: fType,
        sizeBytes: arrayBuffer.byteLength,
        arrayBuffer,
        elapsedMs: Math.max(1, Math.round(performance.now() - t0)),
      };
      instantPptMode = 'slide';
      await enterInstantViewer(src);
      showToast(`⚡ 已秒开 ${file.name}`);
      return;
    } catch (err) {
      console.warn('Instant drop failed, falling back:', err);
    } finally {
      isBusyOpening = false;
      removeBusyOverlay();
    }
  }

  isBusyOpening = true;
  renderBusyOverlay(`正在导入并转换 ${file.name}...`);
  try {
    const arrayBuf = await file.arrayBuffer();
    let sc: any;
    if (arrayBuf.byteLength > 480 * 1024) {
      sc = await uploadBufferChunked(file.name, arrayBuf, false);
    } else {
      const base64Data = arrayBufferToBase64(arrayBuf);
      const res = await app.callServerTool({
        name: 'app_upload_document',
        arguments: { filename: file.name, base64Data },
      });
      sc = extractPayload(res);
    }
    if (sc?.ok && sc.doc) {
      if (sc.recent) recentDocs = sc.recent;
      enterViewer(sc.doc, 1, sc.viewMode || sc.doc.defaultViewMode, sc.initialPageImage || null);
      showToast(`已导入并预览 ${sc.doc.fileName}`);
    } else {
      showToast(sc?.error || '导入预览失败', true);
    }
  } catch (err) {
    showToast(`导入失败: ${String(err)}`, true);
  } finally {
    isBusyOpening = false;
    removeBusyOverlay();
  }
}

async function switchInstantToOffice() {
  if (!currentInstant) return;
  const src = currentInstant;
  if (src.filePath) {
    await openPathOffice(src.filePath, false);
    return;
  }
  if (isBusyOpening) return;
  isBusyOpening = true;
  renderBusyOverlay(`🎨 正在调用本机 Office 高保真转换 ${src.fileName}...\n（首次约需 5–30 秒，之后缓存秒开）`);
  try {
    let sc: any;
    if (src.arrayBuffer.byteLength > 480 * 1024) {
      sc = await uploadBufferChunked(src.fileName, src.arrayBuffer, false);
    } else {
      const base64Data = src.base64Data || arrayBufferToBase64(src.arrayBuffer);
      const res = await app.callServerTool({
        name: 'app_upload_document',
        arguments: {
          filename: src.fileName,
          base64Data,
          fromFileViewer: Boolean(src.opaqueFile),
        },
      });
      sc = extractPayload(res);
    }
    if (sc?.ok && sc.doc) {
      if (sc.recent) recentDocs = sc.recent;
      enterViewer(sc.doc, 1, sc.viewMode || sc.doc.defaultViewMode, sc.initialPageImage || null);
      showToast('已切换为 Office 原版渲染');
    } else {
      showToast(sc?.error || 'Office 转换失败', true);
    }
  } catch (err) {
    showToast(`Office 转换失败: ${String(err)}`, true);
  } finally {
    isBusyOpening = false;
    removeBusyOverlay();
  }
}

// ==========================================
// Instant Viewer (Sub-second DOCX / PPTX / XLSX)
// ==========================================
async function enterInstantViewer(src: InstantSource) {
  cleanupObservers();
  cleanupInstantControllers();
  const nextKey = src.filePath || `${src.fileName}:${src.sizeBytes}`;
  if (editActiveFileKey !== nextKey) {
    resetOfficeEditState(false);
    editActiveFileKey = nextKey;
  }
  currentInstant = src;
  screenMode = 'instant';
  instantZoom = 1.0;
  instantPage = 1;
  instantTotalPages = 1;
  instantSearchVisible = false;
  instantSearchQuery = '';
  instantSearchHits = 0;

  renderInstantShell();

  const stage = document.getElementById('instant-stage');
  if (!stage) return;

  const tRender = performance.now();
  if (src.fileType === 'ppt') {
    pptxCtrl = await mountInstantPptx(stage, src.arrayBuffer, instantPptMode, (p, total) => {
      instantPage = p;
      instantTotalPages = total;
      updateInstantPaginationUi();
      if (inlineEditActive) window.setTimeout(() => bindInlineEditableDom(), 0);
    });
    instantTotalPages = pptxCtrl.slideCount;
    updateInstantPaginationUi();
  } else if (src.fileType === 'word') {
    const info = await mountInstantDocx(stage, src.arrayBuffer);
    instantTotalPages = info.pageCount;
    applyInstantDocxZoom();
  } else if (src.fileType === 'excel') {
    excelCtrl = mountInstantExcel(stage, src.arrayBuffer, (idx, names) => {
      renderExcelSheetTabs(idx, names);
    });
  }
  if (inlineEditActive && editBlocks.length) bindInlineEditableDom();
  else updateInlineEditUi();

  const renderMs = Math.max(0, Math.round(performance.now() - tRender));
  const perfParts: string[] = [];
  if (!bootPerfShown && firstBootMs !== null) {
    perfParts.push(`启 ${firstBootMs}ms`);
    bootPerfShown = true;
  }
  perfParts.push(`读 ${src.elapsedMs}ms`, `刷 ${renderMs}ms`);
  const msEl = document.getElementById('instant-ms');
  if (msEl) msEl.textContent = perfParts.join(' · ');
}

function renderInstantShell() {
  if (!currentInstant) return;
  const src = currentInstant;
  const isPpt = src.fileType === 'ppt';
  const isExcel = src.fileType === 'excel';

  root.innerHTML = `
    <div class="viewer-shell">
      <header class="toolbar">
        <div class="tb-left">
          <button class="tb-btn" id="btn-home" title="首页 / 最近文档">${ICONS.home}</button>
          <span class="type-pill t-${escapeHtml(src.fileType)}">${typeLabel(src.fileType)}</span>
          <span class="doc-name" title="${escapeHtml(src.filePath || src.fileName)}">${escapeHtml(src.fileName)}</span>
          <span class="engine-chip instant" title="纯前端本地即时渲染，无需启动 Office">${ICONS.bolt} 极速</span>
        </div>

        <div class="tb-center">
          ${
            isPpt
              ? `
            <button class="tb-btn" id="ins-prev" title="上一页 (←)">◀</button>
            <div class="page-jump">
              <input type="number" id="ins-page-input" min="1" max="${instantTotalPages}" value="${instantPage}" />
              <span id="ins-page-total">/ ${instantTotalPages}</span>
            </div>
            <button class="tb-btn" id="ins-next" title="下一页 (→)">▶</button>
            <span class="tb-sep"></span>
            <div class="seg">
              <button class="seg-btn ${instantPptMode === 'list' ? 'active' : ''}" id="ins-mode-list">滚动</button>
              <button class="seg-btn ${instantPptMode === 'slide' ? 'active' : ''}" id="ins-mode-slide">幻灯片</button>
            </div>
            <span class="tb-sep"></span>
          `
              : ''
          }
          <button class="tb-btn" id="ins-zoom-out" title="缩小 (-)">−</button>
          <span class="zoom-val" id="ins-zoom-val" title="点击重置 100%">${Math.round(instantZoom * 100)}%</span>
          <button class="tb-btn" id="ins-zoom-in" title="放大 (+)">+</button>
        </div>

        <div class="tb-right">
          ${
            isEditableOfficeExt(src.ext)
              ? `<button class="tb-btn ${inlineEditActive ? 'active' : ''}" id="ins-toggle-edit" title="直接在预览画面改字并保留原排版">${ICONS.edit} 改字</button>
                 <button class="tb-btn tb-save ${inlineEditActive ? '' : 'hidden'}" id="ins-inline-save" title="保存修改 (Ctrl+S)" ${pendingEdits.size ? '' : 'disabled'}>保存${pendingEdits.size ? ` (${pendingEdits.size})` : ''}</button>
                 <button class="tb-btn ${inlineEditActive ? '' : 'hidden'} ${editDrawerOpen ? 'active' : ''}" id="ins-toggle-drawer" title="展开/折叠文本块列表抽屉">列表</button>`
              : ''
          }
          <button class="tb-btn ${instantSearchVisible ? 'active' : ''}" id="ins-toggle-search" title="页内搜索 (Ctrl+F)">${ICONS.search}</button>
          <button class="tb-btn" id="ins-copy-text" title="复制文本">${ICONS.copy}</button>
          <button class="tb-btn office-switch" id="btn-to-office" title="调用本机 Microsoft Office / WPS 生成像素级原版排版">${ICONS.office} 原版</button>
          <button class="tb-btn" id="ins-refresh" title="重新读取文件">${ICONS.refresh}</button>
          ${
            src.filePath
              ? `<button class="tb-btn" id="ins-copy-path" title="复制本地绝对路径">路径</button>
                 <button class="tb-btn" id="ins-open-ext" title="用系统默认软件打开">${ICONS.external}</button>
                 <button class="tb-btn" id="ins-reveal" title="在资源管理器中定位">${ICONS.folder}</button>`
              : ''
          }
        </div>
      </header>

      <div class="search-bar ${instantSearchVisible ? '' : 'hidden'}" id="ins-search-bar">
        <form id="ins-search-form" class="search-form">
          <input type="text" id="ins-search-input" value="${escapeHtml(instantSearchQuery)}" placeholder="搜索当前文档关键词，回车高亮..." autocomplete="off" />
          <button type="submit" class="btn btn-primary">搜索</button>
          <span class="search-stat" id="ins-search-stat">${instantSearchQuery ? `命中 ${instantSearchHits} 处` : ''}</span>
          <button type="button" class="btn" id="ins-clear-search">清除</button>
        </form>
      </div>

      ${isExcel ? `<div class="sheet-bar" id="xlsx-sheet-bar"></div>` : ''}

      <div class="instant-body-wrap">
        <main class="stage-container instant-container" id="instant-container">
          ${
            isPpt && instantPptMode === 'slide'
              ? `<button class="slide-nav prev" id="ins-slide-prev" title="上一页 (←)">‹</button>
                 <button class="slide-nav next" id="ins-slide-next" title="下一页 (→ / Space)">›</button>`
              : ''
          }
          <div class="instant-stage instant-${src.fileType} ${isPpt ? `ppt-stage-${instantPptMode}` : ''}" id="instant-stage"></div>
        </main>
        <aside class="edit-drawer ${editDrawerOpen ? '' : 'hidden'}" id="edit-drawer">
          <div class="edit-drawer-head">
            <span class="edit-drawer-title">原地改字（保留原排版）</span>
            <div style="display:flex;gap:4px;">
              <button class="btn btn-primary" id="edit-save-btn" ${pendingEdits.size ? '' : 'disabled'}>保存${pendingEdits.size ? ` (${pendingEdits.size})` : ''}</button>
              <button class="btn" id="edit-close-btn">×</button>
            </div>
          </div>
          <div class="edit-drawer-filter-row">
            <input type="text" id="edit-filter-input" value="${escapeHtml(editFilterQuery)}" placeholder="筛选段落 / 表格 / 页码文字…" autocomplete="off" />
          </div>
          <div class="edit-drawer-list" id="edit-drawer-list"></div>
        </aside>
      </div>

      <footer class="statusbar">
        <span class="status-item" title="${escapeHtml(src.filePath || src.fileName)}">${escapeHtml(src.filePath || src.fileName)}</span>
        <span class="status-edit-hint" id="instant-edit-hint"></span>
        <span class="status-right">
          <span>${formatBytes(src.sizeBytes)}</span>
          <span>·</span>
          <span>引擎: 纯前端极速渲染</span>
          <span>·</span>
          <span id="instant-ms">${src.elapsedMs} ms</span>
        </span>
      </footer>
    </div>
  `;

  bindInstantEvents();
}

function updateInstantPaginationUi() {
  const inp = document.getElementById('ins-page-input') as HTMLInputElement | null;
  if (inp) {
    inp.max = String(instantTotalPages);
    if (document.activeElement !== inp) inp.value = String(instantPage);
  }
  const tot = document.getElementById('ins-page-total');
  if (tot) tot.textContent = `/ ${instantTotalPages}`;
}

function renderExcelSheetTabs(activeIdx: number, names: string[]) {
  const bar = document.getElementById('xlsx-sheet-bar');
  if (!bar) return;
  bar.innerHTML = names
    .map(
      (name, i) =>
        `<button class="sheet-tab ${i === activeIdx ? 'active' : ''}" data-sheet-idx="${i}">${escapeHtml(name)}</button>`,
    )
    .join('');
  bar.querySelectorAll<HTMLElement>('[data-sheet-idx]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const idx = Number(btn.dataset.sheetIdx || 0);
      excelCtrl?.selectSheet(idx);
    });
  });
}

function applyInstantDocxZoom() {
  const stage = document.getElementById('instant-stage');
  if (!stage) return;
  const wrap = stage.querySelector<HTMLElement>('.docx-wrapper');
  if (wrap) {
    const firstSection = wrap.querySelector<HTMLElement>('section.docx-instant');
    const naturalW = firstSection ? firstSection.offsetWidth || 794 : 794;
    const availW = Math.max(300, stage.clientWidth - 36);
    const fit = Math.min(1.0, availW / naturalW);
    const finalScale = Math.max(0.35, Math.min(2.5, fit * instantZoom));
    wrap.style.transformOrigin = 'top center';
    wrap.style.transform = finalScale === 1 ? '' : `scale(${finalScale})`;
  } else {
    // PPT / Excel zoom
    const target = stage.firstElementChild as HTMLElement | null;
    if (target) {
      target.style.transformOrigin = currentInstant?.fileType === 'ppt' ? 'center center' : 'top left';
      target.style.transform = instantZoom === 1 ? '' : `scale(${instantZoom})`;
    }
  }
  const zv = document.getElementById('ins-zoom-val');
  if (zv) zv.textContent = `${Math.round(instantZoom * 100)}%`;
}

function normInlineText(s: string): string {
  return s.replace(/\u00a0/g, ' ').replace(/\r\n/g, '\n').replace(/\s+/g, ' ').trim();
}

function readEditableElText(el: HTMLElement): string {
  const raw = (el.innerText || '').replace(/\r\n/g, '\n');
  if (raw === '\n') return '';
  return raw.endsWith('\n') ? raw.slice(0, -1) : raw;
}

function clearInlineEditableDom() {
  const stage = document.getElementById('instant-stage');
  if (!stage) return;
  stage.classList.remove('fs-inline-editing');
  stage.querySelectorAll<HTMLElement>('[data-block-id]').forEach((el) => {
    el.removeAttribute('contenteditable');
    el.removeAttribute('spellcheck');
    el.removeAttribute('data-block-id');
    el.classList.remove('fs-inline-block', 'fs-inline-dirty');
  });
}

function updateInlineEditUi() {
  document.getElementById('ins-toggle-edit')?.classList.toggle('active', inlineEditActive);
  document.getElementById('ins-inline-save')?.classList.toggle('hidden', !inlineEditActive);
  const drwBtn = document.getElementById('ins-toggle-drawer');
  if (drwBtn) {
    drwBtn.classList.toggle('hidden', !inlineEditActive);
    drwBtn.classList.toggle('active', editDrawerOpen);
  }
  const hint = document.getElementById('instant-edit-hint');
  if (hint) {
    if (!inlineEditActive) {
      hint.textContent = '';
    } else if (editLoading) {
      hint.textContent = '原地编辑 · 正在定位文本块…';
    } else if (editBindPending) {
      hint.textContent = '原地编辑 · 请先在右侧绑定本地路径';
    } else {
      const total = editBlocks.length;
      const miss = Math.max(0, total - inlineBoundCount);
      const extra = miss > 0 ? `（${miss} 处可在「列表」兜底）` : '';
      hint.textContent = `原地编辑 · 已绑定 ${inlineBoundCount}/${total} 处${extra} · Ctrl+S 保存 · Esc 退出`;
    }
  }
  updateEditSaveBtn();
}

function syncDrawerFromInline(id: string, val: string, changed: boolean) {
  const list = document.getElementById('edit-drawer-list');
  if (!list) return;
  const ta = Array.from(list.querySelectorAll<HTMLTextAreaElement>('textarea[data-block-id]')).find((x) => x.dataset.blockId === id);
  if (!ta) return;
  if (document.activeElement !== ta) ta.value = val;
  const card = ta.closest('.edit-block-card');
  if (card) {
    card.classList.toggle('changed', changed);
    const st = card.querySelector('.edit-block-label')?.lastElementChild as HTMLElement | null;
    if (st) st.textContent = changed ? '已修改' : '';
  }
}

function attachInlineNode(el: HTMLElement, block: EditableBlock) {
  el.setAttribute('contenteditable', 'true');
  el.setAttribute('spellcheck', 'false');
  el.setAttribute('data-block-id', block.id);
  el.classList.add('fs-inline-block');
  const dirty = pendingEdits.has(block.id);
  if (dirty) {
    el.innerText = pendingEdits.get(block.id)!;
    el.classList.add('fs-inline-dirty');
  }
  if (el.dataset.inlineBound === '1') return;
  el.dataset.inlineBound = '1';
  el.addEventListener('input', () => {
    const id = el.getAttribute('data-block-id');
    if (!id) return;
    const b = editBlocks.find((x) => x.id === id);
    if (!b) return;
    const val = readEditableElText(el);
    const changed = val !== b.text;
    if (changed) {
      pendingEdits.set(id, val);
      el.classList.add('fs-inline-dirty');
    } else {
      pendingEdits.delete(id);
      el.classList.remove('fs-inline-dirty');
    }
    syncDrawerFromInline(id, val, changed);
    updateEditSaveBtn();
  });
  el.addEventListener('paste', (ev) => {
    ev.preventDefault();
    const txt = ev.clipboardData?.getData('text/plain') || '';
    if (!document.execCommand('insertText', false, txt)) {
      const sel = window.getSelection();
      if (sel && sel.rangeCount) {
        const range = sel.getRangeAt(0);
        range.deleteContents();
        const node = document.createTextNode(txt);
        range.insertNode(node);
        range.setStartAfter(node);
        sel.removeAllRanges();
        sel.addRange(range);
      }
    }
  });
  el.addEventListener('keydown', (ev) => {
    if (ev.key === 'Enter' && !ev.isComposing) {
      ev.preventDefault();
      document.execCommand('insertText', false, '\n');
    }
  });
}

function collectLeafTextEls(rootEl: HTMLElement): HTMLElement[] {
  const out: HTMLElement[] = [];
  const seen = new Set<HTMLElement>();
  rootEl.querySelectorAll<HTMLElement>('p, li').forEach((el) => {
    if (normInlineText(el.innerText || '')) {
      out.push(el);
      seen.add(el);
    }
  });
  rootEl.querySelectorAll<HTMLElement>('div, td, span').forEach((el) => {
    if (seen.has(el) || el.querySelector('p, li, div, table')) return;
    if (!normInlineText(el.innerText || '')) return;
    let p: HTMLElement | null = el.parentElement;
    let inside = false;
    while (p && p !== rootEl) {
      if (seen.has(p)) { inside = true; break; }
      p = p.parentElement;
    }
    if (!inside) { out.push(el); seen.add(el); }
  });
  return out;
}

function bindSequential(nodes: HTMLElement[], blocks: EditableBlock[]): number {
  const used = new Set<number>();
  let bound = 0;
  let cursor = 0;
  for (const b of blocks) {
    const target = normInlineText(b.text);
    if (!target) continue;
    let hit = -1;
    for (let i = cursor; i < nodes.length; i++) {
      if (!used.has(i) && normInlineText(nodes[i].innerText || '') === target) { hit = i; break; }
    }
    if (hit < 0) {
      for (let i = 0; i < cursor; i++) {
        if (!used.has(i) && normInlineText(nodes[i].innerText || '') === target) { hit = i; break; }
      }
    }
    if (hit >= 0) {
      used.add(hit);
      attachInlineNode(nodes[hit], b);
      cursor = hit + 1;
      bound++;
    }
  }
  return bound;
}

function bindInlineEditableDom() {
  clearInlineEditableDom();
  inlineBoundCount = 0;
  if (!inlineEditActive || screenMode !== 'instant' || !currentInstant || !editBlocks.length) {
    updateInlineEditUi();
    return;
  }
  const stage = document.getElementById('instant-stage');
  if (!stage) { updateInlineEditUi(); return; }
  stage.classList.add('fs-inline-editing');
  let bound = 0;
  if (currentInstant.fileType === 'word') {
    const bodyNodes: HTMLElement[] = [];
    const tableNodes: HTMLElement[] = [];
    stage.querySelectorAll<HTMLElement>('section.docx-instant p').forEach((el) => {
      if (el.closest('header, footer')) return;
      if (!normInlineText(el.innerText || '')) return;
      if (el.closest('table')) tableNodes.push(el);
      else bodyNodes.push(el);
    });
    bound += bindSequential(bodyNodes, editBlocks.filter((b) => b.id.startsWith('p:')));
    bound += bindSequential(tableNodes, editBlocks.filter((b) => b.id.startsWith('t:')));
  } else if (currentInstant.fileType === 'ppt') {
    const wrappers = Array.from(stage.querySelectorAll<HTMLElement>('.pptx-preview-slide-wrapper'));
    const bySlide = new Map<number, EditableBlock[]>();
    for (const b of editBlocks) {
      const m = b.id.match(/^st?:(\d+):/);
      if (!m) continue;
      const si = Number(m[1]);
      if (!bySlide.has(si)) bySlide.set(si, []);
      bySlide.get(si)!.push(b);
    }
    if (instantPptMode === 'slide') {
      const curSi = (pptxCtrl?.getCurrentPage() || instantPage) - 1;
      const host = wrappers[0] || stage;
      bound += bindSequential(collectLeafTextEls(host), bySlide.get(curSi) || []);
    } else {
      wrappers.forEach((w, si) => {
        bound += bindSequential(collectLeafTextEls(w), bySlide.get(si) || []);
      });
    }
  }
  inlineBoundCount = bound;
  updateInlineEditUi();
  logOfficeEdit('inline_bind', { fileType: currentInstant.fileType, mode: instantPptMode, bound, total: editBlocks.length });
}

function updateEditSaveBtn() {
  const n = pendingEdits.size;
  const label = editSaving ? '保存中…' : `保存${n ? ` (${n})` : ''}`;
  for (const id of ['edit-save-btn', 'ins-inline-save']) {
    const btn = document.getElementById(id) as HTMLButtonElement | null;
    if (!btn) continue;
    btn.disabled = editSaving || n === 0;
    btn.textContent = label;
  }
}

function renderEditDrawerHtml(): string {
  return `
    <aside class="edit-drawer ${editDrawerOpen ? '' : 'hidden'}" id="edit-drawer">
      <div class="edit-drawer-head">
        <span class="edit-drawer-title">原地改字（保留原排版）</span>
        <div style="display:flex;gap:4px;">
          <button class="btn btn-primary" id="edit-save-btn" ${pendingEdits.size ? '' : 'disabled'}>保存${pendingEdits.size ? ` (${pendingEdits.size})` : ''}</button>
          <button class="btn" id="edit-close-btn">×</button>
        </div>
      </div>
      <div class="edit-drawer-filter-row">
        <input type="text" id="edit-filter-input" value="${escapeHtml(editFilterQuery)}" placeholder="筛选段落 / 表格 / 页码文字…" autocomplete="off" />
      </div>
      <div class="edit-drawer-list" id="edit-drawer-list"></div>
    </aside>
  `;
}

function renderEditDrawerList() {
  const list = document.getElementById('edit-drawer-list');
  if (!list) return;
  if (editLoading) {
    list.innerHTML = '<div class="edit-drawer-tip">正在提取可编辑文本块…</div>';
    return;
  }
  if (editBindPending) {
    const info = getActiveEditableFileInfo();
    const candHtml = editBindCandidates.length
      ? `
        <div class="edit-bind-sub">找到 ${editBindCandidates.length} 个同名候选，点击直接绑定：</div>
        <div class="edit-bind-candidates">
          ${editBindCandidates
            .map(
              (m) => `
            <button type="button" class="edit-bind-item" data-bind-path="${escapeHtml(m.filePath)}">
              <div class="edit-bind-item-name">${escapeHtml(m.fileName)} · ${formatBytes(m.sizeBytes)}</div>
              <div class="edit-bind-item-path">${escapeHtml(m.filePath)}</div>
            </button>
          `,
            )
            .join('')}
        </div>
      `
      : `<div class="edit-bind-sub">未在常用目录自动定位到「${escapeHtml(info?.fileName || '')}」，请粘贴完整本地路径：</div>`;
    list.innerHTML = `
      <div class="edit-bind-box">
        <div class="edit-bind-title">${ICONS.pin} 需要先绑定本地文件路径</div>
        <div class="edit-bind-reason">${escapeHtml(editBindReason || '从对话链接打开的文档不包含磁盘路径，绑定一次后即可原地改字写回。')}</div>
        ${candHtml}
        <form class="edit-bind-form" id="edit-bind-form">
          <input type="text" id="edit-bind-input" value="${escapeHtml(editBindInputVal)}" placeholder="粘贴完整路径，如 D:\\docs\\file.docx" autocomplete="off" />
          <button type="submit" class="btn btn-primary">确认绑定</button>
        </form>
      </div>
    `;
    list.querySelectorAll<HTMLElement>('[data-bind-path]').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const chosen = btn.getAttribute('data-bind-path');
        if (!chosen) return;
        await bindOfficeEditPathAndLoad(chosen, 'candidate');
      });
    });
    const form = document.getElementById('edit-bind-form') as HTMLFormElement | null;
    form?.addEventListener('submit', async (ev) => {
      ev.preventDefault();
      const inp = document.getElementById('edit-bind-input') as HTMLInputElement | null;
      const raw = (inp?.value || '').trim().replace(/^["']|["']$/g, '');
      if (!raw) {
        showToast('请输入完整本地路径', true);
        return;
      }
      await bindOfficeEditPathAndLoad(raw, 'manual');
    });
    (document.getElementById('edit-bind-input') as HTMLInputElement | null)?.focus();
    updateEditSaveBtn();
    return;
  }
  const q = editFilterQuery.trim().toLowerCase();
  const filtered = q
    ? editBlocks.filter((b) => {
        const cur = pendingEdits.has(b.id) ? pendingEdits.get(b.id)! : b.text;
        return cur.toLowerCase().includes(q) || b.label.toLowerCase().includes(q);
      })
    : editBlocks;

  if (!filtered.length) {
    list.innerHTML = `<div class="edit-drawer-tip">${q ? '没有匹配的文本块' : '未提取到可编辑文字（仅支持 .docx / .pptx）'}</div>`;
    return;
  }

  list.innerHTML = '';
  if (editTruncated) {
    const note = document.createElement('div');
    note.style.cssText = 'font-size:11px;color:#d97706;padding:2px 4px;';
    note.textContent = '文本块超过 800 处，仅加载前 800 处。';
    list.appendChild(note);
  }
  const frag = document.createDocumentFragment();
  for (const b of filtered) {
    const isChanged = pendingEdits.has(b.id);
    const card = document.createElement('div');
    card.className = `edit-block-card${isChanged ? ' changed' : ''}`;
    const label = document.createElement('div');
    label.className = 'edit-block-label';
    label.innerHTML = `<span>${escapeHtml(b.label)}</span><span>${isChanged ? '已修改' : ''}</span>`;
    const ta = document.createElement('textarea');
    ta.dataset.blockId = b.id;
    ta.value = isChanged ? pendingEdits.get(b.id)! : b.text;
    ta.addEventListener('input', () => {
      const changed = ta.value !== b.text;
      if (!changed) {
        pendingEdits.delete(b.id);
        card.classList.remove('changed');
        (label.lastElementChild as HTMLElement).textContent = '';
      } else {
        pendingEdits.set(b.id, ta.value);
        card.classList.add('changed');
        (label.lastElementChild as HTMLElement).textContent = '已修改';
      }
      const domEl = document.querySelector<HTMLElement>(`#instant-stage [data-block-id="${CSS.escape(b.id)}"]`);
      if (domEl) {
        if (document.activeElement !== domEl) domEl.innerText = ta.value;
        domEl.classList.toggle('fs-inline-dirty', changed);
      }
      updateEditSaveBtn();
    });
    ta.addEventListener('keydown', (ev) => {
      if ((ev.ctrlKey || ev.metaKey) && ev.key.toLowerCase() === 's') {
        ev.preventDefault();
        saveOfficeEdits();
      }
    });
    card.appendChild(label);
    card.appendChild(ta);
    frag.appendChild(card);
  }
  list.appendChild(frag);
  updateEditSaveBtn();
}

async function bindOfficeEditPathAndLoad(filePath: string, source: 'candidate' | 'manual') {
  const cleaned = filePath.trim().replace(/^["']|["']$/g, '');
  if (!cleaned) return;
  if (screenMode === 'instant' && currentInstant) {
    currentInstant.filePath = cleaned;
  }
  editActiveFileKey = cleaned;
  editBindPending = false;
  editBindCandidates = [];
  editBindReason = '';
  editBindInputVal = '';
  logOfficeEdit('bind_manual', { source, filePath: cleaned, screenMode });
  await loadOfficeEditBlocks(cleaned);
}

async function ensureActiveLocalPath(): Promise<string | null> {
  const existing = getActiveEditableFilePath();
  if (existing) {
    editBindPending = false;
    return existing;
  }
  const info = getActiveEditableFileInfo();
  if (!info) return null;
  logOfficeEdit('locate_start', { fileName: info.fileName, sizeBytes: info.sizeBytes, screenMode });
  let matches: LocalMatch[] = [];
  let exact: LocalMatch[] = [];
  try {
    const findRes = await app.callServerTool({
      name: 'app_find_local_file',
      arguments: { fileName: info.fileName, resourceUri: activeOpaqueFile?.resourceUri, sizeBytes: info.sizeBytes },
    });
    const fsc = extractPayload(findRes);
    matches = Array.isArray(fsc?.matches) ? fsc.matches : [];
    exact = Array.isArray(fsc?.exactMatches)
      ? fsc.exactMatches
      : matches.filter((m) => m.sizeBytes === info.sizeBytes);
  } catch (err) {
    logOfficeEdit('locate_fail', { fileName: info.fileName, error: String(err) });
  }
  const autoHit = exact.length === 1 ? exact[0] : matches.length === 1 ? matches[0] : null;
  if (autoHit) {
    if (screenMode === 'instant' && currentInstant) {
      currentInstant.filePath = autoHit.filePath;
    }
    editActiveFileKey = autoHit.filePath;
    editBindPending = false;
    logOfficeEdit('bind_auto', {
      fileName: info.fileName,
      filePath: autoHit.filePath,
      exactCount: exact.length,
      matchCount: matches.length,
    });
    return autoHit.filePath;
  }
  editBindPending = true;
  editBindCandidates = matches;
  editBindInputVal = matches[0]?.filePath || '';
  editBindReason =
    matches.length > 1
      ? `找到 ${matches.length} 个同名文件，无法确认要写回哪一个，请点选或粘贴完整路径。`
      : '未自动定位到本地文件路径（Antigravity 沙箱不传递磁盘路径），请绑定一次。';
  logOfficeEdit('bind_prompt_inline', {
    fileName: info.fileName,
    sizeBytes: info.sizeBytes,
    exactCount: exact.length,
    matchCount: matches.length,
  });
  return null;
}

async function loadOfficeEditBlocks(explicitPath?: string) {
  const fp = explicitPath || (await ensureActiveLocalPath());
  if (!fp) {
    editLoading = false;
    if (editBindPending && inlineEditActive && !editDrawerOpen) {
      editDrawerOpen = true;
      document.getElementById('edit-drawer')?.classList.remove('hidden');
    }
    updateInlineEditUi();
    renderEditDrawerList();
    return;
  }
  editBindPending = false;
  editLoading = true;
  updateInlineEditUi();
  renderEditDrawerList();
  try {
    const res = await app.callServerTool({
      name: 'app_extract_office_blocks',
      arguments: { path: fp },
    });
    const sc = extractPayload(res);
    if (!sc?.ok) {
      throw new Error(sc?.error || '提取文本块失败');
    }
    editBlocks = Array.isArray(sc.blocks) ? sc.blocks : [];
    editTruncated = Boolean(sc.truncated);
    pendingEdits.clear();
    logOfficeEdit('extract_ok', { filePath: fp, blocks: editBlocks.length, truncated: editTruncated, screenMode });
  } catch (err) {
    const msg = String(err);
    logOfficeEdit('extract_fail', { filePath: fp, error: msg, screenMode });
    showToast(`读取可编辑文本失败：${msg}`, true);
    editBlocks = [];
  } finally {
    editLoading = false;
    renderEditDrawerList();
    if (inlineEditActive && screenMode === 'instant') bindInlineEditableDom();
    else updateInlineEditUi();
  }
}

async function saveOfficeEdits() {
  if (editSaving || pendingEdits.size === 0) return;
  const fp = await ensureActiveLocalPath();
  if (!fp) {
    renderEditDrawerList();
    return;
  }
  editSaving = true;
  updateEditSaveBtn();
  const edits = Array.from(pendingEdits.entries()).map(([id, text]) => ({ id, text }));
  logOfficeEdit('save_start', { filePath: fp, editCount: edits.length, screenMode });
  try {
    const res = await app.callServerTool({
      name: 'app_apply_office_edits',
      arguments: { path: fp, edits },
    });
    const sc = extractPayload(res);
    if (!sc?.ok) {
      throw new Error(sc?.error || '写回失败');
    }
    const updatedCount = Number(sc.updated ?? edits.length);
    for (const e of edits) {
      const b = editBlocks.find((x) => x.id === e.id);
      if (b) b.text = e.text;
    }
    pendingEdits.clear();
    if (screenMode === 'instant' && currentInstant && typeof sc.sizeBytes === 'number') {
      currentInstant.sizeBytes = sc.sizeBytes;
    }
    logOfficeEdit('save_ok', { filePath: fp, updated: updatedCount, sizeBytes: sc.sizeBytes ?? null, screenMode });
    showToast(`已原地保存 ${updatedCount} 处修改（保留原排版）`);

    // 根据当前视图刷新预览（保持抽屉打开）
    if (screenMode === 'instant' && currentInstant) {
      const inspectRes = await app.callServerTool({
        name: 'app_inspect_instant',
        arguments: { path: fp },
      });
      const info = extractPayload(inspectRes);
      if (info?.ok) {
        const nextBuf = await fetchLocalFileArrayBuffer(info);
        currentInstant.arrayBuffer = nextBuf;
        currentInstant.sizeBytes = info.sizeBytes;
        const stage = document.getElementById('instant-stage');
        if (stage) {
          if (currentInstant.fileType === 'ppt') {
            if (pptxCtrl) { try { pptxCtrl.destroy(); } catch {} pptxCtrl = null; }
            pptxCtrl = await mountInstantPptx(stage, nextBuf, instantPptMode, (p, total) => {
              instantPage = p;
              instantTotalPages = total;
              updateInstantPaginationUi();
              if (inlineEditActive) window.setTimeout(() => bindInlineEditableDom(), 0);
            });
          } else if (currentInstant.fileType === 'word') {
            const winfo = await mountInstantDocx(stage, nextBuf);
            instantTotalPages = winfo.pageCount;
            applyInstantDocxZoom();
          }
        }
        logOfficeEdit('save_refresh_ok', { mode: 'instant', filePath: fp, sizeBytes: info.sizeBytes });
        if (inlineEditActive) {
          await loadOfficeEditBlocks(fp);
          return;
        }
      }
    } else if (screenMode === 'viewer' && currentDoc) {
      logOfficeEdit('save_refresh_ok', { mode: 'office_reload', filePath: fp });
      await openPathOffice(fp, true);
      return;
    }
    renderEditDrawerList();
  } catch (err) {
    const msg = String(err);
    logOfficeEdit('save_fail', { filePath: fp, error: msg, screenMode });
    showToast(`保存写回失败：${msg}`, true);
  } finally {
    editSaving = false;
    updateEditSaveBtn();
  }
}

function bindEditDrawerCommonEvents(toggleBtnId: string) {
  document.getElementById(toggleBtnId)?.addEventListener('click', async () => {
    editDrawerOpen = !editDrawerOpen;
    logOfficeEdit('toggle_click', { open: editDrawerOpen, screenMode, toggleBtnId });
    document.getElementById(toggleBtnId)?.classList.toggle('active', editDrawerOpen);
    document.getElementById('edit-drawer')?.classList.toggle('hidden', !editDrawerOpen);
    if (editDrawerOpen) {
      await loadOfficeEditBlocks();
    }
  });
  document.getElementById('edit-close-btn')?.addEventListener('click', () => {
    editDrawerOpen = false;
    document.getElementById(toggleBtnId)?.classList.remove('active');
    document.getElementById('edit-drawer')?.classList.add('hidden');
  });
  document.getElementById('edit-save-btn')?.addEventListener('click', () => saveOfficeEdits());
  document.getElementById('edit-filter-input')?.addEventListener('input', (ev) => {
    editFilterQuery = (ev.target as HTMLInputElement).value || '';
    renderEditDrawerList();
  });
  if (editDrawerOpen) renderEditDrawerList();
}

function bindInstantEvents() {
  if (!currentInstant) return;
  const src = currentInstant;

  document.getElementById('btn-home')?.addEventListener('click', () => renderHome());
  document.getElementById('btn-to-office')?.addEventListener('click', () => switchInstantToOffice());

  document.getElementById('ins-toggle-edit')?.addEventListener('click', async () => {
    inlineEditActive = !inlineEditActive;
    logOfficeEdit('inline_toggle', { open: inlineEditActive, screenMode });
    if (inlineEditActive) {
      updateInlineEditUi();
      await loadOfficeEditBlocks();
    } else {
      editDrawerOpen = false;
      document.getElementById('edit-drawer')?.classList.add('hidden');
      clearInlineEditableDom();
      updateInlineEditUi();
    }
  });
  document.getElementById('ins-inline-save')?.addEventListener('click', () => saveOfficeEdits());
  document.getElementById('ins-toggle-drawer')?.addEventListener('click', async () => {
    editDrawerOpen = !editDrawerOpen;
    document.getElementById('edit-drawer')?.classList.toggle('hidden', !editDrawerOpen);
    updateInlineEditUi();
    if (editDrawerOpen) {
      if (!editBlocks.length) await loadOfficeEditBlocks();
      else renderEditDrawerList();
    }
  });
  document.getElementById('edit-close-btn')?.addEventListener('click', () => {
    editDrawerOpen = false;
    document.getElementById('edit-drawer')?.classList.add('hidden');
    updateInlineEditUi();
  });
  document.getElementById('edit-save-btn')?.addEventListener('click', () => saveOfficeEdits());
  document.getElementById('edit-filter-input')?.addEventListener('input', (ev) => {
    editFilterQuery = (ev.target as HTMLInputElement).value || '';
    renderEditDrawerList();
  });
  if (editDrawerOpen) renderEditDrawerList();
  updateInlineEditUi();

  document.getElementById('ins-prev')?.addEventListener('click', () => pptxCtrl?.prev());
  document.getElementById('ins-next')?.addEventListener('click', () => pptxCtrl?.next());
  document.getElementById('ins-slide-prev')?.addEventListener('click', () => pptxCtrl?.prev());
  document.getElementById('ins-slide-next')?.addEventListener('click', () => pptxCtrl?.next());

  const pInp = document.getElementById('ins-page-input') as HTMLInputElement | null;
  pInp?.addEventListener('change', () => {
    const val = parseInt(pInp.value, 10);
    if (!Number.isNaN(val)) pptxCtrl?.goToPage(val);
  });

  document.getElementById('ins-mode-list')?.addEventListener('click', async () => {
    if (!pptxCtrl || instantPptMode === 'list') return;
    instantPptMode = 'list';
    document.getElementById('ins-mode-list')?.classList.add('active');
    document.getElementById('ins-mode-slide')?.classList.remove('active');
    document.getElementById('ins-slide-prev')?.remove();
    document.getElementById('ins-slide-next')?.remove();
    const st = document.getElementById('instant-stage');
    st?.classList.remove('ppt-stage-slide');
    st?.classList.add('ppt-stage-list');
    await pptxCtrl.setMode('list');
    if (inlineEditActive) bindInlineEditableDom();
  });

  document.getElementById('ins-mode-slide')?.addEventListener('click', async () => {
    if (!pptxCtrl || instantPptMode === 'slide') return;
    instantPptMode = 'slide';
    await enterInstantViewer(src);
  });

  const adjZoom = (d: number) => {
    instantZoom = Math.max(0.5, Math.min(2.2, Math.round((instantZoom + d) * 100) / 100));
    applyInstantDocxZoom();
  };
  document.getElementById('ins-zoom-out')?.addEventListener('click', () => adjZoom(-0.15));
  document.getElementById('ins-zoom-in')?.addEventListener('click', () => adjZoom(0.15));
  document.getElementById('ins-zoom-val')?.addEventListener('click', () => {
    instantZoom = 1.0;
    applyInstantDocxZoom();
  });

  document.getElementById('ins-toggle-search')?.addEventListener('click', () => {
    instantSearchVisible = !instantSearchVisible;
    document.getElementById('ins-toggle-search')?.classList.toggle('active', instantSearchVisible);
    const bar = document.getElementById('ins-search-bar');
    bar?.classList.toggle('hidden', !instantSearchVisible);
    if (instantSearchVisible) {
      (document.getElementById('ins-search-input') as HTMLInputElement | null)?.focus();
    }
  });

  document.getElementById('ins-search-form')?.addEventListener('submit', (e) => {
    e.preventDefault();
    const inp = document.getElementById('ins-search-input') as HTMLInputElement | null;
    instantSearchQuery = (inp?.value || '').trim();
    const stage = document.getElementById('instant-stage');
    if (!stage) return;
    if (src.fileType === 'excel' && excelCtrl) {
      instantSearchHits = excelCtrl.filterText(instantSearchQuery);
    } else {
      instantSearchHits = highlightDomMatches(stage, instantSearchQuery);
    }
    const stat = document.getElementById('ins-search-stat');
    if (stat) stat.textContent = instantSearchQuery ? `命中 ${instantSearchHits} 处` : '';
  });

  document.getElementById('ins-clear-search')?.addEventListener('click', () => {
    instantSearchQuery = '';
    instantSearchHits = 0;
    const inp = document.getElementById('ins-search-input') as HTMLInputElement | null;
    if (inp) inp.value = '';
    const stat = document.getElementById('ins-search-stat');
    if (stat) stat.textContent = '';
    const stage = document.getElementById('instant-stage');
    if (stage) {
      if (src.fileType === 'excel' && excelCtrl) excelCtrl.filterText('');
      else highlightDomMatches(stage, '');
    }
  });

  document.getElementById('ins-copy-text')?.addEventListener('click', async () => {
    const stage = document.getElementById('instant-stage');
    let txt = '';
    if (src.fileType === 'ppt' && pptxCtrl) txt = pptxCtrl.getSlideText(instantPage);
    else if (src.fileType === 'excel' && excelCtrl) txt = excelCtrl.getCurrentText();
    else txt = (stage?.innerText || '').trim();
    if (!txt) {
      showToast('当前视图没有可提取文本');
      return;
    }
    try {
      await navigator.clipboard.writeText(txt);
      showToast(`已复制文本 (${txt.length} 字)`);
    } catch {
      showToast('剪贴板受限，可直接鼠标框选复制', true);
    }
  });

  document.getElementById('ins-refresh')?.addEventListener('click', async () => {
    if (src.opaqueFile) {
      await openOpaqueFile(src.opaqueFile, false);
    } else if (src.filePath) {
      await openPathSmart(src.filePath, false);
    }
  });

  document.getElementById('ins-copy-path')?.addEventListener('click', async () => {
    if (!src.filePath) return;
    try {
      await navigator.clipboard.writeText(src.filePath);
      showToast('已复制本地路径');
    } catch {
      showToast('剪贴板受限，无法复制路径', true);
    }
  });

  document.getElementById('ins-open-ext')?.addEventListener('click', async () => {
    if (!src.filePath) return;
    const res = await app.callServerTool({
      name: 'app_open_external',
      arguments: { path: src.filePath, reveal: false },
    });
    const sc = extractPayload(res);
    if (sc?.ok) showToast('已调用系统默认软件打开');
    else showToast(sc?.error || '打开失败', true);
  });

  document.getElementById('ins-reveal')?.addEventListener('click', async () => {
    if (!src.filePath) return;
    const res = await app.callServerTool({
      name: 'app_open_external',
      arguments: { path: src.filePath, reveal: true },
    });
    const sc = extractPayload(res);
    if (sc?.ok) showToast('已在资源管理器中定位文件');
    else showToast(sc?.error || '定位失败', true);
  });
}

// ==========================================
// Home & Error Views
// ==========================================
function renderHome() {
  cleanupObservers();
  cleanupInstantControllers();
  resetOfficeEditState(false);
  screenMode = 'home';

  const hasBack = Boolean(currentInstant || currentDoc);
  const recentHtml =
    recentDocs.length === 0
      ? `<div class="empty-hint">
          还没有预览记录。你可以在上方输入文件路径、直接把 <code>.docx</code> / <code>.pptx</code> / <code>.pdf</code> / <code>.xlsx</code> 拖进这个窗口，或者直接点击对话里的任意文档链接秒开！
        </div>`
      : `<div class="recent-list">
          ${recentDocs
            .map(
              (item) => `
            <div class="recent-item ${item.exists === false ? 'missing' : ''}" data-open-path="${escapeHtml(item.filePath)}">
              <span class="type-pill t-${escapeHtml(item.fileType)}">${typeLabel(item.fileType)}</span>
              <div class="recent-info">
                <div class="recent-name" title="${escapeHtml(item.filePath)}">${escapeHtml(item.fileName)}</div>
                <div class="recent-sub">${escapeHtml(item.filePath)}</div>
              </div>
              <div class="recent-meta">
                ${item.pageCount ? `<span>${item.pageCount} 页</span>` : ''}
                <span>${formatBytes(item.sizeBytes)}</span>
                <span>${formatTime(item.openedAt)}</span>
              </div>
              <button class="icon-btn mini-del" title="从历史移除" data-del-path="${escapeHtml(item.filePath)}">✕</button>
            </div>
          `,
            )
            .join('')}
        </div>`;

  root.innerHTML = `
    <div class="home-shell">
      <div class="home-hero">
        <div class="home-title-row">
          <div class="home-logo">${ICONS.fileLg}</div>
          <div>
            <h1 class="home-title">文档预览器 <span class="ver-tag">${ICONS.bolt} 极速版</span></h1>
            <div class="home-sub">Word (.docx) · PPT (.pptx) · Excel (.xlsx) · PDF — 毫秒级秒开，支持一键切换 Office 原版</div>
          </div>
          ${
            hasBack
              ? `<button class="btn btn-primary" id="btn-back-doc" style="margin-left:auto">返回当前文档</button>`
              : ''
          }
        </div>

        <form class="open-form" id="open-path-form">
          <input
            type="text"
            id="path-input"
            placeholder="输入或粘贴本地文档绝对路径，例如 F:\\docs\\report.docx 或 C:\\Users\\...\\slides.pptx"
            autocomplete="off"
          />
          <button type="submit" class="btn btn-primary">打开预览</button>
        </form>

        <div class="drop-zone" id="home-drop-zone">
          <div class="drop-zone-icon">${ICONS.uploadLg}</div>
          <div class="drop-zone-text">直接把本地 Word / PPT / PDF / Excel 拖到这里，毫秒级秒开</div>
          <label class="btn" style="margin-top:6px;cursor:pointer">
            选择本地文件
            <input type="file" id="file-picker" accept=".pdf,.doc,.docx,.rtf,.odt,.ppt,.pptx,.odp,.xls,.xlsx,.xlsm,.ods" style="display:none" />
          </label>
        </div>
      </div>

      <div class="home-section">
        <div class="section-head">
          <span>最近预览 (${recentDocs.length})</span>
        </div>
        ${recentHtml}
      </div>
    </div>
  `;

  const form = document.getElementById('open-path-form') as HTMLFormElement | null;
  const input = document.getElementById('path-input') as HTMLInputElement | null;
  form?.addEventListener('submit', (e) => {
    e.preventDefault();
    if (input?.value) openPathSmart(input.value);
  });

  document.getElementById('btn-back-doc')?.addEventListener('click', () => {
    if (currentInstant) enterInstantViewer(currentInstant);
    else if (currentDoc) enterViewer(currentDoc, currentPage, viewMode, null);
  });

  const picker = document.getElementById('file-picker') as HTMLInputElement | null;
  picker?.addEventListener('change', () => {
    const f = picker.files?.[0];
    if (f) handleDroppedFile(f);
  });

  root.querySelectorAll<HTMLElement>('[data-open-path]').forEach((el) => {
    el.addEventListener('click', (e) => {
      const target = e.target as HTMLElement;
      if (target.closest('[data-del-path]')) return;
      const fp = el.getAttribute('data-open-path');
      if (fp) openPathSmart(fp);
    });
  });

  root.querySelectorAll<HTMLElement>('[data-del-path]').forEach((btn) => {
    btn.addEventListener('click', async (e) => {
      e.stopPropagation();
      const fp = btn.getAttribute('data-del-path');
      if (!fp) return;
      const res = await app.callServerTool({
        name: 'app_remove_history',
        arguments: { filePath: fp },
      });
      const sc = extractPayload(res);
      if (sc?.recent) recentDocs = sc.recent;
      renderHome();
    });
  });
}

function renderError() {
  cleanupObservers();
  cleanupInstantControllers();
  screenMode = 'error';
  root.innerHTML = `
    <div class="home-shell">
      <div class="err-box">
        <div class="err-title">${ICONS.warn} 无法预览该文档</div>
        <div class="err-msg">${escapeHtml(lastErrorMsg || '未知错误')}</div>
        ${lastRequestedPath ? `<div class="err-path">${escapeHtml(lastRequestedPath)}</div>` : ''}
        <div class="err-actions">
          ${lastRequestedPath ? `<button class="btn btn-primary" id="btn-retry">重试</button>` : ''}
          <button class="btn" id="btn-go-home">返回首页</button>
        </div>
      </div>
    </div>
  `;
  document.getElementById('btn-retry')?.addEventListener('click', () => {
    if (activeOpaqueFile) {
      openOpaqueFile(activeOpaqueFile, false);
    } else if (lastRequestedPath) {
      openPathSmart(lastRequestedPath, false);
    }
  });
  document.getElementById('btn-go-home')?.addEventListener('click', () => renderHome());
}

// ==========================================
// PDF / Office High-Fidelity Viewer Mode
// ==========================================
function enterViewer(
  doc: DocMeta,
  page: number,
  mode: 'scroll' | 'slide',
  initialImage: InitialImage | null,
) {
  cleanupInstantControllers();
  const isNewDoc = !currentDoc || currentDoc.docId !== doc.docId;
  if (isNewDoc && editActiveFileKey !== doc.filePath) {
    resetOfficeEditState(false);
    editActiveFileKey = doc.filePath;
  }
  currentDoc = doc;
  screenMode = 'viewer';
  currentPage = Math.max(1, Math.min(doc.pageCount || 1, page || 1));
  viewMode = mode || doc.defaultViewMode || 'scroll';
  if (isNewDoc) {
    zoom = 1.0;
    searchQuery = '';
    searchResults = [];
    searchTotalMatches = 0;
    searchHighlightMap.clear();
    searchBarVisible = false;
    sidebarOpen = window.innerWidth >= 780 && (doc.pageCount > 1 || doc.toc.length > 0);
    sidebarTab = doc.toc.length > 0 ? 'toc' : 'thumbs';
  }

  if (initialImage?.dataUrl) {
    pageImgCache.set(`${doc.docId}:${initialImage.page}:${initialImage.quality}`, initialImage.dataUrl);
  }

  renderViewerShell();
  if (viewMode === 'slide') {
    loadSlidePage(currentPage);
  } else {
    setupScrollLazyLoading();
    if (currentPage > 1) {
      scrollToPage(currentPage, false);
    }
  }
  if (sidebarOpen && sidebarTab === 'thumbs') {
    setupThumbLazyLoading();
  }
}

function renderViewerShell() {
  cleanupObservers();
  if (!currentDoc) return;
  const doc = currentDoc;
  const canBackInstant = Boolean(currentInstant && currentInstant.fileName === doc.fileName);

  const sideContent = renderSidebarInner();
  const stageHtml =
    viewMode === 'slide'
      ? `
        <div class="slide-stage" id="slide-stage">
          <button class="slide-nav prev" id="slide-prev" title="上一页 (←)">‹</button>
          <div class="slide-canvas-wrap" id="slide-canvas-wrap">
            <div class="page-frame slide-frame" id="slide-frame" data-page="${currentPage}">
              <div class="page-loading">正在渲染第 ${currentPage} 页...</div>
            </div>
          </div>
          <button class="slide-nav next" id="slide-next" title="下一页 (→ / Space)">›</button>
        </div>
      `
      : `
        <div class="scroll-stage" id="scroll-stage">
          ${Array.from({ length: doc.pageCount }, (_, i) => {
            const p = i + 1;
            const sz = doc.pageSizes[i] || { w: 595, h: 842 };
            const ratio = (sz.h / Math.max(sz.w, 1)).toFixed(4);
            return `
              <div class="page-wrapper" data-page-wrap="${p}">
                <div class="page-frame scroll-frame" data-page="${p}" style="aspect-ratio: ${sz.w} / ${sz.h}; --ratio: ${ratio};">
                  <div class="page-loading">第 ${p} 页</div>
                </div>
                <div class="page-footer-num">${p} / ${doc.pageCount}</div>
              </div>
            `;
          }).join('')}
        </div>
      `;

  root.innerHTML = `
    <div class="viewer-shell">
      <header class="toolbar">
        <div class="tb-left">
          <button class="tb-btn" id="btn-home" title="首页 / 最近文档">${ICONS.home}</button>
          <button class="tb-btn ${sidebarOpen ? 'active' : ''}" id="btn-sidebar" title="切换缩略图 / 目录栏">${ICONS.sidebar}</button>
          <span class="type-pill t-${escapeHtml(doc.fileType)}">${typeLabel(doc.fileType)}</span>
          <span class="doc-name" title="${escapeHtml(doc.filePath)}">${escapeHtml(doc.fileName)}</span>
          ${doc.fileType !== 'pdf' ? `<span class="engine-chip office">${ICONS.office} 原版</span>` : ''}
        </div>

        <div class="tb-center">
          <button class="tb-btn" id="btn-prev" title="上一页">◀</button>
          <div class="page-jump">
            <input type="number" id="page-input" min="1" max="${doc.pageCount}" value="${currentPage}" />
            <span>/ ${doc.pageCount}</span>
          </div>
          <button class="tb-btn" id="btn-next" title="下一页">▶</button>

          <span class="tb-sep"></span>

          <div class="seg">
            <button class="seg-btn ${viewMode === 'scroll' ? 'active' : ''}" id="btn-mode-scroll" title="连续滚动阅读">滚动</button>
            <button class="seg-btn ${viewMode === 'slide' ? 'active' : ''}" id="btn-mode-slide" title="单页幻灯片模式">幻灯片</button>
          </div>

          <span class="tb-sep"></span>

          <button class="tb-btn" id="btn-zoom-out" title="缩小 (-)">−</button>
          <span class="zoom-val" id="zoom-val" title="点击重置为 100%">${Math.round(zoom * 100)}%</span>
          <button class="tb-btn" id="btn-zoom-in" title="放大 (+)">+</button>
          <button class="tb-btn ${hdMode ? 'active' : ''}" id="btn-hd" title="切换超清渲染 (HD)">HD</button>
        </div>

        <div class="tb-right">
          ${canBackInstant ? `<button class="tb-btn instant-switch" id="btn-to-instant" title="切回纯前端极速模式">${ICONS.bolt} 极速</button>` : ''}
          ${
            isEditableOfficeExt(doc.ext)
              ? `<button class="tb-btn ${editDrawerOpen ? 'active' : ''}" id="viewer-toggle-edit" title="原地改字并保留原排版">${ICONS.edit} 改字</button>`
              : ''
          }
          <button class="tb-btn ${searchBarVisible ? 'active' : ''}" id="btn-toggle-search" title="全文搜索 (Ctrl+F)">${ICONS.search}</button>
          <button class="tb-btn" id="btn-copy-text" title="复制当前页文字">${ICONS.copy}</button>
          <button class="tb-btn" id="btn-refresh" title="重新转换并刷新文件">${ICONS.refresh}</button>
          <button class="tb-btn" id="btn-copy-path" title="复制本地绝对路径">路径</button>
          <button class="tb-btn" id="btn-open-ext" title="用系统默认软件打开原文件">${ICONS.external}</button>
          <button class="tb-btn" id="btn-reveal" title="在资源管理器中定位">${ICONS.folder}</button>
        </div>
      </header>

      ${
        searchBarVisible
          ? `
        <div class="search-bar">
          <form id="search-form" class="search-form">
            <input type="text" id="search-input" value="${escapeHtml(searchQuery)}" placeholder="在全文中搜索关键词，回车确认..." autocomplete="off" />
            <button type="submit" class="btn btn-primary">搜索</button>
            ${
              searchQuery
                ? `<span class="search-stat">${searchTotalMatches > 0 ? `共 ${searchTotalMatches} 处匹配（${searchResults.length} 页）` : '无匹配'}</span>
                   <button type="button" class="btn" id="btn-clear-search">清除</button>`
                : ''
            }
          </form>
        </div>
      `
          : ''
      }

      <div class="viewer-body">
        ${
          sidebarOpen
            ? `
          <aside class="sidebar">
            <div class="side-tabs">
              <button class="side-tab ${sidebarTab === 'thumbs' ? 'active' : ''}" data-stab="thumbs">缩略图</button>
              <button class="side-tab ${sidebarTab === 'toc' ? 'active' : ''}" data-stab="toc">目录 (${doc.toc.length})</button>
              ${
                searchQuery
                  ? `<button class="side-tab ${sidebarTab === 'search' ? 'active' : ''}" data-stab="search">搜索 (${searchResults.length})</button>`
                  : ''
              }
            </div>
            <div class="side-content" id="side-content">${sideContent}</div>
          </aside>
        `
            : ''
        }

        <main class="stage-container" id="stage-container">
          ${stageHtml}
        </main>
        ${isEditableOfficeExt(doc.ext) ? renderEditDrawerHtml() : ''}
      </div>

      <footer class="statusbar">
        <span class="status-item" title="${escapeHtml(doc.filePath)}">${escapeHtml(doc.filePath)}</span>
        <span class="status-right">
          <span>${formatBytes(doc.sizeBytes)}</span>
          <span>·</span>
          <span>引擎: ${escapeHtml(doc.engine)}</span>
          <span>·</span>
          <span>${doc.convertedMs} ms</span>
        </span>
      </footer>
    </div>
  `;

  applyZoomStyles();
  bindViewerEvents();
}

function renderSidebarInner(): string {
  if (!currentDoc) return '';
  const doc = currentDoc;

  if (sidebarTab === 'toc') {
    if (doc.toc.length === 0) {
      return `<div class="side-empty">该文档没有内嵌目录大纲</div>`;
    }
    return `
      <div class="toc-list">
        ${doc.toc
          .map(
            (item) => `
          <button class="toc-item ${item.page === currentPage ? 'active' : ''}" style="padding-left:${8 + Math.min(item.level - 1, 4) * 12}px" data-jump="${item.page}">
            <span class="toc-title">${escapeHtml(item.title)}</span>
            <span class="toc-page">${item.page}</span>
          </button>
        `,
          )
          .join('')}
      </div>
    `;
  }

  if (sidebarTab === 'search') {
    if (searchResults.length === 0) {
      return `<div class="side-empty">未找到「${escapeHtml(searchQuery)}」</div>`;
    }
    return `
      <div class="search-list">
        ${searchResults
          .map(
            (m) => `
          <button class="search-item ${m.page === currentPage ? 'active' : ''}" data-jump="${m.page}">
            <div class="search-item-head">
              <span>第 ${m.page} 页</span>
              <span class="badge">${m.count} 处</span>
            </div>
            <div class="search-snippet">${escapeHtml(m.snippet)}</div>
          </button>
        `,
          )
          .join('')}
      </div>
    `;
  }

  return `
    <div class="thumb-list" id="thumb-list">
      ${Array.from({ length: doc.pageCount }, (_, i) => {
        const p = i + 1;
        const sz = doc.pageSizes[i] || { w: 595, h: 842 };
        return `
          <button class="thumb-card ${p === currentPage ? 'active' : ''}" data-jump="${p}" data-thumb-page="${p}">
            <div class="thumb-box" style="aspect-ratio: ${sz.w} / ${sz.h}">
              <span class="thumb-ph">${p}</span>
            </div>
            <div class="thumb-num">${p}</div>
          </button>
        `;
      }).join('')}
    </div>
  `;
}

function applyZoomStyles() {
  const scrollStage = document.getElementById('scroll-stage');
  if (scrollStage) {
    const baseWidth = Math.min(860, Math.max(320, (scrollStage.clientWidth || 720) - 40));
    scrollStage.style.setProperty('--page-width', `${Math.round(baseWidth * zoom)}px`);
  }
  const slideFrame = document.getElementById('slide-frame');
  if (slideFrame) {
    if (zoom === 1.0) {
      slideFrame.style.transform = '';
      slideFrame.style.maxWidth = '100%';
      slideFrame.style.maxHeight = '100%';
    } else {
      slideFrame.style.transform = `scale(${zoom})`;
      slideFrame.style.transformOrigin = 'center center';
    }
  }
  const zv = document.getElementById('zoom-val');
  if (zv) zv.textContent = `${Math.round(zoom * 100)}%`;
}

function paintPageFrame(frame: HTMLElement, page: number, dataUrl: string) {
  const rects = searchHighlightMap.get(page) || [];
  const overlayHtml =
    rects.length > 0
      ? `<div class="hl-layer">${rects
          .map(
            ([x0, y0, x1, y1]) =>
              `<div class="hl-rect" style="left:${(x0 * 100).toFixed(3)}%;top:${(y0 * 100).toFixed(3)}%;width:${((x1 - x0) * 100).toFixed(3)}%;height:${((y1 - y0) * 100).toFixed(3)}%"></div>`,
          )
          .join('')}</div>`
      : '';
  frame.innerHTML = `<img class="page-img" src="${dataUrl}" alt="Page ${page}" draggable="false" />${overlayHtml}`;
  frame.dataset.loadedQuality = getPageQuality();
}

async function loadSlidePage(page: number) {
  if (!currentDoc) return;
  const clamped = Math.max(1, Math.min(currentDoc.pageCount, page));
  currentPage = clamped;
  syncPageIndicator();

  const frame = document.getElementById('slide-frame');
  if (!frame) return;
  frame.dataset.page = String(clamped);

  const quality = getPageQuality();
  const cached = pageImgCache.get(`${currentDoc.docId}:${clamped}:${quality}`);
  if (cached) {
    paintPageFrame(frame, clamped, cached);
  } else {
    frame.innerHTML = `<div class="page-loading"><div class="spinner small"></div><span>正在渲染第 ${clamped} 页...</span></div>`;
    const url = await fetchPageImage(currentDoc.docId, clamped, quality);
    if (currentPage === clamped && document.getElementById('slide-frame') === frame) {
      if (url) paintPageFrame(frame, clamped, url);
      else frame.innerHTML = `<div class="page-loading err">渲染第 ${clamped} 页失败</div>`;
    }
  }

  if (clamped + 1 <= currentDoc.pageCount) {
    fetchPageImage(currentDoc.docId, clamped + 1, quality);
  }
  if (clamped - 1 >= 1) {
    fetchPageImage(currentDoc.docId, clamped - 1, quality);
  }
}

function setupScrollLazyLoading() {
  if (!currentDoc) return;
  const doc = currentDoc;
  const stage = document.getElementById('scroll-stage');
  if (!stage) return;

  const quality = getPageQuality();
  scrollObserver = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        const frame = entry.target as HTMLElement;
        const page = Number(frame.dataset.page || 0);
        if (!page) continue;

        if (entry.isIntersecting) {
          if (frame.dataset.loadedQuality !== quality) {
            const cached = pageImgCache.get(`${doc.docId}:${page}:${quality}`);
            if (cached) {
              paintPageFrame(frame, page, cached);
            } else {
              fetchPageImage(doc.docId, page, quality).then((url) => {
                if (url && frame.isConnected && currentDoc?.docId === doc.docId) {
                  paintPageFrame(frame, page, url);
                }
              });
            }
          }
        }
      }
    },
    { root: stage, rootMargin: '600px 0px', threshold: 0.01 },
  );

  stage.querySelectorAll<HTMLElement>('.scroll-frame').forEach((frame) => {
    const p = Number(frame.dataset.page || 0);
    const cached = pageImgCache.get(`${doc.docId}:${p}:${quality}`);
    if (cached) paintPageFrame(frame, p, cached);
    scrollObserver!.observe(frame);
  });

  let scrollRaf = 0;
  stage.addEventListener('scroll', () => {
    if (scrollRaf) return;
    scrollRaf = window.requestAnimationFrame(() => {
      scrollRaf = 0;
      const midY = stage.getBoundingClientRect().top + stage.clientHeight * 0.35;
      let bestPage = currentPage;
      let bestDist = Infinity;
      stage.querySelectorAll<HTMLElement>('.page-wrapper').forEach((w) => {
        const rect = w.getBoundingClientRect();
        const dist = Math.abs(rect.top + rect.height * 0.3 - midY);
        if (dist < bestDist) {
          bestDist = dist;
          bestPage = Number(w.dataset.pageWrap || bestPage);
        }
      });
      if (bestPage !== currentPage) {
        currentPage = bestPage;
        syncPageIndicator();
      }
    });
  });
}

function setupThumbLazyLoading() {
  if (!currentDoc) return;
  const doc = currentDoc;
  const container = document.getElementById('side-content');
  if (!container) return;

  thumbObserver = new IntersectionObserver(
    (entries) => {
      for (const entry of entries) {
        if (!entry.isIntersecting) continue;
        const card = entry.target as HTMLElement;
        const p = Number(card.dataset.thumbPage || 0);
        if (!p || card.dataset.thumbLoaded === '1') continue;
        card.dataset.thumbLoaded = '1';
        fetchPageImage(doc.docId, p, 'thumb').then((url) => {
          if (url && card.isConnected && currentDoc?.docId === doc.docId) {
            const box = card.querySelector('.thumb-box');
            if (box) box.innerHTML = `<img src="${url}" alt="Thumb ${p}" draggable="false" />`;
          }
        });
      }
    },
    { root: container, rootMargin: '240px 0px', threshold: 0.01 },
  );

  container.querySelectorAll<HTMLElement>('[data-thumb-page]').forEach((card) => {
    const p = Number(card.dataset.thumbPage || 0);
    const cached = pageImgCache.get(`${doc.docId}:${p}:thumb`);
    if (cached) {
      card.dataset.thumbLoaded = '1';
      const box = card.querySelector('.thumb-box');
      if (box) box.innerHTML = `<img src="${cached}" alt="Thumb ${p}" draggable="false" />`;
    } else {
      thumbObserver!.observe(card);
    }
  });
}

function syncPageIndicator() {
  const inp = document.getElementById('page-input') as HTMLInputElement | null;
  if (inp && document.activeElement !== inp) {
    inp.value = String(currentPage);
  }
  document.querySelectorAll<HTMLElement>('.thumb-card, .toc-item, .search-item').forEach((el) => {
    const jp = Number(el.dataset.jump || 0);
    el.classList.toggle('active', jp === currentPage);
  });
  const activeThumb = document.querySelector<HTMLElement>('.thumb-card.active');
  activeThumb?.scrollIntoView({ block: 'nearest' });
}

function scrollToPage(page: number, smooth = true) {
  if (!currentDoc) return;
  const target = Math.max(1, Math.min(currentDoc.pageCount, page));
  currentPage = target;
  syncPageIndicator();

  if (viewMode === 'slide') {
    loadSlidePage(target);
    return;
  }
  const el = document.querySelector<HTMLElement>(`[data-page-wrap="${target}"]`);
  el?.scrollIntoView({ behavior: smooth ? 'smooth' : 'auto', block: 'start' });
}

async function performSearch(query: string) {
  if (!currentDoc) return;
  searchQuery = query.trim();
  searchHighlightMap.clear();
  searchResults = [];
  searchTotalMatches = 0;

  if (!searchQuery) {
    renderViewerShell();
    if (viewMode === 'slide') loadSlidePage(currentPage);
    else setupScrollLazyLoading();
    return;
  }

  showToast(`正在搜索「${searchQuery}」...`);
  const res = await app.callServerTool({
    name: 'app_search_document',
    arguments: { docId: currentDoc.docId, query: searchQuery },
  });
  const sc = extractPayload(res);
  if (sc?.ok) {
    searchResults = sc.pages || [];
    searchTotalMatches = sc.totalMatches || 0;
    for (const p of searchResults) {
      searchHighlightMap.set(p.page, p.rects || []);
    }
    sidebarOpen = true;
    sidebarTab = 'search';
    renderViewerShell();
    if (searchResults.length > 0) {
      const firstPage = searchResults[0].page;
      if (viewMode === 'slide') {
        loadSlidePage(firstPage);
      } else {
        setupScrollLazyLoading();
        scrollToPage(firstPage, true);
      }
      showToast(`找到 ${searchTotalMatches} 处匹配`);
    } else {
      if (viewMode === 'slide') loadSlidePage(currentPage);
      else setupScrollLazyLoading();
      showToast('未找到匹配内容');
    }
  }
}

function bindViewerEvents() {
  if (!currentDoc) return;
  const doc = currentDoc;

  document.getElementById('btn-home')?.addEventListener('click', () => renderHome());
  document.getElementById('btn-to-instant')?.addEventListener('click', () => {
    if (currentInstant) enterInstantViewer(currentInstant);
  });
  bindEditDrawerCommonEvents('viewer-toggle-edit');

  document.getElementById('btn-sidebar')?.addEventListener('click', () => {
    sidebarOpen = !sidebarOpen;
    renderViewerShell();
    if (viewMode === 'slide') loadSlidePage(currentPage);
    else {
      setupScrollLazyLoading();
      scrollToPage(currentPage, false);
    }
    if (sidebarOpen && sidebarTab === 'thumbs') setupThumbLazyLoading();
  });

  document.getElementById('btn-prev')?.addEventListener('click', () => scrollToPage(currentPage - 1));
  document.getElementById('btn-next')?.addEventListener('click', () => scrollToPage(currentPage + 1));
  document.getElementById('slide-prev')?.addEventListener('click', () => scrollToPage(currentPage - 1));
  document.getElementById('slide-next')?.addEventListener('click', () => scrollToPage(currentPage + 1));

  const pageInput = document.getElementById('page-input') as HTMLInputElement | null;
  pageInput?.addEventListener('change', () => {
    const val = parseInt(pageInput.value, 10);
    if (!Number.isNaN(val)) scrollToPage(val);
  });

  document.getElementById('btn-mode-scroll')?.addEventListener('click', () => {
    if (viewMode === 'scroll') return;
    viewMode = 'scroll';
    zoom = 1.0;
    renderViewerShell();
    setupScrollLazyLoading();
    scrollToPage(currentPage, false);
    if (sidebarOpen && sidebarTab === 'thumbs') setupThumbLazyLoading();
  });

  document.getElementById('btn-mode-slide')?.addEventListener('click', () => {
    if (viewMode === 'slide') return;
    viewMode = 'slide';
    zoom = 1.0;
    renderViewerShell();
    loadSlidePage(currentPage);
    if (sidebarOpen && sidebarTab === 'thumbs') setupThumbLazyLoading();
  });

  const adjustZoom = (delta: number) => {
    const prevQ = getPageQuality();
    zoom = Math.max(0.5, Math.min(2.5, Math.round((zoom + delta) * 100) / 100));
    applyZoomStyles();
    if (getPageQuality() !== prevQ) {
      if (viewMode === 'slide') loadSlidePage(currentPage);
      else setupScrollLazyLoading();
    }
  };

  document.getElementById('btn-zoom-out')?.addEventListener('click', () => adjustZoom(-0.15));
  document.getElementById('btn-zoom-in')?.addEventListener('click', () => adjustZoom(0.15));
  document.getElementById('zoom-val')?.addEventListener('click', () => {
    zoom = 1.0;
    applyZoomStyles();
  });

  document.getElementById('btn-hd')?.addEventListener('click', () => {
    hdMode = !hdMode;
    document.getElementById('btn-hd')?.classList.toggle('active', hdMode);
    showToast(hdMode ? '已开启超清渲染 (HD)' : '已切回标准清晰度');
    if (viewMode === 'slide') loadSlidePage(currentPage);
    else setupScrollLazyLoading();
  });

  document.getElementById('btn-toggle-search')?.addEventListener('click', () => {
    searchBarVisible = !searchBarVisible;
    renderViewerShell();
    if (viewMode === 'slide') loadSlidePage(currentPage);
    else {
      setupScrollLazyLoading();
      scrollToPage(currentPage, false);
    }
    if (sidebarOpen && sidebarTab === 'thumbs') setupThumbLazyLoading();
    if (searchBarVisible) {
      (document.getElementById('search-input') as HTMLInputElement | null)?.focus();
    }
  });

  const searchForm = document.getElementById('search-form') as HTMLFormElement | null;
  searchForm?.addEventListener('submit', (e) => {
    e.preventDefault();
    const inp = document.getElementById('search-input') as HTMLInputElement | null;
    performSearch(inp?.value || '');
  });

  document.getElementById('btn-clear-search')?.addEventListener('click', () => performSearch(''));

  document.getElementById('btn-copy-text')?.addEventListener('click', async () => {
    const res = await app.callServerTool({
      name: 'app_get_page_text',
      arguments: { docId: doc.docId, page: currentPage },
    });
    const sc = extractPayload(res);
    if (sc?.ok) {
      const txt = sc.text || '';
      if (!txt) {
        showToast('当前页没有可提取的文本');
        return;
      }
      try {
        await navigator.clipboard.writeText(txt);
        showToast(`已复制第 ${currentPage} 页文本 (${txt.length} 字)`);
      } catch {
        showToast('剪贴板受限，无法直接复制', true);
      }
    }
  });

  document.getElementById('btn-refresh')?.addEventListener('click', () => {
    if (activeOpaqueFile) {
      openOpaqueFile(activeOpaqueFile, true);
    } else {
      openPathOffice(doc.filePath, true);
    }
  });

  document.getElementById('btn-copy-path')?.addEventListener('click', async () => {
    if (!doc.filePath) return;
    try {
      await navigator.clipboard.writeText(doc.filePath);
      showToast('已复制本地路径');
    } catch {
      showToast('剪贴板受限，无法复制路径', true);
    }
  });

  document.getElementById('btn-open-ext')?.addEventListener('click', async () => {
    const res = await app.callServerTool({
      name: 'app_open_external',
      arguments: { path: doc.filePath, reveal: false },
    });
    const sc = extractPayload(res);
    if (sc?.ok) showToast('已调用系统默认软件打开');
    else showToast(sc?.error || '打开失败', true);
  });

  document.getElementById('btn-reveal')?.addEventListener('click', async () => {
    const res = await app.callServerTool({
      name: 'app_open_external',
      arguments: { path: doc.filePath, reveal: true },
    });
    const sc = extractPayload(res);
    if (sc?.ok) showToast('已在资源管理器中定位文件');
    else showToast(sc?.error || '定位失败', true);
  });

  root.querySelectorAll<HTMLElement>('[data-stab]').forEach((btn) => {
    btn.addEventListener('click', () => {
      sidebarTab = btn.dataset.stab as 'thumbs' | 'toc' | 'search';
      renderViewerShell();
      if (viewMode === 'slide') loadSlidePage(currentPage);
      else {
        setupScrollLazyLoading();
        scrollToPage(currentPage, false);
      }
      if (sidebarOpen && sidebarTab === 'thumbs') setupThumbLazyLoading();
    });
  });

  root.querySelectorAll<HTMLElement>('[data-jump]').forEach((btn) => {
    btn.addEventListener('click', () => {
      const p = Number(btn.dataset.jump || 1);
      scrollToPage(p);
    });
  });
}

// ==========================================
// Global Keyboard, Resize & Drag-and-Drop
// ==========================================
window.addEventListener('keydown', (e) => {
  const targetEl = e.target as HTMLElement | null;
  const tag = targetEl?.tagName?.toLowerCase();
  const inInput = tag === 'input' || tag === 'textarea' || Boolean(targetEl?.isContentEditable);

  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's' && (inlineEditActive || editDrawerOpen)) {
    e.preventDefault();
    logOfficeEdit('shortcut_save', { pending: pendingEdits.size, inlineEditActive, editDrawerOpen, screenMode });
    if (pendingEdits.size > 0) saveOfficeEdits();
    else showToast('当前没有未保存的修改');
    return;
  }

  if (e.key === 'Escape' && inlineEditActive) {
    if (targetEl?.isContentEditable) {
      targetEl.blur();
      return;
    }
    if (pendingEdits.size === 0) {
      inlineEditActive = false;
      editDrawerOpen = false;
      document.getElementById('edit-drawer')?.classList.add('hidden');
      clearInlineEditableDom();
      updateInlineEditUi();
      showToast('已退出原地编辑');
    } else {
      showToast(`尚有 ${pendingEdits.size} 处未保存修改，请先按 Ctrl+S 保存`);
    }
    return;
  }

  if (screenMode === 'instant' && currentInstant) {
    if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
      e.preventDefault();
      if (!instantSearchVisible) document.getElementById('ins-toggle-search')?.click();
      else (document.getElementById('ins-search-input') as HTMLInputElement | null)?.focus();
      return;
    }
    if (inInput) return;
    if (currentInstant.fileType === 'ppt' && pptxCtrl) {
      if (e.key === 'ArrowRight' || e.key === 'PageDown' || (instantPptMode === 'slide' && e.key === ' ')) {
        e.preventDefault();
        pptxCtrl.next();
      } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
        e.preventDefault();
        pptxCtrl.prev();
      }
    }
    if (e.key === '+' || e.key === '=') {
      e.preventDefault();
      document.getElementById('ins-zoom-in')?.click();
    } else if (e.key === '-') {
      e.preventDefault();
      document.getElementById('ins-zoom-out')?.click();
    } else if (e.key === '0') {
      e.preventDefault();
      document.getElementById('ins-zoom-val')?.click();
    }
    return;
  }

  if (screenMode !== 'viewer' || !currentDoc) return;

  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
    e.preventDefault();
    if (!searchBarVisible) {
      searchBarVisible = true;
      renderViewerShell();
      if (viewMode === 'slide') loadSlidePage(currentPage);
      else setupScrollLazyLoading();
    }
    (document.getElementById('search-input') as HTMLInputElement | null)?.focus();
    return;
  }

  if (inInput) return;

  if (e.key === 'ArrowRight' || e.key === 'PageDown' || (viewMode === 'slide' && e.key === ' ')) {
    e.preventDefault();
    scrollToPage(currentPage + 1);
  } else if (e.key === 'ArrowLeft' || e.key === 'PageUp') {
    e.preventDefault();
    scrollToPage(currentPage - 1);
  } else if (e.key === '+' || e.key === '=') {
    e.preventDefault();
    document.getElementById('btn-zoom-in')?.click();
  } else if (e.key === '-') {
    e.preventDefault();
    document.getElementById('btn-zoom-out')?.click();
  } else if (e.key === '0') {
    e.preventDefault();
    document.getElementById('zoom-val')?.click();
  }
});

window.addEventListener('resize', () => {
  if (screenMode === 'viewer') {
    applyZoomStyles();
  } else if (screenMode === 'instant') {
    if (resizeTimer) window.clearTimeout(resizeTimer);
    resizeTimer = window.setTimeout(() => {
      if (currentInstant?.fileType === 'ppt' && pptxCtrl) {
        pptxCtrl.resize().then(() => { if (inlineEditActive) bindInlineEditableDom(); });
      } else {
        applyInstantDocxZoom();
      }
    }, 180);
  }
});

let dragCounter = 0;
function setDropHint(visible: boolean) {
  let el = document.getElementById('global-drop-hint');
  if (!el) {
    el = document.createElement('div');
    el.id = 'global-drop-hint';
    el.className = 'global-drop-hint';
    el.textContent = '松手即可极速预览 Word / PPT / PDF / Excel 文档';
    document.body.appendChild(el);
  }
  el.classList.toggle('visible', visible);
}

window.addEventListener('dragenter', (e) => {
  e.preventDefault();
  dragCounter++;
  setDropHint(true);
});
window.addEventListener('dragover', (e) => {
  e.preventDefault();
});
window.addEventListener('dragleave', () => {
  dragCounter = Math.max(0, dragCounter - 1);
  if (dragCounter === 0) setDropHint(false);
});
window.addEventListener('drop', (e) => {
  e.preventDefault();
  dragCounter = 0;
  setDropHint(false);
  const f = e.dataTransfer?.files?.[0];
  if (f) handleDroppedFile(f);
});

// ==========================================
// MCP App Lifecycle
// ==========================================
app.ontoolinput = (params) => {
  receivedHostEvent = true;
  const args = (params as any)?.arguments;
  if (args?.file?.resourceUri) {
    pendingOpaqueFile = {
      name: String(args.file.name || 'document'),
      resourceUri: String(args.file.resourceUri),
    };
    void openOpaqueFile(pendingOpaqueFile, false);
    return;
  }
  if (args?.path && screenMode === 'loading') {
    screenMode = 'converting';
    root.innerHTML = `<div class="center-loading"><div class="spinner"></div><div>⚡ 正在加载文档...</div><div class="sub-path">${escapeHtml(String(args.path))}</div></div>`;
  }
};

app.ontoolresult = async (result) => {
  receivedHostEvent = true;
  const sc = extractPayload(result);
  if (!sc) return;

  if (Array.isArray(sc.recent)) {
    recentDocs = sc.recent;
  }

  if (sc.mode === 'file_viewer') {
    const f = sc.file || pendingOpaqueFile;
    if (f?.resourceUri) {
      if (activeOpaqueFile?.resourceUri === f.resourceUri) return;
      await openOpaqueFile(f, false);
    } else if (!isBusyOpening && !activeOpaqueFile) {
      renderHome();
    }
    return;
  }

  if (sc.mode === 'instant_path' && sc.fileInfo) {
    await openInstantFromInfo(sc.fileInfo, sc.viewMode);
    return;
  }

  if (sc.mode === 'viewer' && sc.doc) {
    activeOpaqueFile = null;
    enterViewer(sc.doc, sc.initialPage || 1, sc.viewMode || sc.doc.defaultViewMode, sc.initialPageImage || null);
    return;
  }

  if (sc.mode === 'error') {
    lastErrorMsg = sc.error || '预览失败';
    lastRequestedPath = sc.requestedPath || '';
    renderError();
    return;
  }

  if (sc.mode === 'home') {
    if (sc.lastDoc && !currentDoc) {
      currentDoc = sc.lastDoc;
    }
    if (!isBusyOpening && !activeOpaqueFile && !currentInstant) {
      renderHome();
    }
  }
};

app.onhostcontextchanged = (ctx) => {
  if (ctx?.theme) applyDocumentTheme(ctx.theme);
  if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
};

async function init() {
  await app.connect();
  const ctx = app.getHostContext();
  if (ctx?.theme) applyDocumentTheme(ctx.theme);
  if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);

  window.setTimeout(async () => {
    if (receivedHostEvent || isBusyOpening || activeOpaqueFile || screenMode !== 'loading') return;
    if (pendingOpaqueFile?.resourceUri) {
      await openOpaqueFile(pendingOpaqueFile, false);
      return;
    }
    try {
      const res = await app.callServerTool({ name: 'app_get_state', arguments: {} });
      if (receivedHostEvent || isBusyOpening || activeOpaqueFile || screenMode !== 'loading') return;
      const sc = extractPayload(res);
      if (Array.isArray(sc?.recent)) recentDocs = sc.recent;
      if (sc?.lastDoc) {
        enterViewer(sc.lastDoc, 1, sc.lastDoc.defaultViewMode, null);
      } else {
        renderHome();
      }
    } catch {
      if (!receivedHostEvent && !isBusyOpening && !activeOpaqueFile) {
        renderHome();
      }
    }
  }, 800);
}

init().catch((err) => {
  root.innerHTML = `<div class="center-loading">初始化失败: ${escapeHtml(String(err))}</div>`;
});
