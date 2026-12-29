import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from './mcp-lite';

const BOOT_T0 = performance.now();
let firstBootMs: number | null = null;
let bootPerfShown = false;

function formatPerf(readMs: number | undefined, renderMs: number): string {
  const parts: string[] = [];
  if (!bootPerfShown && firstBootMs !== null) {
    parts.push(`启 ${firstBootMs}ms`);
    bootPerfShown = true;
  }
  if (readMs !== undefined) parts.push(`读 ${readMs}ms`);
  parts.push(`刷 ${renderMs}ms`);
  return parts.join(' · ');
}

type FilePayload = {
  ok?: boolean;
  kind?: string;
  ext?: string;
  path: string;
  name: string;
  content: string | null;
  size: number;
  mtimeMs: number;
  eol: 'LF' | 'CRLF';
  hasBom: boolean;
  encoding: string;
  deferred?: boolean;
  dataUrl?: string;
  mimeType?: string;
  error?: string;
};

type RecentItem = {
  path: string;
  name: string;
  ext?: string;
  kind?: string;
  size?: number;
  openedAt?: string;
  exists?: boolean;
};

type RuntimeInfo = {
  id: string;
  label: string;
  cmd: string;
  exts: string[];
  kind: string;
  available: boolean;
};

type RunResult = {
  ok: boolean;
  runId: string;
  runtime?: string;
  stage?: string;
  exitCode: number;
  stdout: string;
  stderr: string;
  truncated?: boolean;
  timedOut?: boolean;
  stopped?: boolean;
  elapsedMs: number;
  compileMs?: number;
  error?: string;
  images?: Array<{ name: string; dataUrl: string }>;
};

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

const treeBtn = $<HTMLButtonElement>('treeBtn');
const tabBar = $('tabBar');
const tabsList = $('tabsList');
const tabAddBtn = $<HTMLButtonElement>('tabAddBtn');
const treePane = $('treePane');
const treeUpBtn = $<HTMLButtonElement>('treeUpBtn');
const treePath = $('treePath');
const treeRefreshBtn = $<HTMLButtonElement>('treeRefreshBtn');
const treeList = $('treeList');

const pathInput = $<HTMLInputElement>('pathInput');
const dirtyDot = $('dirtyDot');
const bindBtn = $<HTMLButtonElement>('bindBtn');
const saveBtn = $<HTMLButtonElement>('saveBtn');
const reloadBtn = $<HTMLButtonElement>('reloadBtn');
const findBtn = $<HTMLButtonElement>('findBtn');
const copyPathBtn = $<HTMLButtonElement>('copyPathBtn');
const copyContentBtn = $<HTMLButtonElement>('copyContentBtn');
const openExtBtn = $<HTMLButtonElement>('openExtBtn');
const revealBtn = $<HTMLButtonElement>('revealBtn');
const moreBtn = $<HTMLButtonElement>('moreBtn');
const moreMenu = $('moreMenu');
const zoomOutBtn = $<HTMLButtonElement>('zoomOutBtn');
const zoomResetBtn = $<HTMLButtonElement>('zoomResetBtn');
const zoomInBtn = $<HTMLButtonElement>('zoomInBtn');
const homeBtn = $<HTMLButtonElement>('homeBtn');

const modeGroup = $('modeGroup');
const modeCodeBtn = $<HTMLButtonElement>('modeCodeBtn');
const modeSplitBtn = $<HTMLButtonElement>('modeSplitBtn');
const modePreviewBtn = $<HTMLButtonElement>('modePreviewBtn');

const runGroup = $('runGroup');
const runtimeSelect = $<HTMLSelectElement>('runtimeSelect');
const runBtn = $<HTMLButtonElement>('runBtn');
const stopBtn = $<HTMLButtonElement>('stopBtn');
const consoleToggleBtn = $<HTMLButtonElement>('consoleToggleBtn');

const findBar = $('findBar');
const findInput = $<HTMLInputElement>('findInput');
const replaceInput = $<HTMLInputElement>('replaceInput');
const findPrevBtn = $<HTMLButtonElement>('findPrevBtn');
const findNextBtn = $<HTMLButtonElement>('findNextBtn');
const replaceBtn = $<HTMLButtonElement>('replaceBtn');
const replaceAllBtn = $<HTMLButtonElement>('replaceAllBtn');
const findCloseBtn = $<HTMLButtonElement>('findCloseBtn');
const findCount = $('findCount');

const bindBar = $('bindBar');
const bindPathInput = $<HTMLInputElement>('bindPathInput');
const bindConfirmBtn = $<HTMLButtonElement>('bindConfirmBtn');
const bindCancelBtn = $<HTMLButtonElement>('bindCancelBtn');

const toast = $('toast');
const toastText = $('toastText');
const toastActions = $('toastActions');

const loadingView = $('loadingView');
const loadingTip = $('loadingTip');
const homeView = $('homeView');
const recentList = $('recentList');
const imageView = $('imageView');
const previewImg = $<HTMLImageElement>('previewImg');
const imageMeta = $('imageMeta');

const workspace = $('workspace');
const editorPane = $('editorPane');
const gutter = $('gutter');
const gutterInner = $('gutterInner');
const highlightLayer = $('highlightLayer');
const highlightInner = $('highlightInner');
const editor = $<HTMLTextAreaElement>('editor');
const splitter = $('splitter');
const previewPane = $('previewPane');
const mdPreview = $('mdPreview');
const htmlPreview = $<HTMLIFrameElement>('htmlPreview');
const svgPreview = $('svgPreview');
const csvPane = $('csvPane');
const csvToolbar = $('csvToolbar');
const csvTableWrap = $('csvTableWrap');

const consolePane = $('consolePane');
const consoleMeta = $('consoleMeta');
const stdinInput = $<HTMLTextAreaElement>('stdinInput');
const consoleOut = $('consoleOut');
const consoleImages = $('consoleImages');
const consoleClearBtn = $<HTMLButtonElement>('consoleClearBtn');
const consoleCloseBtn = $<HTMLButtonElement>('consoleCloseBtn');
const shellInput = $<HTMLInputElement>('shellInput');
const shellRunBtn = $<HTMLButtonElement>('shellRunBtn');
const shellStopBtn = $<HTMLButtonElement>('shellStopBtn');

const statusLeft = $('statusLeft');
const statusRight = $('statusRight');

type TabState = {
  id: string;
  file: FilePayload;
  content: string;
  savedSnapshot: string;
  dirty: boolean;
  viewMode: 'code' | 'split' | 'preview';
  scrollTop: number;
  scrollLeft: number;
  selStart: number;
  selEnd: number;
  lastPerf: string;
};

type DirEntry = {
  name: string;
  path: string;
  isDir: boolean;
  ext: string;
  kind: string;
  size: number;
};

const MAX_TABS = 20;
const tabs: TabState[] = [];
let activeTabId: string | null = null;
let treeOpen = false;
let currentTreeDir = '';
let currentTreeParent: string | null = null;
let currentTreeEntries: DirEntry[] = [];
const NON_TEXT_OFFICE_EXTS = new Set(['.xlsx', '.xls', '.xlsm', '.ods', '.pdf', '.docx', '.doc', '.rtf', '.odt', '.pptx', '.ppt', '.odp']);

let zoomPct = 100;
function getLineHeight(): number {
  return Math.max(14, Math.round((20 * zoomPct) / 100));
}
let currentFile: FilePayload | null = null;
let savedSnapshot = '';
let dirty = false;
let saving = false;
let toastTimer: number | null = null;
let lastFindPos = -1;
let activeOpaqueToken = 0;
let viewMode: 'code' | 'split' | 'preview' = 'code';
let runtimes: RuntimeInfo[] = [];
let activeRunId: string | null = null;
let activeShellId: string | null = null;
let shellHistory: string[] = [];
let shellHistIdx = -1;
let previewTimer: number | null = null;
let mdBatchTimer: number | null = null;
let previewGen = 0;
let scrollRaf: number | null = null;
let cachedLines: string[] = [''];
let renderedStart = -1;
let renderedEnd = -1;
let renderedExt = '';
let renderedTotal = 0;
let lastPerf = '';
let consoleLogs: string[] = [];
const HL_SLICE_MAX_CHARS = 40000;
const HL_OVERSCAN = 28;
const HL_EXTS = new Set([
  '.py', '.pyw', '.c', '.h', '.cpp', '.cc', '.cxx', '.hpp', '.hh', '.cs',
  '.java', '.kt', '.go', '.rs', '.js', '.mjs', '.cjs', '.ts', '.tsx', '.jsx',
  '.vue', '.svelte', '.html', '.htm', '.xml', '.svg', '.css', '.scss', '.less',
  '.json', '.jsonc', '.yaml', '.yml', '.toml', '.sql', '.sh', '.bash', '.ps1', '.md', '.mdx',
]);

function highlightCode(raw: string, ext: string): string {
  const esc = escapeHtml(raw);
  if (ext === '.html' || ext === '.htm' || ext === '.xml' || ext === '.svg' || ext === '.vue' || ext === '.svelte') {
    return esc
      .replace(/(&lt;!--[\s\S]*?--&gt;)/g, '<span class="tok-cmt">$1</span>')
      .replace(/(&quot;[^&]*?&quot;|&#39;[^&]*?&#39;)/g, '<span class="tok-str">$1</span>')
      .replace(/(&lt;\/?[a-zA-Z0-9_-]+)/g, '<span class="tok-tag">$1</span>');
  }
  const pyLike = ext === '.py' || ext === '.pyw' || ext === '.sh' || ext === '.bash' || ext === '.ps1' || ext === '.yaml' || ext === '.yml' || ext === '.toml';
  const cmtRe = pyLike ? '(#[^\\n]*)' : '(\\/\\/[^\\n]*|\\/\\*[\\s\\S]*?\\*\\/)';
  const kwList = pyLike
    ? 'def|class|import|from|as|return|if|elif|else|for|while|break|continue|pass|try|except|finally|with|lambda|yield|True|False|None|and|or|not|in|is|async|await|function|param|foreach'
    : 'const|let|var|function|return|if|else|for|while|do|switch|case|break|continue|class|struct|typedef|enum|interface|type|export|import|from|default|try|catch|finally|throw|new|async|await|true|false|null|undefined|int|char|float|double|void|long|short|unsigned|signed|include|define|static|public|private|protected|select|from|where|insert|update|delete|create|table';
  const tokenRe = new RegExp(`${cmtRe}|(&quot;(?:\\\\.|[^&]|&(?!quot;))*?&quot;|&#39;(?:\\\\.|[^&]|&(?!#39;))*?&#39;)|\\b(${kwList})\\b|\\b(\\d+(?:\\.\\d+)?)\\b`, 'g');
  return esc.replace(tokenRe, (m, cmt, str, kw, num) => {
    if (cmt) return `<span class="tok-cmt">${cmt}</span>`;
    if (str) return `<span class="tok-str">${str}</span>`;
    if (kw) return `<span class="tok-kw">${kw}</span>`;
    if (num) return `<span class="tok-num">${num}</span>`;
    return m;
  });
}

function syncOverlayTransform() {
  const lh = getLineHeight();
  const offsetY = Math.max(0, renderedStart) * lh - editor.scrollTop;
  gutterInner.style.transform = `translate3d(0, ${offsetY}px, 0)`;
  highlightInner.style.transform = `translate3d(${-editor.scrollLeft}px, ${offsetY}px, 0)`;
}

function renderViewport(force = false) {
  const lh = getLineHeight();
  const total = cachedLines.length;
  const scrollTop = editor.scrollTop;
  const viewH = editor.clientHeight || 600;
  const visStart = Math.max(0, Math.floor(scrollTop / lh));
  const visEnd = Math.min(total, Math.ceil((scrollTop + viewH) / lh));
  const ext = currentFile ? getExt(currentFile.name) : '';

  if (
    !force &&
    renderedStart >= 0 &&
    renderedExt === ext &&
    renderedTotal === total &&
    visStart >= renderedStart + (renderedStart === 0 ? 0 : 8) &&
    visEnd <= renderedEnd - (renderedEnd >= total ? 0 : 8)
  ) {
    syncOverlayTransform();
    return;
  }

  const start = Math.max(0, visStart - HL_OVERSCAN);
  const end = Math.min(total, visEnd + HL_OVERSCAN);
  let numOut = '';
  for (let i = start; i < end; i++) numOut += `${i + 1}\n`;
  gutterInner.textContent = numOut;

  const sliceText = cachedLines.slice(start, end).join('\n');
  const shouldHl = Boolean(
    currentFile &&
    currentFile.kind !== 'image' &&
    HL_EXTS.has(ext) &&
    sliceText.length <= HL_SLICE_MAX_CHARS,
  );
  if (!shouldHl) {
    editor.classList.remove('hl-on');
    highlightInner.innerHTML = '';
  } else {
    editor.classList.add('hl-on');
    highlightInner.innerHTML = highlightCode(sliceText, ext) + '\n';
  }

  renderedStart = start;
  renderedEnd = end;
  renderedExt = ext;
  renderedTotal = total;
  syncOverlayTransform();
}

function updateHighlight() {
  renderViewport(true);
}

const RUNNABLE_EXTS = new Set(['.py', '.pyw', '.c', '.cpp', '.cc', '.cxx', '.js', '.mjs', '.cjs', '.ps1']);
const IMAGE_EXTS = new Set(['.png', '.jpg', '.jpeg', '.gif', '.webp', '.bmp', '.ico']);
const IMAGE_MIME_MAP: Record<string, string> = {
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.jpeg': 'image/jpeg',
  '.gif': 'image/gif',
  '.webp': 'image/webp',
  '.bmp': 'image/bmp',
  '.ico': 'image/x-icon',
};
let lastOpaqueUri = '';

function base64ToBytes(b64: string): Uint8Array {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

const app = new App({ name: 'File Studio', version: '1.0.0' }, {});

function getExt(nameOrPath: string): string {
  const m = String(nameOrPath || '').toLowerCase().match(/(\.[a-z0-9]+)$/);
  return m ? m[1] : '';
}

function getKind(nameOrPath: string, hint?: string): string {
  if (hint && hint !== 'text') return hint;
  const e = getExt(nameOrPath);
  if (IMAGE_EXTS.has(e)) return 'image';
  if (e === '.md' || e === '.mdx') return 'markdown';
  if (e === '.html' || e === '.htm') return 'html';
  if (e === '.svg') return 'svg';
  if (e === '.csv' || e === '.tsv') return 'csv';
  return 'text';
}

function formatSize(bytes = 0): string {
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / 1024 / 1024).toFixed(2)} MB`;
}

function escapeHtml(str: string): string {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function showToast(
  msg: string,
  kind: 'ok' | 'err' | 'warn' = 'ok',
  persistent = false,
  actions?: Array<{ label: string; onClick: () => void }>,
) {
  if (toastTimer) { window.clearTimeout(toastTimer); toastTimer = null; }
  toast.className = `fs-toast show ${kind}`;
  toastText.textContent = msg;
  toastActions.innerHTML = '';
  if (actions && actions.length) {
    for (const a of actions) {
      const b = document.createElement('button');
      b.className = 'fs-btn';
      b.textContent = a.label;
      b.onclick = () => a.onClick();
      toastActions.appendChild(b);
    }
  }
  if (!persistent) {
    toastTimer = window.setTimeout(() => {
      toast.className = 'fs-toast';
    }, 3000);
  }
}

// ==========================================
// 轻量 Markdown 渲染器（零外部依赖）
// ==========================================
function renderInlineMd(s: string): string {
  let out = escapeHtml(s);
  out = out.replace(/`([^`]+)`/g, '<code>$1</code>');
  out = out.replace(/\*\*([^*]+)\*\*/g, '<strong>$1</strong>');
  out = out.replace(/\*([^*]+)\*/g, '<em>$1</em>');
  out = out.replace(/\[([^\]]+)\]\((https?:\/\/[^)\s]+)\)/g, '<a href="$2" target="_blank" rel="noopener">$1</a>');
  return out;
}

function renderMarkdown(md: string): string {
  const lines = md.replace(/\r\n/g, '\n').split('\n');
  const html: string[] = [];
  let inCode = false;
  let codeBuf: string[] = [];
  let inList = false;
  let tableBuf: string[][] = [];

  const flushList = () => {
    if (inList) { html.push('</ul>'); inList = false; }
  };
  const flushTable = () => {
    if (!tableBuf.length) return;
    html.push('<table>');
    tableBuf.forEach((row, idx) => {
      if (idx === 1 && row.every((c) => /^:?-+:?$/.test(c.trim()))) return;
      const tag = idx === 0 ? 'th' : 'td';
      html.push('<tr>' + row.map((c) => `<${tag}>${renderInlineMd(c.trim())}</${tag}>`).join('') + '</tr>');
    });
    html.push('</table>');
    tableBuf = [];
  };

  for (const line of lines) {
    if (line.trim().startsWith('```')) {
      flushList(); flushTable();
      if (!inCode) {
        inCode = true;
        codeBuf = [];
      } else {
        inCode = false;
        html.push(`<pre><code>${escapeHtml(codeBuf.join('\n'))}</code></pre>`);
      }
      continue;
    }
    if (inCode) {
      codeBuf.push(line);
      continue;
    }
    if (/^\s*\|.*\|\s*$/.test(line)) {
      flushList();
      const cells = line.trim().replace(/^\||\|$/g, '').split('|');
      tableBuf.push(cells);
      continue;
    } else {
      flushTable();
    }

    const hMatch = line.match(/^(#{1,6})\s+(.*)$/);
    if (hMatch) {
      flushList();
      const lv = hMatch[1].length;
      html.push(`<h${lv}>${renderInlineMd(hMatch[2])}</h${lv}>`);
      continue;
    }
    if (/^[-*+]\s+/.test(line.trim())) {
      if (!inList) { html.push('<ul>'); inList = true; }
      html.push(`<li>${renderInlineMd(line.trim().replace(/^[-*+]\s+/, ''))}</li>`);
      continue;
    }
    if (/^>\s?/.test(line)) {
      flushList();
      html.push(`<blockquote>${renderInlineMd(line.replace(/^>\s?/, ''))}</blockquote>`);
      continue;
    }
    if (/^---+$/.test(line.trim())) {
      flushList();
      html.push('<hr/>');
      continue;
    }
    if (!line.trim()) {
      flushList();
      continue;
    }
    flushList();
    html.push(`<p>${renderInlineMd(line)}</p>`);
  }
  if (inCode) html.push(`<pre><code>${escapeHtml(codeBuf.join('\n'))}</code></pre>`);
  flushList();
  flushTable();
  return html.join('\n');
}

// ==========================================
// 轻量 CSV / TSV 解析与序列化
// ==========================================
function parseCsv(text: string, sep: string): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = '';
  let inQuotes = false;
  const s = text.replace(/\r\n/g, '\n');
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (inQuotes) {
      if (ch === '"' && s[i + 1] === '"') {
        field += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        field += ch;
      }
    } else {
      if (ch === '"') {
        inQuotes = true;
      } else if (ch === sep) {
        row.push(field);
        field = '';
      } else if (ch === '\n') {
        row.push(field);
        rows.push(row);
        row = [];
        field = '';
      } else {
        field += ch;
      }
    }
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows.length ? rows : [['']];
}

function serializeCsv(rows: string[][], sep: string): string {
  return rows
    .map((r) =>
      r
        .map((c) => {
          const val = String(c ?? '');
          if (val.includes('"') || val.includes('\n') || val.includes(sep)) {
            return `"${val.replace(/"/g, '""')}"`;
          }
          return val;
        })
        .join(sep),
    )
    .join('\n');
}

let csvRows: string[][] = [];
let csvSep = ',';
let csvColCount = 1;
let csvTbody: HTMLTableSectionElement | null = null;
let csvRenderedStart = -1;
let csvRenderedEnd = -1;
let csvScrollRaf: number | null = null;
const CSV_ROW_H = 26;
const CSV_OVERSCAN = 10;

function renderCsvVisibleRows(force = false) {
  if (!csvTbody) return;
  const total = csvRows.length;
  const scrollTop = csvTableWrap.scrollTop;
  const viewH = csvTableWrap.clientHeight || 500;
  const visStart = Math.max(0, Math.floor(scrollTop / CSV_ROW_H));
  const visEnd = Math.min(total, Math.ceil((scrollTop + viewH) / CSV_ROW_H));
  if (
    !force &&
    csvRenderedStart >= 0 &&
    visStart >= csvRenderedStart + (csvRenderedStart === 0 ? 0 : 3) &&
    visEnd <= csvRenderedEnd - (csvRenderedEnd >= total ? 0 : 3)
  ) {
    return;
  }
  const start = Math.max(0, visStart - CSV_OVERSCAN);
  const end = Math.min(total, visEnd + CSV_OVERSCAN);
  csvRenderedStart = start;
  csvRenderedEnd = end;

  const frag = document.createDocumentFragment();
  if (start > 0) {
    const sp = document.createElement('tr');
    sp.className = 'fs-csv-spacer';
    const td = document.createElement('td');
    td.colSpan = csvColCount + 1;
    td.style.height = `${start * CSV_ROW_H}px`;
    sp.appendChild(td);
    frag.appendChild(sp);
  }
  for (let rIdx = start; rIdx < end; rIdx++) {
    const row = csvRows[rIdx] || [];
    const tr = document.createElement('tr');
    tr.dataset.r = String(rIdx);
    const num = document.createElement('th');
    num.textContent = String(rIdx + 1);
    tr.appendChild(num);
    for (let c = 0; c < csvColCount; c++) {
      const td = document.createElement('td');
      td.contentEditable = 'true';
      td.dataset.c = String(c);
      td.textContent = row[c] ?? '';
      tr.appendChild(td);
    }
    frag.appendChild(tr);
  }
  if (end < total) {
    const sp = document.createElement('tr');
    sp.className = 'fs-csv-spacer';
    const td = document.createElement('td');
    td.colSpan = csvColCount + 1;
    td.style.height = `${(total - end) * CSV_ROW_H}px`;
    sp.appendChild(td);
    frag.appendChild(sp);
  }
  csvTbody.innerHTML = '';
  csvTbody.appendChild(frag);
}

function renderCsvEditor() {
  if (!currentFile) return;
  csvSep = getExt(currentFile.name) === '.tsv' ? '\t' : ',';
  csvRows = parseCsv(editor.value, csvSep);
  csvColCount = Math.max(1, ...csvRows.map((r) => r.length));
  const table = document.createElement('table');
  table.className = 'fs-csv-table';
  const thead = document.createElement('thead');
  const htr = document.createElement('tr');
  const corner = document.createElement('th');
  corner.textContent = '#';
  htr.appendChild(corner);
  for (let c = 0; c < csvColCount; c++) {
    const th = document.createElement('th');
    th.textContent = String.fromCharCode(65 + (c % 26)) + (c >= 26 ? String(Math.floor(c / 26)) : '');
    htr.appendChild(th);
  }
  thead.appendChild(htr);
  table.appendChild(thead);

  csvTbody = document.createElement('tbody');
  table.appendChild(csvTbody);
  csvTableWrap.innerHTML = '';
  csvTableWrap.appendChild(table);
  csvRenderedStart = -1;
  csvRenderedEnd = -1;
  renderCsvVisibleRows(true);
}

csvTableWrap.addEventListener('scroll', () => {
  if (csvScrollRaf !== null) return;
  csvScrollRaf = window.requestAnimationFrame(() => {
    csvScrollRaf = null;
    renderCsvVisibleRows(false);
  });
});

csvTableWrap.addEventListener('input', (e) => {
  const td = (e.target as HTMLElement | null)?.closest('td[data-c]') as HTMLTableCellElement | null;
  const tr = td?.closest('tr[data-r]') as HTMLTableRowElement | null;
  if (!td || !tr) return;
  const rIdx = Number(tr.dataset.r);
  const cIdx = Number(td.dataset.c);
  if (!Number.isFinite(rIdx) || !Number.isFinite(cIdx) || !csvRows[rIdx]) return;
  while (csvRows[rIdx].length <= cIdx) csvRows[rIdx].push('');
  csvRows[rIdx][cIdx] = td.textContent || '';
  editor.value = serializeCsv(csvRows, csvSep);
  cachedLines = editor.value.split('\n');
  renderViewport(true);
  setDirty(editor.value !== savedSnapshot);
});

// ==========================================
// 预览更新 (Markdown / HTML sandbox / SVG / CSV)
// ==========================================
function injectConsoleBridge(rawHtml: string): string {
  const bridge = `<script>
(function(){
  function send(level, args){
    try {
      parent.postMessage({ __fsConsole: true, level: level, text: Array.from(args).map(function(a){
        if (typeof a === 'object') { try { return JSON.stringify(a); } catch(e) { return String(a); } }
        return String(a);
      }).join(' ') }, '*');
    } catch(e){}
  }
  ['log','warn','error'].forEach(function(lv){
    var orig = console[lv];
    console[lv] = function(){ send(lv, arguments); return orig && orig.apply(console, arguments); };
  });
  window.addEventListener('error', function(e){ send('error', [e.message || 'Script error']); });
})();
<\/script>`;
  if (/<head[^>]*>/i.test(rawHtml)) {
    return rawHtml.replace(/<head[^>]*>/i, (m) => `${m}\n${bridge}`);
  }
  return bridge + '\n' + rawHtml;
}

window.addEventListener('message', (e) => {
  if (e.data && e.data.__fsConsole) {
    const lv = String(e.data.level || 'log').toUpperCase();
    consoleLogs.push(`[HTML ${lv}] ${e.data.text}`);
    if (consoleLogs.length > 100) consoleLogs.shift();
    if (consolePane.classList.contains('open')) {
      consoleOut.textContent = consoleLogs.join('\n');
      consoleMeta.textContent = 'HTML 预览控制台';
    }
  }
});

function clearMdBatchTimer() {
  if (mdBatchTimer !== null) {
    window.clearTimeout(mdBatchTimer);
    mdBatchTimer = null;
  }
}

function findSafeMdBreak(lines: string[], start: number, targetEnd: number): number {
  let end = Math.min(lines.length, targetEnd);
  let inFence = false;
  for (let i = start; i < end; i++) {
    if (lines[i].trim().startsWith('```')) inFence = !inFence;
  }
  while (inFence && end < lines.length) {
    if (lines[end].trim().startsWith('```')) inFence = false;
    end++;
  }
  return end;
}

function renderMarkdownProgressive(md: string, gen: number) {
  clearMdBatchTimer();
  const lines = md.replace(/\r\n/g, '\n').split('\n');
  if (lines.length <= 150) {
    mdPreview.innerHTML = renderMarkdown(md);
    return;
  }
  let cursor = 0;
  const firstEnd = findSafeMdBreak(lines, cursor, 120);
  mdPreview.innerHTML = renderMarkdown(lines.slice(cursor, firstEnd).join('\n'));
  cursor = firstEnd;

  const pump = () => {
    if (gen !== previewGen || cursor >= lines.length) return;
    const nextEnd = findSafeMdBreak(lines, cursor, cursor + 150);
    mdPreview.insertAdjacentHTML('beforeend', renderMarkdown(lines.slice(cursor, nextEnd).join('\n')));
    cursor = nextEnd;
    if (cursor < lines.length) {
      mdBatchTimer = window.setTimeout(pump, 0);
    }
  };
  if (cursor < lines.length) {
    mdBatchTimer = window.setTimeout(pump, 0);
  }
}

function updatePreview(gen = ++previewGen) {
  if (!currentFile || viewMode === 'code') return;
  const kind = getKind(currentFile.name, currentFile.kind);
  mdPreview.style.display = 'none';
  htmlPreview.style.display = 'none';
  svgPreview.style.display = 'none';
  csvPane.style.display = 'none';

  if (kind === 'markdown') {
    mdPreview.style.display = 'block';
    renderMarkdownProgressive(editor.value, gen);
  } else if (kind === 'html') {
    consoleLogs = [];
    htmlPreview.style.display = 'block';
    htmlPreview.srcdoc = injectConsoleBridge(editor.value);
  } else if (kind === 'svg') {
    svgPreview.style.display = 'flex';
    const b64 = btoa(unescape(encodeURIComponent(editor.value)));
    svgPreview.innerHTML = `<img src="data:image/svg+xml;base64,${b64}" alt="SVG 预览" />`;
  } else if (kind === 'csv') {
    csvPane.style.display = 'flex';
    renderCsvEditor();
  }
}

function schedulePreviewUpdate() {
  if (viewMode === 'code') return;
  if (previewTimer) window.clearTimeout(previewTimer);
  previewTimer = window.setTimeout(() => updatePreview(++previewGen), 180);
}

function setViewMode(next: 'code' | 'split' | 'preview') {
  viewMode = next;
  clearMdBatchTimer();
  const gen = ++previewGen;
  modeCodeBtn.classList.toggle('active', next === 'code');
  modeSplitBtn.classList.toggle('active', next === 'split');
  modePreviewBtn.classList.toggle('active', next === 'preview');

  editorPane.style.display = next === 'preview' ? 'none' : 'flex';
  splitter.style.display = next === 'split' ? 'block' : 'none';
  previewPane.style.display = next === 'code' ? 'none' : 'flex';

  if (next === 'code') {
    editorPane.style.flex = '1 1 auto';
  } else if (next === 'split') {
    editorPane.style.flex = '1 1 50%';
    previewPane.style.flex = '1 1 50%';
  } else {
    previewPane.style.flex = '1 1 auto';
  }
  if (next !== 'code') {
    window.requestAnimationFrame(() => {
      if (gen === previewGen) updatePreview(gen);
    });
  }
}

function updateGutter() {
  cachedLines = editor.value.split('\n');
  renderViewport(true);
}

function updateCursorStatus() {
  if (!currentFile) {
    statusLeft.textContent = '就绪';
    statusRight.textContent = 'UTF-8';
    return;
  }
  const perfSuffix = lastPerf ? ` · ${lastPerf}` : '';
  if (currentFile.kind === 'image') {
    statusLeft.textContent = `${currentFile.name} · 图片预览`;
    statusRight.textContent = `${formatSize(currentFile.size)}${perfSuffix}`;
    return;
  }
  const pos = editor.selectionStart || 0;
  const before = editor.value.slice(0, pos);
  const parts = before.split('\n');
  const row = parts.length;
  const col = parts[parts.length - 1].length + 1;
  const boundFlag = currentFile.path ? '' : ' [未绑定路径]';
  statusLeft.textContent = `${currentFile.name}${dirty ? ' • 未保存' : ''}${boundFlag} · 行 ${row}, 列 ${col}`;
  statusRight.textContent = `${currentFile.encoding || 'UTF-8'} · ${currentFile.eol || 'LF'} · ${formatSize(currentFile.size)}${perfSuffix}`;
}

function setDirty(v: boolean) {
  dirty = v;
  dirtyDot.classList.toggle('show', dirty);
  const hasFile = Boolean(currentFile && currentFile.kind !== 'image');
  const hasPath = Boolean(currentFile?.path);
  saveBtn.disabled = !hasFile || !dirty || saving;
  bindBtn.disabled = !hasFile;
  const bindLabel = bindBtn.querySelector('span');
  if (bindLabel) bindLabel.textContent = hasPath ? '另存为' : '绑定路径 / 另存为';
  copyPathBtn.disabled = !hasPath;
  openExtBtn.disabled = !hasPath;
  copyContentBtn.disabled = !hasFile;
  const activeTab = activeTabId ? tabs.find((t) => t.id === activeTabId) : null;
  if (activeTab && activeTab.dirty !== v) {
    activeTab.dirty = v;
    renderTabBar();
  }
  updateCursorStatus();
}

function tabKeyFor(file: FilePayload): string {
  if (file.path) return file.path.toLowerCase();
  return `opaque:${lastOpaqueUri || file.name}`;
}

function saveActiveTabState() {
  if (!activeTabId || !currentFile) return;
  const tab = tabs.find((t) => t.id === activeTabId);
  if (!tab) return;
  tab.file = currentFile;
  tab.dirty = dirty;
  tab.lastPerf = lastPerf;
  if (currentFile.kind !== 'image') {
    tab.content = editor.value;
    tab.savedSnapshot = savedSnapshot;
    tab.viewMode = viewMode;
    tab.scrollTop = editor.scrollTop;
    tab.scrollLeft = editor.scrollLeft;
    tab.selStart = editor.selectionStart || 0;
    tab.selEnd = editor.selectionEnd || 0;
  }
}

function renderTabBar() {
  if (!tabs.length) {
    tabBar.style.display = 'none';
    tabsList.innerHTML = '';
    return;
  }
  tabBar.style.display = 'flex';
  tabsList.innerHTML = '';
  for (const tab of tabs) {
    const btn = document.createElement('button');
    btn.className = `fs-tab${tab.id === activeTabId ? ' active' : ''}`;
    btn.title = tab.file.path || tab.file.name;
    const nameSpan = document.createElement('span');
    nameSpan.className = 'fs-tab-name';
    nameSpan.textContent = tab.file.name;
    btn.appendChild(nameSpan);
    if (tab.dirty) {
      const dot = document.createElement('span');
      dot.className = 'fs-tab-dot';
      dot.title = '未保存';
      btn.appendChild(dot);
    }
    const closeSpan = document.createElement('span');
    closeSpan.className = 'fs-tab-close';
    closeSpan.textContent = '×';
    closeSpan.title = '关闭标签';
    closeSpan.onclick = (ev) => {
      ev.stopPropagation();
      closeTab(tab.id);
    };
    btn.appendChild(closeSpan);
    btn.onclick = () => switchToTab(tab.id);
    btn.addEventListener('auxclick', (ev) => {
      if (ev.button === 1) {
        ev.preventDefault();
        closeTab(tab.id);
      }
    });
    tabsList.appendChild(btn);
  }
}

function switchToTab(id: string) {
  const tab = tabs.find((t) => t.id === id);
  if (!tab) return;
  if (id === activeTabId && currentFile && homeView.style.display === 'none') return;
  saveActiveTabState();

  const t0 = performance.now();
  activeTabId = tab.id;
  currentFile = tab.file;
  const kind = getKind(currentFile.name, currentFile.kind);
  currentFile.kind = kind;
  pathInput.value = currentFile.path || '';
  loadingView.style.display = 'none';
  homeView.style.display = 'none';
  bindBar.classList.remove('open');

  if (kind === 'image') {
    workspace.style.display = 'none';
    imageView.style.display = 'flex';
    modeGroup.style.display = 'none';
    runGroup.style.display = 'none';
    previewImg.src = currentFile.dataUrl || '';
    reloadBtn.disabled = !currentFile.path;
    revealBtn.disabled = !currentFile.path;
    findBtn.disabled = true;
    saveBtn.disabled = true;
    bindBtn.style.display = 'none';
    lastPerf = `切 ${Math.max(0, Math.round(performance.now() - t0))}ms`;
    dirty = false;
    dirtyDot.classList.remove('show');
    renderTabBar();
    highlightActiveInTree();
    updateCursorStatus();
    return;
  }

  imageView.style.display = 'none';
  workspace.style.display = 'flex';
  editor.value = tab.content;
  savedSnapshot = tab.savedSnapshot;
  cachedLines = editor.value.split('\n');
  renderedStart = -1;
  renderedEnd = -1;
  reloadBtn.disabled = !currentFile.path;
  revealBtn.disabled = !currentFile.path;
  findBtn.disabled = false;

  const canPreview = ['markdown', 'html', 'svg', 'csv'].includes(kind);
  modeGroup.style.display = canPreview ? 'flex' : 'none';
  if (kind === 'csv') {
    modePreviewBtn.textContent = '表格';
    modeSplitBtn.textContent = '分屏';
  } else {
    modePreviewBtn.textContent = '预览';
    modeSplitBtn.textContent = '分屏';
  }
  setViewMode(tab.viewMode);
  syncRuntimesUi(getExt(currentFile.name));
  editor.scrollTop = tab.scrollTop;
  editor.scrollLeft = tab.scrollLeft;
  try { editor.setSelectionRange(tab.selStart, tab.selEnd); } catch {}
  renderViewport(true);
  lastPerf = `切 ${Math.max(0, Math.round(performance.now() - t0))}ms`;
  setDirty(tab.dirty);
  renderTabBar();
  highlightActiveInTree();
}

function closeTab(id: string) {
  const idx = tabs.findIndex((t) => t.id === id);
  if (idx < 0) return;
  if (id === activeTabId) saveActiveTabState();
  const target = tabs[idx];
  if (target.dirty && !window.confirm(`「${target.file.name}」有未保存修改，确定关闭标签吗？`)) return;
  tabs.splice(idx, 1);
  if (activeTabId === id) {
    activeTabId = null;
    if (tabs.length > 0) {
      const next = tabs[Math.min(idx, tabs.length - 1)];
      switchToTab(next.id);
    } else {
      renderTabBar();
      app.callServerTool({ name: 'app_list_recent', arguments: {} }).then((res) => {
        showHome((res.structuredContent as { recent?: RecentItem[] })?.recent || []);
      }).catch(() => showHome([]));
    }
  } else {
    renderTabBar();
  }
}

function highlightActiveInTree() {
  if (!treeOpen) return;
  const activeLow = (currentFile?.path || '').toLowerCase();
  treeList.querySelectorAll<HTMLButtonElement>('.fs-tree-item').forEach((el) => {
    const p = (el.dataset.path || '').toLowerCase();
    el.classList.toggle('active', Boolean(activeLow && p === activeLow));
  });
}

function renderTreeEntries() {
  treeList.innerHTML = '';
  const shortName = currentTreeDir ? (currentTreeDir.split(/[\\/]/).filter(Boolean).pop() || currentTreeDir) : '目录';
  treePath.textContent = shortName;
  treePath.title = currentTreeDir;
  treeUpBtn.disabled = !currentTreeParent;

  if (!currentTreeEntries.length) {
    const empty = document.createElement('div');
    empty.className = 'fs-tree-empty';
    empty.textContent = '此目录为空';
    treeList.appendChild(empty);
    return;
  }
  const activeLow = (currentFile?.path || '').toLowerCase();
  const frag = document.createDocumentFragment();
  for (const ent of currentTreeEntries) {
    const btn = document.createElement('button');
    btn.className = `fs-tree-item${ent.isDir ? ' is-dir' : ''}${!ent.isDir && activeLow && ent.path.toLowerCase() === activeLow ? ' active' : ''}`;
    btn.dataset.path = ent.path;
    btn.title = ent.path;
    const icon = document.createElement('span');
    icon.className = 'fs-tree-icon';
    icon.textContent = ent.isDir ? '▸' : '·';
    const label = document.createElement('span');
    label.className = 'fs-tree-item-name';
    label.textContent = ent.name;
    btn.appendChild(icon);
    btn.appendChild(label);
    btn.onclick = () => {
      if (ent.isDir) {
        loadTree(ent.path);
      } else if (NON_TEXT_OFFICE_EXTS.has(ent.ext)) {
        showToast(`${ent.name} 请用表格/文档预览器打开`, 'warn', true, [
          {
            label: '外部打开',
            onClick: () => app.callServerTool({ name: 'app_open_external', arguments: { path: ent.path } }),
          },
        ]);
      } else {
        openFile(ent.path);
      }
    };
    frag.appendChild(btn);
  }
  treeList.appendChild(frag);
}

async function loadTree(dir?: string) {
  treeList.innerHTML = '<div class="fs-tree-empty">正在读取目录…</div>';
  try {
    const res = await app.callServerTool({ name: 'app_list_dir', arguments: dir ? { dir } : {} });
    const data = res.structuredContent as { ok?: boolean; dir?: string; parent?: string | null; entries?: DirEntry[]; error?: string };
    if (!data?.ok) {
      treeList.innerHTML = `<div class="fs-tree-empty">${escapeHtml(data?.error || '读取失败')}</div>`;
      return;
    }
    currentTreeDir = data.dir || '';
    currentTreeParent = data.parent ?? null;
    currentTreeEntries = Array.isArray(data.entries) ? data.entries : [];
    renderTreeEntries();
  } catch (err: any) {
    treeList.innerHTML = `<div class="fs-tree-empty">${escapeHtml(String(err?.message || err))}</div>`;
  }
}

function toggleTree(force?: boolean) {
  treeOpen = typeof force === 'boolean' ? force : !treeOpen;
  treePane.classList.toggle('open', treeOpen);
  treeBtn.classList.toggle('primary', treeOpen);
  if (treeOpen && !currentTreeDir) {
    const startDir = currentFile?.path ? currentFile.path : undefined;
    loadTree(startDir);
  } else if (treeOpen) {
    highlightActiveInTree();
  }
}

function syncRuntimesUi(ext: string) {
  const avail = runtimes.filter((r) => r.available);
  const runnable = RUNNABLE_EXTS.has(ext) && avail.length > 0;
  runGroup.style.display = runnable ? 'flex' : 'none';
  if (!runnable) return;

  runtimeSelect.innerHTML = '';
  for (const rt of avail) {
    const opt = document.createElement('option');
    opt.value = rt.id;
    opt.textContent = rt.label;
    runtimeSelect.appendChild(opt);
  }
  const matched = avail.find((r) => r.exts.includes(ext));
  if (matched) runtimeSelect.value = matched.id;
}

function showLoading(tip = '正在读取文件…') {
  loadingTip.textContent = tip;
  loadingView.style.display = 'flex';
  homeView.style.display = 'none';
  workspace.style.display = 'none';
  imageView.style.display = 'none';
  statusLeft.textContent = tip;
}

function showHome(recent: RecentItem[] = []) {
  saveActiveTabState();
  activeTabId = null;
  currentFile = null;
  dirty = false;
  lastPerf = '';
  clearMdBatchTimer();
  dirtyDot.classList.remove('show');
  loadingView.style.display = 'none';
  homeView.style.display = 'flex';
  renderTabBar();
  workspace.style.display = 'none';
  imageView.style.display = 'none';
  modeGroup.style.display = 'none';
  runGroup.style.display = 'none';
  bindBar.classList.remove('open');
  bindBtn.style.display = 'none';
  saveBtn.disabled = true;
  reloadBtn.disabled = true;
  findBtn.disabled = true;
  revealBtn.disabled = true;
  findBar.classList.remove('open');

  recentList.innerHTML = '';
  if (!recent.length) {
    const empty = document.createElement('p');
    empty.textContent = '暂无最近记录。在上方粘贴任意本地文件路径（不限后缀），或直接从文件树点击打开。';
    recentList.appendChild(empty);
    return;
  }
  for (const item of recent) {
    const btn = document.createElement('button');
    btn.className = 'fs-recent-item';
    const badge = (item.kind || 'text').toUpperCase();
    btn.innerHTML = `
      <span class="fs-badge k-${escapeHtml(item.kind || 'text')}">${escapeHtml(badge)}</span>
      <div style="min-width:0;flex:1;">
        <div class="fs-recent-name"></div>
        <div class="fs-recent-path"></div>
      </div>
      <span style="font-size:11px;color:var(--fs-muted);flex-shrink:0;">${formatSize(item.size)}</span>
    `;
    (btn.querySelector('.fs-recent-name') as HTMLElement).textContent = item.name;
    (btn.querySelector('.fs-recent-path') as HTMLElement).textContent = item.path;
    btn.onclick = () => openFile(item.path);
    recentList.appendChild(btn);
  }
  updateCursorStatus();
}

function applyFile(file: FilePayload, readMs?: number) {
  saveActiveTabState();
  const tRender0 = performance.now();
  currentFile = file;
  const kind = getKind(file.name, file.kind);
  currentFile.kind = kind;
  pathInput.value = file.path || '';
  loadingView.style.display = 'none';
  homeView.style.display = 'none';
  bindBar.classList.remove('open');

  const id = tabKeyFor(currentFile);
  let tab = tabs.find((t) => t.id === id);
  if (!tab) {
    if (tabs.length >= MAX_TABS) {
      const evictIdx = tabs.findIndex((t) => !t.dirty && t.id !== activeTabId);
      if (evictIdx >= 0) tabs.splice(evictIdx, 1);
      else tabs.shift();
    }
    tab = {
      id,
      file: currentFile,
      content: currentFile.content || '',
      savedSnapshot: currentFile.content || '',
      dirty: false,
      viewMode: 'code',
      scrollTop: 0,
      scrollLeft: 0,
      selStart: 0,
      selEnd: 0,
      lastPerf: '',
    };
    tabs.push(tab);
  }
  activeTabId = id;

  if (kind === 'image') {
    workspace.style.display = 'none';
    imageView.style.display = 'flex';
    modeGroup.style.display = 'none';
    runGroup.style.display = 'none';
    previewImg.src = file.dataUrl || '';
    previewImg.onload = () => {
      imageMeta.textContent = `${file.name} · ${previewImg.naturalWidth} × ${previewImg.naturalHeight} · ${formatSize(file.size)}`;
    };
    reloadBtn.disabled = !file.path;
    revealBtn.disabled = !file.path;
    findBtn.disabled = true;
    saveBtn.disabled = true;
    bindBtn.style.display = 'none';
    const renderMs = Math.max(0, Math.round(performance.now() - tRender0));
    lastPerf = formatPerf(readMs, renderMs);
    tab.file = currentFile;
    tab.lastPerf = lastPerf;
    tab.dirty = false;
    setDirty(false);
    renderTabBar();
    highlightActiveInTree();
    return;
  }

  imageView.style.display = 'none';
  workspace.style.display = 'flex';
  editor.value = file.content || '';
  editor.scrollTop = 0;
  editor.scrollLeft = 0;
  savedSnapshot = editor.value;
  cachedLines = editor.value.split('\n');
  renderedStart = -1;
  renderedEnd = -1;
  reloadBtn.disabled = !file.path;
  revealBtn.disabled = !file.path;
  findBtn.disabled = false;

  const canPreview = ['markdown', 'html', 'svg', 'csv'].includes(kind);
  modeGroup.style.display = canPreview ? 'flex' : 'none';
  if (kind === 'csv') {
    modePreviewBtn.textContent = '表格';
    modeSplitBtn.textContent = '分屏';
    setViewMode('preview');
  } else if (kind === 'markdown' || kind === 'html' || kind === 'svg') {
    modePreviewBtn.textContent = '预览';
    modeSplitBtn.textContent = '分屏';
    setViewMode('split');
  } else {
    setViewMode('code');
  }

  syncRuntimesUi(getExt(file.name));
  renderViewport(true);
  const renderMs = Math.max(0, Math.round(performance.now() - tRender0));
  lastPerf = formatPerf(readMs, renderMs);
  tab.file = currentFile;
  tab.content = editor.value;
  tab.savedSnapshot = savedSnapshot;
  tab.dirty = false;
  tab.viewMode = viewMode;
  tab.lastPerf = lastPerf;
  setDirty(false);
  renderTabBar();
  highlightActiveInTree();
  updateCursorStatus();
}

async function openFile(rawPath: string, forceReload = false) {
  const target = rawPath.trim();
  if (!target) return;
  const key = target.toLowerCase();
  const existing = tabs.find((t) => t.id === key);
  if (existing && !forceReload) {
    switchToTab(existing.id);
    return;
  }
  saveActiveTabState();
  if (firstBootMs === null) firstBootMs = Math.max(0, Math.round(performance.now() - BOOT_T0));
  showLoading(`正在读取 ${target.split(/[\\/]/).pop() || target}…`);
  const tRead0 = performance.now();
  try {
    const res = await app.callServerTool({ name: 'app_read_file', arguments: { path: target } });
    const data = res.structuredContent as FilePayload;
    if (!data || !data.ok) {
      loadingView.style.display = 'none';
      showToast(data?.error || '打开失败', 'err');
      updateCursorStatus();
      return;
    }
    const readMs = Math.max(0, Math.round(performance.now() - tRead0));
    applyFile(data, readMs);
    showToast(`已打开 ${data.name}`, 'ok');
  } catch (err: any) {
    loadingView.style.display = 'none';
    showToast(`打开异常：${err?.message || err}`, 'err');
    updateCursorStatus();
  }
}

async function saveFile(force = false) {
  if (!currentFile || currentFile.kind === 'image' || saving) return;
  if (!currentFile.path) {
    bindBar.classList.add('open');
    bindPathInput.value = '';
    bindPathInput.placeholder = `输入要保存的绝对路径（如 D:\\code\\${currentFile.name}）`;
    bindPathInput.focus();
    showToast('请先输入本地路径以绑定/另存为', 'warn');
    return;
  }
  saving = true;
  saveBtn.disabled = true;
  try {
    const res = await app.callServerTool({
      name: 'app_save_file',
      arguments: {
        path: currentFile.path,
        content: editor.value,
        expectedMtimeMs: currentFile.mtimeMs,
        force,
        eol: currentFile.eol || 'LF',
        hasBom: Boolean(currentFile.hasBom),
      },
    });
    const data = res.structuredContent as { ok: boolean; conflict?: boolean; error?: string; size?: number; mtimeMs?: number };
    if (!data || !data.ok) {
      if (data?.conflict) {
        showToast(data.error || '检测到外部修改冲突', 'warn', true, [
          { label: '重新加载', onClick: () => currentFile && openFile(currentFile.path) },
          { label: '强制覆盖', onClick: () => saveFile(true) },
        ]);
      } else {
        showToast(data?.error || '保存失败', 'err');
      }
      return;
    }
    currentFile.mtimeMs = data.mtimeMs ?? currentFile.mtimeMs;
    currentFile.size = data.size ?? currentFile.size;
    savedSnapshot = editor.value;
    setDirty(false);
    showToast(`已保存（${new Date().toLocaleTimeString()}）`, 'ok');
  } catch (err: any) {
    showToast(`保存异常：${err?.message || err}`, 'err');
  } finally {
    saving = false;
    saveBtn.disabled = !currentFile || !dirty;
  }
}

async function computeSha256Hex(text: string): Promise<string> {
  const bytes = new TextEncoder().encode(text.replace(/\r\n/g, '\n'));
  const hashBuf = await crypto.subtle.digest('SHA-256', bytes);
  return Array.from(new Uint8Array(hashBuf))
    .map((b) => b.toString(16).padStart(2, '0'))
    .join('');
}

function bindMeta(meta: { path: string; name: string; sizeBytes?: number; size?: number; mtimeMs: number; eol?: 'LF' | 'CRLF'; hasBom?: boolean; encoding?: string }, expectedSnapshot: string) {
  if (!currentFile) return;
  const userEdited = editor.value !== expectedSnapshot;
  const oldId = activeTabId;
  currentFile.path = meta.path;
  currentFile.name = meta.name;
  currentFile.size = meta.sizeBytes ?? meta.size ?? currentFile.size;
  currentFile.mtimeMs = meta.mtimeMs;
  currentFile.eol = meta.eol || currentFile.eol;
  currentFile.hasBom = Boolean(meta.hasBom);
  currentFile.encoding = meta.encoding || currentFile.encoding;
  pathInput.value = meta.path;
  bindBar.classList.remove('open');
  reloadBtn.disabled = false;
  revealBtn.disabled = false;
  savedSnapshot = expectedSnapshot;
  const newId = meta.path.toLowerCase();
  if (oldId && oldId !== newId) {
    const dupIdx = tabs.findIndex((t) => t.id === newId);
    if (dupIdx >= 0) tabs.splice(dupIdx, 1);
    const cur = tabs.find((t) => t.id === oldId);
    if (cur) {
      cur.id = newId;
      cur.file = currentFile;
    }
    activeTabId = newId;
  }
  setDirty(userEdited);
  renderTabBar();
  highlightActiveInTree();
  updateCursorStatus();
}

async function openOpaqueFile(file: { name: string; resourceUri: string }) {
  const uri = String(file.resourceUri || '').trim();
  if (!uri) return;
  if (uri === lastOpaqueUri && currentFile) return;
  lastOpaqueUri = uri;
  const token = ++activeOpaqueToken;
  if (/^file:\/\//i.test(uri) || /^[a-zA-Z]:[\\/]/.test(uri)) {
    await openFile(uri);
    return;
  }
  const ext = getExt(file.name);
  if (firstBootMs === null) firstBootMs = Math.max(0, Math.round(performance.now() - BOOT_T0));
  showLoading(`正在读取 ${file.name || '文件'}…`);
  const tRead0 = performance.now();
  try {
    const readRes = await app.readServerResource({ uri });
    const first = readRes?.contents?.[0] as { blob?: string; text?: string; mimeType?: string } | undefined;
    if (!first || (!first.blob && typeof first.text !== 'string')) {
      throw new Error('宿主返回的文件内容为空');
    }
    if (token !== activeOpaqueToken) return;
    if (IMAGE_EXTS.has(ext)) {
      const mime = first.mimeType || IMAGE_MIME_MAP[ext] || 'image/png';
      const b64 = first.blob || btoa(unescape(encodeURIComponent(first.text || '')));
      const dataUrl = `data:${mime};base64,${b64}`;
      const size = Math.floor((b64.length * 3) / 4);
      const readMs = Math.max(0, Math.round(performance.now() - tRead0));
      applyFile({ path: '', name: file.name, kind: 'image', ext, content: null, size, mtimeMs: 0, eol: 'LF', hasBom: false, encoding: '', dataUrl }, readMs);
      return;
    }
    let text = '';
    if (typeof first.text === 'string') {
      text = first.text;
    } else if (first.blob) {
      const bytes = base64ToBytes(first.blob);
      try {
        text = new TextDecoder('utf-8', { fatal: true }).decode(bytes);
      } catch {
        text = new TextDecoder('gbk').decode(bytes);
      }
    }
    if (token !== activeOpaqueToken) return;
    const normalized = text.replace(/\r\n/g, '\n');
    const size = new Blob([text]).size;
    const readMs = Math.max(0, Math.round(performance.now() - tRead0));
    applyFile({
      path: '',
      name: file.name || 'untitled.txt',
      ext,
      content: normalized,
      size,
      mtimeMs: 0,
      eol: text.includes('\r\n') ? 'CRLF' : 'LF',
      hasBom: text.charCodeAt(0) === 0xfeff,
      encoding: 'UTF-8',
    }, readMs);
    pathInput.placeholder = `正在匹配本地路径（${file.name}）…`;
    const sha256 = await computeSha256Hex(normalized);
    if (token !== activeOpaqueToken || !currentFile || currentFile.path) return;
    const res = await app.callServerTool({
      name: 'app_locate_and_match',
      arguments: { fileName: file.name, resourceUri: uri, sha256, sizeBytes: size },
    });
    if (token !== activeOpaqueToken || !currentFile || currentFile.path) return;
    const loc = res.structuredContent as { exactMatches?: any[]; cacheHit?: boolean; elapsedMs?: number };
    const exact = loc?.exactMatches || [];
    if (exact.length === 1) {
      bindMeta(exact[0], normalized);
      showToast(`已自动绑定本地文件（${loc?.cacheHit ? '缓存秒中' : `${loc?.elapsedMs ?? 0}ms`}），可直接 Ctrl+S 保存`, 'ok');
    } else if (exact.length > 1) {
      showToast(`发现 ${exact.length} 个相同内容文件，请选择绑定：`, 'warn', true,
        exact.slice(0, 3).map((m) => {
          const parts = String(m.path).split(/[\\/]/);
          return {
            label: parts.slice(-2).join('\\'),
            onClick: () => {
              bindMeta(m, normalized);
              showToast(`已绑定：${m.path}`, 'ok');
            },
          };
        }),
      );
    } else {
      showToast(`未自动匹配到本地路径，点「绑定/另存为」即可开启 Ctrl+S 保存`, 'warn', true, [
        {
          label: '绑定/另存为',
          onClick: () => {
            bindBar.classList.add('open');
            bindPathInput.focus();
          },
        },
      ]);
    }
  } catch (err: any) {
    loadingView.style.display = 'none';
    showToast(`打开失败：${err?.message || err}`, 'err', true);
    updateCursorStatus();
  }
}

// ==========================================
// 本机代码运行
// ==========================================
async function runCurrentCode() {
  if (!currentFile || currentFile.kind === 'image' || activeRunId) return;
  const runId = `r_${Date.now()}`;
  activeRunId = runId;
  runBtn.style.display = 'none';
  stopBtn.style.display = 'inline-flex';
  consolePane.classList.add('open');
  consoleMeta.textContent = `正在运行（${runtimeSelect.options[runtimeSelect.selectedIndex]?.text || '自动'}）…`;
  consoleOut.textContent = '';
  consoleImages.innerHTML = '';

  try {
    const res = await app.callServerTool({
      name: 'app_run_code',
      arguments: {
        runId,
        filePath: currentFile.path || undefined,
        content: editor.value,
        ext: getExt(currentFile.name),
        runtimeId: runtimeSelect.value || undefined,
        stdin: stdinInput.value || '',
        timeoutMs: 15000,
      },
    });
    const out = res.structuredContent as RunResult;
    const statusLabel = out.timedOut
      ? '超时已终止'
      : out.stopped
        ? '已手动停止'
        : out.ok
          ? `完成 (exit 0)`
          : `退出码 ${out.exitCode}${out.stage === 'compile' ? ' [编译失败]' : ''}`;
    const timeInfo = out.compileMs !== undefined ? `编译 ${out.compileMs}ms · 总耗时 ${out.elapsedMs}ms` : `${out.elapsedMs}ms`;
    const imgCount = Array.isArray(out.images) ? out.images.length : 0;
    consoleMeta.textContent = `${out.runtime || ''} · ${statusLabel} · ${timeInfo}${imgCount ? ` · 图 ${imgCount} 张` : ''}`;
    let text = '';
    if (out.stdout) text += out.stdout;
    if (out.stderr) text += (text ? '\n' : '') + `[stderr]\n${out.stderr}`;
    if (out.error && !out.stderr) text += `[error] ${out.error}`;
    if (out.truncated) text += '\n...(输出超过 200 KB 已截断)';
    consoleOut.textContent = text || (imgCount ? '' : '(无输出)');
    consoleOut.classList.toggle('has-err', !out.ok);
    consoleImages.innerHTML = '';
    if (imgCount && out.images) {
      for (const im of out.images) {
        const el = document.createElement('img');
        el.src = im.dataUrl;
        el.alt = im.name;
        el.title = `${im.name}（点击查看原图）`;
        el.onclick = () => {
          const w = window.open('', '_blank');
          if (w) w.document.write(`<img src="${im.dataUrl}" style="max-width:100%;" />`);
        };
        consoleImages.appendChild(el);
      }
    }
  } catch (err: any) {
    consoleMeta.textContent = '运行异常';
    consoleOut.textContent = String(err?.message || err);
    consoleOut.classList.add('has-err');
  } finally {
    activeRunId = null;
    runBtn.style.display = 'inline-flex';
    stopBtn.style.display = 'none';
  }
}

async function stopCurrentRun() {
  if (!activeRunId) return;
  await app.callServerTool({ name: 'app_stop_run', arguments: { runId: activeRunId } });
}

async function runShellCommand() {
  const command = shellInput.value.trim();
  if (!command || activeShellId) return;
  if (shellHistory[0] !== command) {
    shellHistory.unshift(command);
    if (shellHistory.length > 20) shellHistory.pop();
  }
  shellHistIdx = -1;
  const runId = `sh_${Date.now()}`;
  activeShellId = runId;
  shellRunBtn.style.display = 'none';
  shellStopBtn.style.display = 'inline-flex';
  consolePane.classList.add('open');
  consoleImages.innerHTML = '';
  consoleMeta.textContent = `执行命令：${command}`;
  consoleOut.textContent = '';

  try {
    const res = await app.callServerTool({
      name: 'app_run_shell',
      arguments: {
        runId,
        command,
        cwd: currentFile?.path || undefined,
        timeoutMs: 15000,
      },
    });
    const out = res.structuredContent as RunResult & { cwd?: string };
    const statusLabel = out.timedOut ? '超时已终止' : out.stopped ? '已停止' : `exit ${out.exitCode}`;
    consoleMeta.textContent = `PS ${out.cwd ? `[${out.cwd}]` : ''} · ${statusLabel} · ${out.elapsedMs}ms`;
    let text = '';
    if (out.stdout) text += out.stdout;
    if (out.stderr) text += (text ? '\n' : '') + `[stderr]\n${out.stderr}`;
    consoleOut.textContent = text || '(无输出)';
    consoleOut.classList.toggle('has-err', !out.ok);
  } catch (err: any) {
    consoleMeta.textContent = '命令执行异常';
    consoleOut.textContent = String(err?.message || err);
    consoleOut.classList.add('has-err');
  } finally {
    activeShellId = null;
    shellRunBtn.style.display = 'inline-flex';
    shellStopBtn.style.display = 'none';
  }
}

async function stopShellCommand() {
  if (!activeShellId) return;
  await app.callServerTool({ name: 'app_stop_run', arguments: { runId: activeShellId } });
}

// ==========================================
// 查找与替换
// ==========================================
function runFind(dir: 1 | -1) {
  const q = findInput.value;
  if (!q || !currentFile) { findCount.textContent = ''; return; }
  const text = editor.value.toLowerCase();
  const needle = q.toLowerCase();
  const matches = text.split(needle).length - 1;
  findCount.textContent = matches ? `${matches} 处` : '无匹配';
  if (!matches) return;
  let idx = -1;
  if (dir === 1) {
    idx = text.indexOf(needle, Math.max(0, lastFindPos + 1));
    if (idx === -1) idx = text.indexOf(needle, 0);
  } else {
    const before = lastFindPos > 0 ? text.lastIndexOf(needle, lastFindPos - 1) : -1;
    idx = before !== -1 ? before : text.lastIndexOf(needle);
  }
  if (idx >= 0) {
    lastFindPos = idx;
    editor.focus();
    editor.setSelectionRange(idx, idx + q.length);
    updateCursorStatus();
  }
}

// 事件绑定
treeBtn.onclick = () => toggleTree();
treeUpBtn.onclick = () => { if (currentTreeParent) loadTree(currentTreeParent); };
treeRefreshBtn.onclick = () => loadTree(currentTreeDir || undefined);
tabAddBtn.onclick = async () => {
  const res = await app.callServerTool({ name: 'app_list_recent', arguments: {} });
  showHome((res.structuredContent as { recent?: RecentItem[] })?.recent || []);
};

function closeMoreMenu() {
  moreMenu.classList.remove('open');
}
moreBtn.onclick = (e) => {
  e.stopPropagation();
  moreMenu.classList.toggle('open');
};
document.addEventListener('click', (e) => {
  if (!moreMenu.classList.contains('open')) return;
  const t = e.target as Node | null;
  if (t && (moreMenu.contains(t) || moreBtn.contains(t))) return;
  closeMoreMenu();
});
moreMenu.addEventListener('click', (e) => {
  const item = (e.target as HTMLElement | null)?.closest('.fs-menu-item');
  if (item) closeMoreMenu();
});

pathInput.addEventListener('keydown', (e) => { if (e.key === 'Enter') openFile(pathInput.value); });
bindBtn.onclick = () => {
  if (currentFile?.path && !bindPathInput.value.trim()) {
    bindPathInput.value = currentFile.path;
  }
  bindBar.classList.toggle('open');
  if (bindBar.classList.contains('open')) {
    bindPathInput.focus();
    bindPathInput.select();
  }
};
bindCancelBtn.onclick = () => bindBar.classList.remove('open');
bindConfirmBtn.onclick = async () => {
  const p = bindPathInput.value.trim();
  if (!p || !currentFile) return;
  const oldId = activeTabId;
  currentFile.path = p;
  currentFile.mtimeMs = 0; // 允许首次绑定另存为
  pathInput.value = p;
  const newId = p.toLowerCase();
  if (oldId && oldId !== newId) {
    const dupIdx = tabs.findIndex((t) => t.id === newId);
    if (dupIdx >= 0) tabs.splice(dupIdx, 1);
    const cur = tabs.find((t) => t.id === oldId);
    if (cur) cur.id = newId;
    activeTabId = newId;
  }
  bindBar.classList.remove('open');
  reloadBtn.disabled = false;
  revealBtn.disabled = false;
  renderTabBar();
  await saveFile(true);
};
saveBtn.onclick = () => saveFile(false);
reloadBtn.onclick = () => { if (currentFile?.path) openFile(currentFile.path, true); };
copyPathBtn.onclick = async () => {
  if (!currentFile?.path) return;
  try {
    await navigator.clipboard.writeText(currentFile.path);
    showToast(`已复制路径：${currentFile.path}`, 'ok');
  } catch {
    showToast('剪贴板受限，无法复制路径', 'warn');
  }
};
copyContentBtn.onclick = async () => {
  if (!currentFile || currentFile.kind === 'image') return;
  const txt = editor.value || '';
  try {
    await navigator.clipboard.writeText(txt);
    showToast(`已复制全文（${txt.length} 字）`, 'ok');
  } catch {
    showToast('剪贴板受限，请手动全选复制', 'warn');
  }
};
openExtBtn.onclick = async () => {
  if (!currentFile?.path) return;
  const res = await app.callServerTool({ name: 'app_open_external', arguments: { path: currentFile.path, reveal: false } });
  const sc = res.structuredContent as { ok?: boolean; error?: string } | undefined;
  if (sc?.ok) showToast('已调用系统默认应用打开', 'ok');
  else showToast(sc?.error || '打开失败', 'err');
};
revealBtn.onclick = async () => {
  if (!currentFile?.path) return;
  await app.callServerTool({ name: 'app_open_external', arguments: { path: currentFile.path, reveal: true } });
};
function applyZoom(nextPct: number, notify = false) {
  zoomPct = Math.max(50, Math.min(200, Math.round(nextPct / 10) * 10));
  const fs = Math.max(9, Math.round((13 * zoomPct) / 100));
  const lh = getLineHeight();
  document.documentElement.style.setProperty('--fs-font-size', `${fs}px`);
  document.documentElement.style.setProperty('--fs-line-height', `${lh}px`);
  (previewPane.style as any).zoom = String(zoomPct / 100);
  previewImg.style.transform = zoomPct === 100 ? '' : `scale(${zoomPct / 100})`;
  previewImg.style.transformOrigin = 'center top';
  zoomResetBtn.textContent = `${zoomPct}%`;
  renderViewport(true);
  if (notify) showToast(`缩放 ${zoomPct}%`, 'ok');
}
zoomOutBtn.onclick = () => applyZoom(zoomPct - 10);
zoomResetBtn.onclick = () => applyZoom(100);
zoomInBtn.onclick = () => applyZoom(zoomPct + 10);
homeBtn.onclick = async () => {
  const res = await app.callServerTool({ name: 'app_list_recent', arguments: {} });
  showHome((res.structuredContent as { recent?: RecentItem[] })?.recent || []);
};

modeCodeBtn.onclick = () => setViewMode('code');
modeSplitBtn.onclick = () => setViewMode('split');
modePreviewBtn.onclick = () => setViewMode('preview');

runBtn.onclick = () => runCurrentCode();
stopBtn.onclick = () => stopCurrentRun();
shellRunBtn.onclick = () => runShellCommand();
shellStopBtn.onclick = () => stopShellCommand();
shellInput.addEventListener('keydown', (e) => {
  if (e.key === 'Enter') { e.preventDefault(); runShellCommand(); }
  else if (e.key === 'ArrowUp') {
    e.preventDefault();
    if (shellHistIdx + 1 < shellHistory.length) {
      shellHistIdx++;
      shellInput.value = shellHistory[shellHistIdx];
    }
  } else if (e.key === 'ArrowDown') {
    e.preventDefault();
    if (shellHistIdx > 0) {
      shellHistIdx--;
      shellInput.value = shellHistory[shellHistIdx];
    } else {
      shellHistIdx = -1;
      shellInput.value = '';
    }
  }
});
consoleToggleBtn.onclick = () => consolePane.classList.toggle('open');
consoleClearBtn.onclick = () => { consoleOut.textContent = ''; consoleImages.innerHTML = ''; consoleLogs = []; consoleMeta.textContent = '已清空'; };
consoleCloseBtn.onclick = () => consolePane.classList.remove('open');

findBtn.onclick = () => {
  findBar.classList.toggle('open');
  if (findBar.classList.contains('open')) findInput.focus();
};
findCloseBtn.onclick = () => findBar.classList.remove('open');
findNextBtn.onclick = () => runFind(1);
findPrevBtn.onclick = () => runFind(-1);
findInput.addEventListener('input', () => { lastFindPos = -1; runFind(1); });
findInput.addEventListener('keydown', (e) => {
  if (e.key === 'Enter') { e.preventDefault(); runFind(e.shiftKey ? -1 : 1); }
  if (e.key === 'Escape') findBar.classList.remove('open');
});
replaceBtn.onclick = () => {
  const q = findInput.value;
  if (!q || !currentFile) return;
  const s = editor.selectionStart;
  const e = editor.selectionEnd;
  if (editor.value.slice(s, e).toLowerCase() === q.toLowerCase()) {
    editor.setRangeText(replaceInput.value, s, e, 'end');
    updateGutter();
    setDirty(editor.value !== savedSnapshot);
    schedulePreviewUpdate();
  }
  runFind(1);
};
replaceAllBtn.onclick = () => {
  const q = findInput.value;
  if (!q || !currentFile) return;
  const escaped = q.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  const next = editor.value.replace(new RegExp(escaped, 'gi'), replaceInput.value);
  if (next !== editor.value) {
    editor.value = next;
    updateGutter();
    setDirty(editor.value !== savedSnapshot);
    schedulePreviewUpdate();
    showToast('已完成全部替换', 'ok');
  }
};

// CSV 添加行
csvToolbar.onclick = () => {
  if (!currentFile || getKind(currentFile.name, currentFile.kind) !== 'csv') return;
  const sep = getExt(currentFile.name) === '.tsv' ? '\t' : ',';
  const colCount = Math.max(1, ...(csvRows.map((r) => r.length)));
  csvRows.push(new Array(colCount).fill(''));
  editor.value = serializeCsv(csvRows, sep);
  updateGutter();
  setDirty(editor.value !== savedSnapshot);
  renderCsvEditor();
};

editor.addEventListener('input', () => {
  updateGutter();
  setDirty(editor.value !== savedSnapshot);
  schedulePreviewUpdate();
});
editor.addEventListener('scroll', () => {
  if (scrollRaf !== null) return;
  scrollRaf = window.requestAnimationFrame(() => {
    scrollRaf = null;
    renderViewport(false);
  });
});
editor.addEventListener('click', updateCursorStatus);
editor.addEventListener('keyup', updateCursorStatus);
editor.addEventListener('keydown', (e) => {
  if (e.key === 'Tab') {
    e.preventDefault();
    const s = editor.selectionStart;
    const end = editor.selectionEnd;
    editor.setRangeText('  ', s, end, 'end');
    updateGutter();
    setDirty(editor.value !== savedSnapshot);
    schedulePreviewUpdate();
  }
});

// 分屏拖拽调整宽度
let dragging = false;
splitter.addEventListener('mousedown', () => { dragging = true; document.body.style.userSelect = 'none'; });
window.addEventListener('mouseup', () => { dragging = false; document.body.style.userSelect = ''; });
window.addEventListener('mousemove', (e) => {
  if (!dragging) return;
  const rect = workspace.getBoundingClientRect();
  const pct = Math.max(20, Math.min(80, ((e.clientX - rect.left) / rect.width) * 100));
  editorPane.style.flex = `0 0 ${pct}%`;
  previewPane.style.flex = `1 1 ${100 - pct}%`;
});

window.addEventListener('keydown', (e) => {
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
    e.preventDefault();
    saveFile(false);
  } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'b') {
    e.preventDefault();
    toggleTree();
  } else if (((e.ctrlKey || e.metaKey) || e.altKey) && e.key.toLowerCase() === 'w' && activeTabId) {
    e.preventDefault();
    closeTab(activeTabId);
  } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f' && currentFile && currentFile.kind !== 'image') {
    e.preventDefault();
    findBar.classList.add('open');
    findInput.focus();
    findInput.select();
  } else if (e.key === 'Escape' && moreMenu.classList.contains('open')) {
    closeMoreMenu();
  } else if ((e.ctrlKey || e.metaKey) && e.shiftKey && e.key.toLowerCase() === 's' && currentFile && currentFile.kind !== 'image') {
    e.preventDefault();
    if (currentFile.path) bindPathInput.value = currentFile.path;
    bindBar.classList.add('open');
    bindPathInput.focus();
    bindPathInput.select();
  } else if ((e.ctrlKey || e.metaKey) && (e.key === '=' || e.key === '+')) {
    e.preventDefault();
    applyZoom(zoomPct + 10, true);
  } else if ((e.ctrlKey || e.metaKey) && e.key === '-') {
    e.preventDefault();
    applyZoom(zoomPct - 10, true);
  } else if ((e.ctrlKey || e.metaKey) && e.key === '0') {
    e.preventDefault();
    applyZoom(100, true);
  } else if ((e.ctrlKey || e.metaKey) && e.key === 'Enter' && runGroup.style.display !== 'none') {
    e.preventDefault();
    runCurrentCode();
  }
});

// MCP 生命周期（ontoolinput 提前开读，省去一轮往返等待）
app.ontoolinput = async ({ arguments: args }) => {
  const f = (args as { file?: { name?: string; resourceUri?: string } } | undefined)?.file;
  if (f?.resourceUri) {
    await openOpaqueFile({ name: String(f.name || 'untitled.txt'), resourceUri: String(f.resourceUri) });
  }
};

app.ontoolresult = async (result) => {
  const sc = result?.structuredContent as {
    mode?: string;
    file?: FilePayload & { resourceUri?: string };
    recent?: RecentItem[];
    runtimes?: RuntimeInfo[];
    error?: string;
  } | undefined;
  if (!sc) return;
  if (Array.isArray(sc.runtimes)) {
    runtimes = sc.runtimes;
    if (currentFile && currentFile.kind !== 'image') {
      syncRuntimesUi(getExt(currentFile.name));
    }
  }
  if (sc.error) showToast(sc.error, 'err');
  if (sc.mode === 'file_viewer' && sc.file?.resourceUri) {
    await openOpaqueFile({ name: sc.file.name, resourceUri: sc.file.resourceUri });
    return;
  }
  if (sc.mode === 'file' && sc.file) {
    if (sc.file.deferred) {
      await openFile(sc.file.path);
    } else {
      applyFile(sc.file);
    }
  } else {
    showHome(sc.recent || []);
  }
};

app.onhostcontextchanged = (ctx) => {
  if (ctx.theme) applyDocumentTheme(ctx.theme);
  if (ctx.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
};

async function boot() {
  await app.connect();
  const ctx = app.getHostContext();
  if (ctx?.theme) applyDocumentTheme(ctx.theme);
  if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
}

boot().catch((err) => showToast(`连接宿主失败：${err?.message || err}`, 'err', true));
