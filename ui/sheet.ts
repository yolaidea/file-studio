import {
  App,
  applyDocumentTheme,
  applyHostStyleVariables,
} from './mcp-lite';
import * as XLSX from 'xlsx';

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

type SheetData = {
  ok?: boolean;
  path: string;
  name: string;
  ext?: string;
  size: number;
  mtimeMs: number;
  sheetNames: string[];
  sheets: Record<string, string[][]>;
  truncated?: Record<string, { totalRows: number; shownRows: number }>;
  error?: string;
};

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

const pathInput = $<HTMLInputElement>('pathInput');
const dirtyDot = $('dirtyDot');
const saveBtn = $<HTMLButtonElement>('saveBtn');
const reloadBtn = $<HTMLButtonElement>('reloadBtn');
const addRowBtn = $<HTMLButtonElement>('addRowBtn');
const moreBtn = $<HTMLButtonElement>('moreBtn');
const moreMenu = $('moreMenu');
const revealBtn = $<HTMLButtonElement>('revealBtn');
const copyPathBtn = $<HTMLButtonElement>('copyPathBtn');
const copyMdBtn = $<HTMLButtonElement>('copyMdBtn');
const zoomOutBtn = $<HTMLButtonElement>('zoomOutBtn');
const zoomResetBtn = $<HTMLButtonElement>('zoomResetBtn');
const zoomInBtn = $<HTMLButtonElement>('zoomInBtn');
const externalBtn = $<HTMLButtonElement>('externalBtn');
const searchInput = $<HTMLInputElement>('searchInput');
const sheetTabs = $('sheetTabs');
const tableWrap = $('tableWrap');
const toast = $('toast');
const toastText = $('toastText');
const statusLeft = $('statusLeft');
const statusRight = $('statusRight');

const app = new App({ name: 'File Studio Sheet', version: '1.0.0' }, {});
let current: SheetData | null = null;
let activeSheet = '';
let dirty = false;
let saving = false;
let toastTimer: number | null = null;
let lastOpaqueUri = '';
let sheetColCount = 1;
let sheetZoom = 100;
let sheetTbody: HTMLTableSectionElement | null = null;
let renderedStart = -1;
let renderedEnd = -1;
let renderedQuery = '';
let scrollRaf: number | null = null;
let searchTimer: number | null = null;
let lastPerf = '';
let rowH = 28;
const OVERSCAN = 12;

function base64ToBytes(b64: string): Uint8Array {
  const bin = atob(b64);
  const bytes = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
  return bytes;
}

function showToast(msg: string, kind: 'ok' | 'err' | 'warn' = 'ok') {
  if (toastTimer) window.clearTimeout(toastTimer);
  toast.className = `sh-toast show ${kind}`;
  toastText.textContent = msg;
  toastTimer = window.setTimeout(() => { toast.className = 'sh-toast'; }, 3000);
}

function setDirty(v: boolean) {
  dirty = v;
  dirtyDot.classList.toggle('show', v);
  saveBtn.disabled = !current || !current.path || !v || saving;
  updateStatus();
}

function updateStatus() {
  if (!current) {
    statusLeft.textContent = '就绪 · 输入 .xlsx/.xls 路径打开并直接编辑单元格';
    statusRight.textContent = '';
    return;
  }
  const rows = current.sheets[activeSheet] || [];
  const trunc = current.truncated?.[activeSheet];
  const truncInfo = trunc ? `（已显示前 ${trunc.shownRows}/${trunc.totalRows} 行）` : '';
  statusLeft.textContent = `${current.name}${dirty ? ' • 未保存' : ''}${current.path ? '' : ' [未绑定路径]'} · ${activeSheet} · ${rows.length} 行 ${truncInfo}`;
  statusRight.textContent = `${(current.size / 1024).toFixed(1)} KB${lastPerf ? ` · ${lastPerf}` : ''}`;
}

function renderTabs() {
  sheetTabs.innerHTML = '';
  if (!current) return;
  for (const name of current.sheetNames) {
    const b = document.createElement('button');
    b.className = `sh-tab${name === activeSheet ? ' active' : ''}`;
    b.textContent = name;
    b.onclick = () => {
      activeSheet = name;
      renderTabs();
      renderTable();
      updateStatus();
    };
    sheetTabs.appendChild(b);
  }
}

function colName(c: number): string {
  let s = '';
  let n = c + 1;
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function renderVisibleRows(force = false) {
  if (!current || !sheetTbody) return;
  const rows = current.sheets[activeSheet] || [['']];
  const total = rows.length;
  const query = searchInput.value.trim().toLowerCase();
  const scrollTop = tableWrap.scrollTop;
  const viewH = tableWrap.clientHeight || 560;
  const visStart = Math.max(0, Math.floor(scrollTop / rowH));
  const visEnd = Math.min(total, Math.ceil((scrollTop + viewH) / rowH));

  if (
    !force &&
    renderedStart >= 0 &&
    renderedQuery === query &&
    visStart >= renderedStart + (renderedStart === 0 ? 0 : 4) &&
    visEnd <= renderedEnd - (renderedEnd >= total ? 0 : 4)
  ) {
    return;
  }

  const start = Math.max(0, visStart - OVERSCAN);
  const end = Math.min(total, visEnd + OVERSCAN);
  renderedStart = start;
  renderedEnd = end;
  renderedQuery = query;

  const frag = document.createDocumentFragment();
  if (start > 0) {
    const sp = document.createElement('tr');
    sp.className = 'sh-spacer';
    const td = document.createElement('td');
    td.colSpan = sheetColCount + 1;
    td.style.height = `${start * rowH}px`;
    sp.appendChild(td);
    frag.appendChild(sp);
  }
  for (let rIdx = start; rIdx < end; rIdx++) {
    const row = rows[rIdx] || [];
    const tr = document.createElement('tr');
    tr.dataset.r = String(rIdx);
    const rth = document.createElement('th');
    rth.textContent = String(rIdx + 1);
    tr.appendChild(rth);
    for (let c = 0; c < sheetColCount; c++) {
      const td = document.createElement('td');
      const val = String(row[c] ?? '');
      td.contentEditable = 'true';
      td.dataset.c = String(c);
      td.textContent = val;
      if (query && val.toLowerCase().includes(query)) td.classList.add('hit');
      tr.appendChild(td);
    }
    frag.appendChild(tr);
  }
  if (end < total) {
    const sp = document.createElement('tr');
    sp.className = 'sh-spacer';
    const td = document.createElement('td');
    td.colSpan = sheetColCount + 1;
    td.style.height = `${(total - end) * rowH}px`;
    sp.appendChild(td);
    frag.appendChild(sp);
  }
  sheetTbody.innerHTML = '';
  sheetTbody.appendChild(frag);
}

function renderTable() {
  tableWrap.innerHTML = '';
  sheetTbody = null;
  if (!current) return;
  const rows = current.sheets[activeSheet] || [['']];
  sheetColCount = Math.max(1, ...rows.map((r) => r.length));

  const table = document.createElement('table');
  table.className = 'sh-table';
  const thead = document.createElement('thead');
  const htr = document.createElement('tr');
  const corner = document.createElement('th');
  corner.textContent = '#';
  htr.appendChild(corner);
  for (let c = 0; c < sheetColCount; c++) {
    const th = document.createElement('th');
    th.textContent = colName(c);
    htr.appendChild(th);
  }
  thead.appendChild(htr);
  table.appendChild(thead);

  sheetTbody = document.createElement('tbody');
  table.appendChild(sheetTbody);
  tableWrap.appendChild(table);
  tableWrap.scrollTop = 0;
  renderedStart = -1;
  renderedEnd = -1;
  renderVisibleRows(true);
}

function applySheet(data: SheetData, readMs?: number) {
  const tRender0 = performance.now();
  current = data;
  pathInput.value = data.path || '';
  activeSheet = data.sheetNames[0] || '';
  reloadBtn.disabled = !data.path;
  revealBtn.disabled = !data.path;
  copyPathBtn.disabled = !data.path;
  copyMdBtn.disabled = false;
  externalBtn.disabled = !data.path;
  addRowBtn.disabled = false;
  renderTabs();
  renderTable();
  const renderMs = Math.max(0, Math.round(performance.now() - tRender0));
  lastPerf = formatPerf(readMs, renderMs);
  setDirty(false);
}

async function openSheet(rawPath: string) {
  const p = rawPath.trim();
  if (!p) return;
  if (dirty && !window.confirm('当前表格有未保存修改，确定放弃并打开新文件吗？')) return;
  if (firstBootMs === null) firstBootMs = Math.max(0, Math.round(performance.now() - BOOT_T0));
  statusLeft.textContent = '正在读取表格…';
  if (firstBootMs === null) firstBootMs = Math.max(0, Math.round(performance.now() - BOOT_T0));
  tableWrap.innerHTML = '<div class="sh-loading">正在读取并解析表格…</div>';
  const t0 = performance.now();
  const res = await app.callServerTool({ name: 'app_read_sheet', arguments: { path: p } });
  const data = res.structuredContent as SheetData;
  if (!data || !data.ok) {
    tableWrap.innerHTML = '';
    showToast(data?.error || '打开表格失败', 'err');
    updateStatus();
    return;
  }
  const readMs = Math.max(0, Math.round(performance.now() - t0));
  applySheet(data, readMs);
  showToast(`已打开 ${data.name}`, 'ok');
}

async function saveSheet(force = false) {
  if (!current || saving) return;
  if (!current.path) {
    showToast('请先在顶部输入绝对路径后回车绑定再保存', 'warn');
    return;
  }
  saving = true;
  saveBtn.disabled = true;
  try {
    const res = await app.callServerTool({
      name: 'app_save_sheet',
      arguments: {
        path: current.path,
        sheets: current.sheets,
        expectedMtimeMs: current.mtimeMs,
        force,
      },
    });
    const out = res.structuredContent as { ok: boolean; conflict?: boolean; error?: string; size?: number; mtimeMs?: number };
    if (!out?.ok) {
      showToast(out?.error || '保存失败', out?.conflict ? 'warn' : 'err');
      return;
    }
    current.size = out.size ?? current.size;
    current.mtimeMs = out.mtimeMs ?? current.mtimeMs;
    setDirty(false);
    showToast(`已保存回 ${current.name}`, 'ok');
  } finally {
    saving = false;
    saveBtn.disabled = !current || !dirty;
  }
}

async function openOpaqueSheet(file: { name: string; resourceUri: string }) {
  const uri = String(file.resourceUri || '').trim();
  if (!uri) return;
  if (uri === lastOpaqueUri && current) return;
  lastOpaqueUri = uri;
  if (/^file:\/\//i.test(uri) || /^[a-zA-Z]:[\\/]/.test(uri)) {
    await openSheet(uri);
    return;
  }
  if (firstBootMs === null) firstBootMs = Math.max(0, Math.round(performance.now() - BOOT_T0));
  tableWrap.innerHTML = '<div class="sh-loading">正在读取并解析表格…</div>';
  statusLeft.textContent = `正在读取 ${file.name}…`;
  const t0 = performance.now();
  try {
    const readRes = await app.readServerResource({ uri });
    const first = readRes?.contents?.[0] as { blob?: string; text?: string } | undefined;
    if (!first || (!first.blob && typeof first.text !== 'string')) {
      throw new Error('宿主返回的表格内容为空');
    }
    const bytes = first.blob
      ? base64ToBytes(first.blob)
      : new TextEncoder().encode(first.text || '');
    const buf = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
    const wb = XLSX.read(buf, { type: 'array' });
    const sheetNames = wb.SheetNames.length ? wb.SheetNames : ['Sheet1'];
    const sheets: Record<string, string[][]> = {};
    const truncated: Record<string, { totalRows: number; shownRows: number }> = {};
    const MAX_ROWS = 5000;
    for (const sn of sheetNames) {
      const ws = wb.Sheets[sn];
      const rows = ws ? (XLSX.utils.sheet_to_json(ws, { header: 1, defval: '', blankrows: true }) as unknown[][]) : [['']];
      if (rows.length > MAX_ROWS) {
        truncated[sn] = { totalRows: rows.length, shownRows: MAX_ROWS };
      }
      sheets[sn] = rows.slice(0, MAX_ROWS).map((r) => (Array.isArray(r) ? r.slice(0, 60).map((v) => String(v ?? '')) : ['']));
    }
    const readMs = Math.max(0, Math.round(performance.now() - t0));
    applySheet({ path: '', name: file.name, size: buf.byteLength, mtimeMs: 0, sheetNames, sheets, truncated }, readMs);
    // 尝试定位同名本地文件以便直接保存
    const loc = await app.callServerTool({ name: 'app_locate_and_match', arguments: { fileName: file.name, resourceUri: uri, sizeBytes: buf.byteLength } });
    const exact = (loc.structuredContent as { exactMatches?: Array<{ path: string; mtimeMs: number }> })?.exactMatches || [];
    if (exact.length === 1 && current && !current.path) {
      current.path = exact[0].path;
      current.mtimeMs = exact[0].mtimeMs;
      pathInput.value = exact[0].path;
      reloadBtn.disabled = false;
      revealBtn.disabled = false;
      copyPathBtn.disabled = false;
      externalBtn.disabled = false;
      updateStatus();
      showToast('已自动绑定本地表格，可直接编辑并 Ctrl+S 保存', 'ok');
    } else {
      showToast('已打开表格预览（粘贴本地绝对路径回车即可绑定保存）', 'warn');
    }
  } catch (err: any) {
    showToast(`打开表格失败：${err?.message || err}`, 'err');
  }
}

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
  const item = (e.target as HTMLElement | null)?.closest('.sh-menu-item');
  if (item) closeMoreMenu();
});

function applySheetZoom(nextZoom: number, notify = false) {
  sheetZoom = Math.max(70, Math.min(200, Math.round(nextZoom / 10) * 10));
  rowH = Math.max(20, Math.round((28 * sheetZoom) / 100));
  document.documentElement.style.setProperty('--sh-row-h', `${rowH}px`);
  document.documentElement.style.setProperty('--sh-font-size', `${((12.5 * sheetZoom) / 100).toFixed(1)}px`);
  zoomResetBtn.textContent = `${sheetZoom}%`;
  renderVisibleRows(true);
  if (notify) showToast(`缩放 ${sheetZoom}%`, 'ok');
}

pathInput.addEventListener('keydown', (e) => { if (e.key === 'Enter') openSheet(pathInput.value); });
saveBtn.onclick = () => saveSheet(false);
reloadBtn.onclick = () => { if (current?.path) openSheet(current.path); };
revealBtn.onclick = () => { if (current?.path) app.callServerTool({ name: 'app_open_external', arguments: { path: current.path, reveal: true } }); };
externalBtn.onclick = () => { if (current?.path) app.callServerTool({ name: 'app_open_external', arguments: { path: current.path, reveal: false } }); };
copyPathBtn.onclick = async () => {
  if (!current?.path) return;
  try {
    await navigator.clipboard.writeText(current.path);
    showToast(`已复制路径：${current.path}`, 'ok');
  } catch {
    showToast('剪贴板受限，无法复制路径', 'warn');
  }
};
copyMdBtn.onclick = async () => {
  if (!current || !activeSheet) return;
  const rows = current.sheets[activeSheet] || [];
  if (!rows.length) { showToast('当前工作表为空', 'warn'); return; }
  const maxRows = Math.min(rows.length, 200);
  const colCount = Math.max(1, ...rows.slice(0, maxRows).map((r) => r.length));
  const esc = (v: string) => String(v ?? '').replace(/\|/g, '\\|').replace(/\r?\n/g, ' ');
  const header = rows[0] || [];
  const lines = [
    `| ${Array.from({ length: colCount }, (_, i) => esc(header[i] || `Col${i + 1}`)).join(' | ')} |`,
    `| ${Array.from({ length: colCount }, () => '---').join(' | ')} |`,
  ];
  for (let r = 1; r < maxRows; r++) {
    const row = rows[r] || [];
    lines.push(`| ${Array.from({ length: colCount }, (_, i) => esc(row[i] || '')).join(' | ')} |`);
  }
  try {
    await navigator.clipboard.writeText(lines.join('\n'));
    showToast(rows.length > maxRows ? `已复制前 ${maxRows} 行为 Markdown 表格` : `已复制 ${maxRows} 行为 Markdown 表格`, 'ok');
  } catch {
    showToast('剪贴板受限，无法复制 Markdown', 'warn');
  }
};
zoomOutBtn.onclick = () => applySheetZoom(sheetZoom - 10);
zoomResetBtn.onclick = () => applySheetZoom(100);
zoomInBtn.onclick = () => applySheetZoom(sheetZoom + 10);
addRowBtn.onclick = () => {
  if (!current || !activeSheet) return;
  const rows = current.sheets[activeSheet];
  const colCount = Math.max(1, ...rows.map((r) => r.length));
  rows.push(new Array(colCount).fill(''));
  renderTable();
  setDirty(true);
};
tableWrap.addEventListener('scroll', () => {
  if (scrollRaf !== null) return;
  scrollRaf = window.requestAnimationFrame(() => {
    scrollRaf = null;
    renderVisibleRows(false);
  });
});
tableWrap.addEventListener('input', (e) => {
  if (!current) return;
  const td = (e.target as HTMLElement | null)?.closest('td[data-c]') as HTMLTableCellElement | null;
  const tr = td?.closest('tr[data-r]') as HTMLTableRowElement | null;
  if (!td || !tr) return;
  const rIdx = Number(tr.dataset.r);
  const cIdx = Number(td.dataset.c);
  const targetRows = current.sheets[activeSheet];
  if (!Number.isFinite(rIdx) || !Number.isFinite(cIdx) || !targetRows?.[rIdx]) return;
  while (targetRows[rIdx].length <= cIdx) targetRows[rIdx].push('');
  targetRows[rIdx][cIdx] = td.textContent || '';
  setDirty(true);
});
searchInput.addEventListener('input', () => {
  if (searchTimer !== null) window.clearTimeout(searchTimer);
  searchTimer = window.setTimeout(() => renderVisibleRows(true), 120);
});
window.addEventListener('keydown', (e) => {
  if (e.key === 'Escape' && moreMenu.classList.contains('open')) {
    closeMoreMenu();
  } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 's') {
    e.preventDefault();
    saveSheet(false);
  } else if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
    e.preventDefault();
    searchInput.focus();
    searchInput.select();
  } else if ((e.ctrlKey || e.metaKey) && (e.key === '=' || e.key === '+')) {
    e.preventDefault();
    applySheetZoom(sheetZoom + 10, true);
  } else if ((e.ctrlKey || e.metaKey) && e.key === '-') {
    e.preventDefault();
    applySheetZoom(sheetZoom - 10, true);
  } else if ((e.ctrlKey || e.metaKey) && e.key === '0') {
    e.preventDefault();
    applySheetZoom(100, true);
  }
});

app.ontoolinput = async ({ arguments: args }) => {
  const f = (args as { file?: { name?: string; resourceUri?: string } } | undefined)?.file;
  if (f?.resourceUri) {
    await openOpaqueSheet({ name: String(f.name || 'sheet.xlsx'), resourceUri: String(f.resourceUri) });
  }
};

app.ontoolresult = async (res) => {
  const sc = res?.structuredContent as { mode?: string; file?: { name: string; resourceUri: string } } | undefined;
  if (sc?.mode === 'sheet_file_viewer' && sc.file?.resourceUri) {
    await openOpaqueSheet(sc.file);
  }
};
app.onhostcontextchanged = (ctx) => {
  if (ctx.theme) applyDocumentTheme(ctx.theme);
  if (ctx.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
};
app.connect().then(() => {
  const ctx = app.getHostContext();
  if (ctx?.theme) applyDocumentTheme(ctx.theme);
  if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
}).catch((err) => showToast(`连接失败：${err?.message || err}`, 'err'));
