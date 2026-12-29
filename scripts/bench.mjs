import assert from 'node:assert/strict';
import crypto from 'node:crypto';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PLUGIN_ROOT = path.resolve(__dirname, '..');
const TMP_DIR = path.join(PLUGIN_ROOT, '_bench_tmp');
const DATA_DIR = path.join(TMP_DIR, 'data');

fs.rmSync(TMP_DIR, { recursive: true, force: true });
fs.mkdirSync(DATA_DIR, { recursive: true });

const DEFAULT_CONDA_PY = path.join(os.homedir(), 'miniconda3', 'python.exe');
const PY_EXE =
  process.env.FILE_STUDIO_PYTHON ||
  (fs.existsSync(DEFAULT_CONDA_PY)
    ? DEFAULT_CONDA_PY
    : process.platform === 'win32'
      ? 'python'
      : 'python3');

const mdPath = path.join(TMP_DIR, 'bench_sample.md');
const mdContent = '# File Studio Bench\n\n' + 'hello world benchmark line\n'.repeat(200);
fs.writeFileSync(mdPath, mdContent, 'utf8');
const mdSha = crypto.createHash('sha256').update(mdContent.replace(/\r\n/g, '\n'), 'utf8').digest('hex');

const pdfPath = path.join(TMP_DIR, 'bench_sample.pdf');
const genPdf = spawnSync(
  PY_EXE,
  [
    '-c',
    `import fitz, sys; doc = fitz.open(); [doc.new_page().insert_text((72, 72), f"File Studio Bench Page {i+1}") for i in range(5)]; doc.save(sys.argv[1]); doc.close()`,
    pdfPath,
  ],
  { encoding: 'utf8' },
);
assert.equal(genPdf.status, 0, `生成测试 PDF 失败: ${genPdf.stderr}`);

const transport = new StdioClientTransport({
  command: 'node',
  args: [path.join(PLUGIN_ROOT, 'server.mjs'), '--data-dir', DATA_DIR],
  env: { ...process.env, FILE_STUDIO_PYTHON: PY_EXE },
});
const client = new Client({ name: 'file-studio-bench', version: '1.0.0' });
await client.connect(transport);

const call = async (name, args = {}) => {
  const t0 = performance.now();
  const res = await client.callTool({ name, arguments: args });
  return { ms: Math.round((performance.now() - t0) * 10) / 10, sc: res.structuredContent };
};

try {
  // 1. 等待后台预热就绪
  let workerStatus = null;
  const tWait0 = performance.now();
  while (performance.now() - tWait0 < 8000) {
    const r = await call('app_worker_status');
    workerStatus = r.sc;
    if (workerStatus?.worker?.ready) break;
    await new Promise((res) => setTimeout(res, 100));
  }
  assert(workerStatus?.worker?.ready, 'Python Worker 后台预热未就绪');
  assert.equal(workerStatus.worker.idleMs, 0, 'Worker 默认应常驻 (idleMs=0)');

  // 2. 路径定位：先登记目录再测首次 vs URI 缓存命中
  await call('app_manage_search_roots', { action: 'add', dir: TMP_DIR });
  const fakeUri = 'antigravity-file://opaque/bench-sample-md';
  const locCold = await call('app_locate_and_match', {
    fileName: 'bench_sample.md',
    resourceUri: fakeUri,
    sha256: mdSha,
    sizeBytes: Buffer.byteLength(mdContent, 'utf8'),
  });
  assert.equal(locCold.sc?.exactMatches?.length, 1, '首次定位应精确命中 1 个文件');

  const locHot = await call('app_locate_and_match', {
    fileName: 'bench_sample.md',
    resourceUri: fakeUri,
    sha256: mdSha,
    sizeBytes: Buffer.byteLength(mdContent, 'utf8'),
  });
  assert.equal(locHot.sc?.uriCacheHit, true, '二次定位应命中 URI 持久缓存');

  // 3. 文档池：首次打开 vs 二次打开
  const openCold = await call('app_open_document', { path: pdfPath });
  assert.equal(openCold.sc?.ok, true, 'PDF 首次打开失败');
  const docId = openCold.sc.doc.docId;

  const openHot = await call('app_open_document', { path: pdfPath });
  assert.equal(openHot.sc?.ok, true, 'PDF 二次打开失败');
  const poolInfo = await call('app_get_pool_status', { path: pdfPath });
  assert.equal(poolInfo.sc?.found, true, '文档池应查到该路径的 fileId');

  // 4. 渲染页内存 LRU：首次渲染 vs 二次渲染
  const renderCold = await call('app_render_page', { docId, page: 1, quality: 'normal' });
  assert.equal(renderCold.sc?.ok, true, '首次渲染失败');
  const renderHot = await call('app_render_page', { docId, page: 1, quality: 'normal' });
  assert.equal(renderHot.sc?.memCached, true, '二次渲染应命中内存 LRU');

  // 5. 产物包体检查
  const distOfficeBytes = fs.statSync(path.join(PLUGIN_ROOT, 'ui', 'dist-office.html')).size;
  assert(distOfficeBytes < 280 * 1024, `dist-office.html 超过 280KB 红线: ${(distOfficeBytes / 1024).toFixed(1)}KB`);

  console.log(JSON.stringify({
    ok: true,
    workerPrewarmBootMs: workerStatus.worker.bootMs,
    workerIdleMs: workerStatus.worker.idleMs,
    locateColdMs: locCold.ms,
    locateUriCacheHotMs: locHot.ms,
    openPdfColdMs: openCold.ms,
    openPdfPoolHotMs: openHot.ms,
    renderPageColdMs: renderCold.ms,
    renderPageMemLruHotMs: renderHot.ms,
    poolFileId: poolInfo.sc.fileId,
    distOfficeKB: Number((distOfficeBytes / 1024).toFixed(1)),
  }, null, 2));
} finally {
  await client.close();
  fs.rmSync(TMP_DIR, { recursive: true, force: true });
}
