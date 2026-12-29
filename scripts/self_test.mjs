import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import * as XLSX from 'xlsx';
import { spawnSync } from 'node:child_process';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const PLUGIN_ROOT = path.resolve(__dirname, '..');
const TMP_DIR = path.join(PLUGIN_ROOT, '_test_tmp');
const DATA_DIR = path.join(TMP_DIR, 'data');

fs.rmSync(TMP_DIR, { recursive: true, force: true });
fs.mkdirSync(DATA_DIR, { recursive: true });

const results = [];
async function test(name, fn) {
  const t0 = Date.now();
  try {
    const detail = await fn();
    const ms = Date.now() - t0;
    results.push({ name, ok: true, ms, detail: detail || '' });
    console.log(`[PASS] ${name} (${ms}ms) ${detail || ''}`);
  } catch (err) {
    const ms = Date.now() - t0;
    results.push({ name, ok: false, ms, detail: String(err?.stack || err) });
    console.error(`[FAIL] ${name} (${ms}ms): ${err?.message || err}`);
  }
}

const DEFAULT_CONDA_PY = path.join(os.homedir(), 'miniconda3', 'python.exe');
const PY_EXE =
  process.env.FILE_STUDIO_PYTHON ||
  (fs.existsSync(DEFAULT_CONDA_PY)
    ? DEFAULT_CONDA_PY
    : process.platform === 'win32'
      ? 'python'
      : 'python3');
const PYTORCH_PY_EXE =
  process.env.FILE_STUDIO_PYTORCH_PYTHON ||
  path.join(os.homedir(), 'miniconda3', 'envs', 'pytorch', 'python.exe');

const transport = new StdioClientTransport({
  command: 'node',
  args: [path.join(PLUGIN_ROOT, 'server.mjs'), '--data-dir', DATA_DIR],
  env: {
    ...process.env,
    FILE_STUDIO_PYTHON: PY_EXE,
    FILE_STUDIO_PYTORCH_PYTHON: PYTORCH_PY_EXE,
  },
});
const client = new Client({ name: 'self-test', version: '1.0.0' });
await client.connect(transport);

const call = async (name, args = {}) => {
  const res = await client.callTool({ name, arguments: args });
  return res.structuredContent;
};

try {
  await test('1. 工具与 4 个轻重分离 UI 资源注册', async () => {
    const { tools } = await client.listTools();
    const { resources } = await client.listResources();
    const toolNames = new Set(tools.map((t) => t.name));
    for (const req of ['open_in_studio', 'open_text_studio', 'open_sheet_studio', 'open_office_studio', 'open_ppt_studio', 'preview_document', 'list_recent_files']) {
      assert(toolNames.has(req), `缺少工具 ${req}`);
    }
    const uris = resources.map((r) => r.uri);
    assert.equal(uris.length, 4, `期望 4 个 UI 资源，实际 ${uris.length}`);
    const sizes = [];
    for (const uri of uris) {
      const r = await client.readResource({ uri });
      const text = r.contents?.[0]?.text || '';
      assert(text.length > 5000, `${uri} 内容异常短: ${text.length}`);
      sizes.push(`${uri.split('/').pop()}=${(Buffer.byteLength(text, 'utf8') / 1024).toFixed(1)}KB`);
    }
    return sizes.join(', ');
  });

  await test('2. 文本/代码读写 + 原子保存 + mtime 冲突检测', async () => {
    const fp = path.join(TMP_DIR, 'hello_中文.py');
    const s1 = await call('app_save_file', { path: fp, content: 'print("你好世界")\n' });
    assert(s1?.ok, '首次保存失败');
    const r1 = await call('app_read_file', { path: fp });
    assert(r1?.ok && r1.content.includes('你好世界'), '读取内容不一致');
    // 模拟外部修改
    await new Promise((r) => setTimeout(r, 30));
    fs.writeFileSync(fp, 'print("外部改过")\n', 'utf8');
    const conflict = await call('app_save_file', { path: fp, content: '覆盖尝试', expectedMtimeMs: r1.mtimeMs, force: false });
    assert(conflict?.conflict === true, '未触发 mtime 冲突检测');
    const forced = await call('app_save_file', { path: fp, content: 'print("强制覆盖成功")\n', force: true });
    assert(forced?.ok, '强制覆盖失败');
    return 'read/save/conflict/force 全部通过';
  });

  await test('3. 异步定位 + SHA-256 精确匹配 + 缓存二次秒中', async () => {
    const targetName = 'locate_probe_fs_test.txt';
    const fp = path.join(TMP_DIR, targetName);
    const content = `file-studio probe ${Date.now()}\n`;
    fs.writeFileSync(fp, content, 'utf8');
    const sha256 = crypto.createHash('sha256').update(content, 'utf8').digest('hex');
    await call('app_manage_search_roots', { action: 'add', dir: TMP_DIR });

    const first = await call('app_locate_and_match', { fileName: targetName, sha256 });
    assert(first?.ok && first.exactMatches.length === 1, `首次未精确命中: ${JSON.stringify(first)}`);
    assert.equal(path.resolve(first.exactMatches[0].path), path.resolve(fp));

    const second = await call('app_locate_and_match', { fileName: targetName, sha256 });
    assert(second?.ok && second.cacheHit === true && second.exactMatches.length === 1, '二次未命中路径缓存');
    return `首次 ${first.elapsedMs}ms, 缓存二次 ${second.elapsedMs}ms`;
  });

  await test('4. Excel (.xlsx) 读取 -> 编辑单元格 -> 原子写回验证', async () => {
    const xp = path.join(TMP_DIR, 'sample.xlsx');
    const wb = XLSX.utils.book_new();
    const ws = XLSX.utils.aoa_to_sheet([['姓名', '分数'], ['小明', 88], ['小红', 92]]);
    XLSX.utils.book_append_sheet(wb, ws, '成绩');
    XLSX.writeFile(wb, xp);

    const r = await call('app_read_sheet', { path: xp });
    assert(r?.ok && r.sheetNames.includes('成绩'), '读取 xlsx 失败');
    assert.equal(r.sheets['成绩'][1][1], '88');

    r.sheets['成绩'][1][1] = '99';
    r.sheets['成绩'].push(['小刚', '100']);
    const s = await call('app_save_sheet', { path: xp, sheets: r.sheets, expectedMtimeMs: r.mtimeMs });
    assert(s?.ok, `保存 xlsx 失败: ${s?.error}`);

    const r2 = await call('app_read_sheet', { path: xp });
    assert.equal(r2.sheets['成绩'][1][1], '99', '修改后的单元格未写回');
    assert.equal(r2.sheets['成绩'][3][0], '小刚', '新增行未写回');
    return 'read -> edit(88->99) -> addRow -> reload 校验通过';
  });

  await test('5. 本机运行环境检测 (Python/PyTorch/GCC/G++/Node/PS)', async () => {
    const res = await call('app_list_runtimes');
    assert(res?.ok && Array.isArray(res.runtimes));
    const avail = res.runtimes.filter((x) => x.available).map((x) => x.id);
    assert(avail.includes('python-base'), '缺少 python-base');
    assert(avail.includes('gcc'), '缺少 gcc');
    assert(avail.includes('node'), '缺少 node');
    return `可用: ${avail.join(', ')}`;
  });

  await test('6. 运行 Python (含中文输出 + stdin)', async () => {
    const res = await call('app_run_code', {
      runtimeId: 'python-base',
      ext: '.py',
      content: 'name = input().strip()\nprint(f"你好，{name}！结果={2+3}")\n',
      stdin: '民东\n',
      timeoutMs: 10000,
    });
    assert(res?.ok, `Python 运行失败: ${res?.stderr}`);
    assert(res.stdout.includes('你好，民东！结果=5'), `输出不符: ${res.stdout}`);
    return `${res.elapsedMs}ms -> ${res.stdout.trim()}`;
  });

  await test('7. 编译运行 C (GCC, 含中文输出)', async () => {
    const res = await call('app_run_code', {
      runtimeId: 'gcc',
      ext: '.c',
      content: '#include <stdio.h>\nint main(){ printf("C语言输出:%d\\n", 6*7); return 0; }\n',
      timeoutMs: 15000,
    });
    assert(res?.ok, `GCC 运行失败: ${res?.stderr}`);
    assert(res.stdout.includes('C语言输出:42'), `C 输出不符: ${res.stdout}`);
    return `编译 ${res.compileMs}ms / 总 ${res.elapsedMs}ms -> ${res.stdout.trim()}`;
  });

  await test('8. 运行 Node.js 脚本', async () => {
    const res = await call('app_run_code', {
      runtimeId: 'node',
      ext: '.js',
      content: 'console.log("node_ok:" + (10 * 10));\n',
      timeoutMs: 10000,
    });
    assert(res?.ok && res.stdout.includes('node_ok:100'), `Node 运行失败: ${res?.stdout} ${res?.stderr}`);
    return `${res.elapsedMs}ms -> ${res.stdout.trim()}`;
  });

  await test('9. 超时强杀保护验证', async () => {
    const res = await call('app_run_code', {
      runtimeId: 'python-base',
      ext: '.py',
      content: 'import time\nprint("start", flush=True)\ntime.sleep(5)\nprint("end", flush=True)\n',
      timeoutMs: 1000,
    });
    assert(res?.timedOut === true && res?.ok === false, `未触发超时终止: ${JSON.stringify(res)}`);
    assert(!res.stdout.includes('end'), '超时后仍输出了 end');
    return `timeoutMs=1000 实测 ${res.elapsedMs}ms 终止`;
  });

  await test('10. 常驻 Python Worker 连续渲染 PDF 提速验证', async () => {
    const pdfPath = path.join(TMP_DIR, 'demo.pdf');
    const mk = spawnSync(PY_EXE, [
      '-c',
      `import fitz; d=fitz.open(); p=d.new_page(); p.insert_text((72,72),'File Studio PDF Test Page 1'); p2=d.new_page(); p2.insert_text((72,72),'Page 2 Content'); d.save(r'${pdfPath}')`,
    ], { windowsHide: true });
    assert.equal(mk.status, 0, '生成测试 PDF 失败');

    const tOpen = Date.now();
    const opened = await call('app_open_document', { path: pdfPath, force: true });
    const openMs = Date.now() - tOpen;
    assert(opened?.ok && opened.doc?.pageCount === 2, `打开 PDF 失败: ${JSON.stringify(opened)}`);

    const t1 = Date.now();
    const p1 = await call('app_render_page', { docId: opened.doc.docId, page: 1, quality: 'normal' });
    const ms1 = Date.now() - t1;
    assert(p1?.ok && p1.dataUrl.startsWith('data:image/'), '第 1 页渲染失败');

    const t2 = Date.now();
    const p2 = await call('app_render_page', { docId: opened.doc.docId, page: 2, quality: 'normal' });
    const ms2 = Date.now() - t2;
    assert(p2?.ok && p2.dataUrl.startsWith('data:image/'), '第 2 页渲染失败');

    const tSearch = Date.now();
    const sr = await call('app_search_document', { docId: opened.doc.docId, query: 'Page 2' });
    const msSearch = Date.now() - tSearch;
    assert(sr?.ok && sr.totalMatches >= 1, '搜索 PDF 失败');

    return `首开(含Worker启动)=${openMs}ms, 渲染P1=${ms1}ms, 渲染P2=${ms2}ms, 搜索=${msSearch}ms`;
  });

  await test('11. Python matplotlib 画图内联捕获', async () => {
    const res = await call('app_run_code', {
      runtimeId: 'python-base',
      ext: '.py',
      content: "import matplotlib.pyplot as plt\nplt.plot([1,2,3],[1,4,9])\nplt.title('FileStudio Plot')\nplt.show()\nprint('plot_done')\n",
      timeoutMs: 20000,
    });
    assert(res?.ok, `绘图运行失败: ${res?.stderr}`);
    assert(Array.isArray(res.images) && res.images.length === 1, `未捕获到绘图 PNG: images=${JSON.stringify(res.images?.length)}`);
    assert(res.images[0].dataUrl.startsWith('data:image/png;base64,'), '返回图片格式不是 PNG dataUrl');
    const approxKb = Math.round((res.images[0].dataUrl.length * 0.75) / 1024);
    return `${res.elapsedMs}ms, images=${res.images.length} (~${approxKb}KB)`;
  });

  await test('12. 轻量单次命令框 (app_run_shell)', async () => {
    const res = await call('app_run_shell', {
      command: 'Write-Output "shell_ok_中文"',
      cwd: TMP_DIR,
      timeoutMs: 10000,
    });
    assert(res?.ok && res.stdout.includes('shell_ok_中文'), `命令输出不符: stdout=${res?.stdout} stderr=${res?.stderr}`);
    return `${res.elapsedMs}ms -> ${res.stdout.trim()}`;
  });

  await test('13. 语法高亮/命令栏/图像区/readServerResource 与 .md/.txt 后缀校验', async () => {
    const editorHtml = fs.readFileSync(path.join(PLUGIN_ROOT, 'ui', 'dist-editor.html'), 'utf8');
    const sheetHtml = fs.readFileSync(path.join(PLUGIN_ROOT, 'ui', 'dist-sheet.html'), 'utf8');
    for (const marker of ['highlightLayer', 'shellInput', 'consoleImages', 'readServerResource']) {
      assert(editorHtml.includes(marker), `dist-editor.html 缺少 ${marker}`);
    }
    assert(!editorHtml.includes('fetch('), 'dist-editor.html 不应再直接 fetch 宿主 URI');
    assert(sheetHtml.includes('readServerResource'), 'dist-sheet.html 缺少 readServerResource');
    assert(!sheetHtml.includes('fetch('), 'dist-sheet.html 不应再直接 fetch 宿主 URI');
    const serverSrc = fs.readFileSync(path.join(PLUGIN_ROOT, 'server.mjs'), 'utf8');
    for (const ext of ["'.md'", "'.txt'", "'.py'", "'.c'", "'.html'"]) {
      assert(serverSrc.includes(ext), `server.mjs TEXT_EXTS 缺少 ${ext}`);
    }
    return `dist-editor.html=${(Buffer.byteLength(editorHtml, 'utf8') / 1024).toFixed(1)}KB, dist-sheet.html=${(Buffer.byteLength(sheetHtml, 'utf8') / 1024).toFixed(1)}KB`;
  });

  await test('14. 虚拟视口/骨架屏/表格虚拟滚动与包体预算校验', async () => {
    const editorPath = path.join(PLUGIN_ROOT, 'ui', 'dist-editor.html');
    const sheetPath = path.join(PLUGIN_ROOT, 'ui', 'dist-sheet.html');
    const editorHtml = fs.readFileSync(editorPath, 'utf8');
    const sheetHtml = fs.readFileSync(sheetPath, 'utf8');
    const editorKb = Buffer.byteLength(editorHtml, 'utf8') / 1024;
    const sheetKb = Buffer.byteLength(sheetHtml, 'utf8') / 1024;

    for (const marker of ['loadingView', 'translate3d', 'gutterInner', 'highlightInner']) {
      assert(editorHtml.includes(marker), `dist-editor.html 缺少虚拟渲染标记 ${marker}`);
    }
    assert(editorHtml.includes('fs-csv-spacer'), 'dist-editor.html 缺少 CSV 虚拟滚动占位行样式');
    assert(editorKb < 65, `dist-editor.html 体积超预算: ${editorKb.toFixed(1)}KB >= 65KB`);
    assert(!editorHtml.includes('localeError'), 'dist-editor.html 仍残留 zod locale 代码');
    assert(!editorHtml.includes('zod/v4'), 'dist-editor.html 仍残留 zod 引用');

    assert(sheetHtml.includes('sh-loading'), 'dist-sheet.html 缺少加载提示样式 sh-loading');
    assert(sheetHtml.includes('sh-spacer'), 'dist-sheet.html 缺少表格虚拟滚动占位行标记 sh-spacer');
    assert(sheetKb < 380, `dist-sheet.html 体积超预算: ${sheetKb.toFixed(1)}KB >= 380KB`);

    const logoSvg = fs.readFileSync(path.join(PLUGIN_ROOT, 'assets', 'logo.svg'), 'utf8');
    assert(!logoSvg.includes('#3b82f6'), 'assets/logo.svg 仍为旧蓝紫渐变图标');
    assert(logoSvg.includes('currentColor') && logoSvg.includes('fill="none"'), 'assets/logo.svg 应为透明底单色细线图标');

    assert(!editorHtml.includes('fetch('), 'dist-editor.html 不应包含裸 fetch(');
    assert(!sheetHtml.includes('fetch('), 'dist-sheet.html 不应包含裸 fetch(');

    const editorTs = fs.readFileSync(path.join(PLUGIN_ROOT, 'ui', 'editor.ts'), 'utf8');
    const sheetTs = fs.readFileSync(path.join(PLUGIN_ROOT, 'ui', 'sheet.ts'), 'utf8');
    assert(editorTs.includes('function renderViewport('), 'editor.ts 缺少 renderViewport');
    assert(sheetTs.includes('function renderVisibleRows('), 'sheet.ts 缺少 renderVisibleRows');

    const officePath = path.join(PLUGIN_ROOT, 'ui', 'dist-office.html');
    const pptPath = path.join(PLUGIN_ROOT, 'ui', 'dist-ppt.html');
    const officeHtml = fs.readFileSync(officePath, 'utf8');
    const pptHtml = fs.readFileSync(pptPath, 'utf8');
    const officeKb = Buffer.byteLength(officeHtml, 'utf8') / 1024;
    const pptKb = Buffer.byteLength(pptHtml, 'utf8') / 1024;

    assert(officeKb < 280, `dist-office.html 体积超预算: ${officeKb.toFixed(1)}KB >= 280KB`);
    assert(!/echarts|zrender|zod\/v4/i.test(officeHtml), 'dist-office.html 不应包含 echarts/zrender/zod');
    assert(!/zod\/v4/i.test(pptHtml), 'dist-ppt.html 不应包含 zod/v4');
    assert(pptKb > 200, `dist-ppt.html 体积异常小: ${pptKb.toFixed(1)}KB`);

    return `editor=${editorKb.toFixed(1)}KB, sheet=${sheetKb.toFixed(1)}KB, office=${officeKb.toFixed(1)}KB (<280KB), ppt=${pptKb.toFixed(1)}KB, 四包分离+零echarts/zod残留`;
  });

  await test('15. 多 Tab 秒切与左侧目录树 (app_list_dir)', async () => {
    const res = await call('app_list_dir', { dir: PLUGIN_ROOT });
    assert(res?.ok === true, `app_list_dir 失败: ${JSON.stringify(res)}`);
    const names = res.entries.map((e) => e.name);
    assert(names.includes('server.mjs'), '目录列表缺少 server.mjs');
    assert(names.includes('ui'), '目录列表缺少 ui 目录');
    assert(!names.includes('node_modules'), '未过滤 node_modules 目录');
    assert(res.parent && path.resolve(res.parent) === path.dirname(PLUGIN_ROOT), 'parent 目录不正确');
    const editorHtml = fs.readFileSync(path.join(PLUGIN_ROOT, 'ui', 'dist-editor.html'), 'utf8');
    for (const marker of ['tabBar', 'treePane', 'app_list_dir']) {
      assert(editorHtml.includes(marker), `dist-editor.html 缺少 ${marker}`);
    }
    return `entries=${res.entries.length}, 已过滤 node_modules, 多 Tab/目录树标记就绪`;
  });

  await test('16. Word (.docx) 与 PPT (.pptx) 原地改字写回（保留原排版样式）', async () => {
    const docxPath = path.join(TMP_DIR, 'edit_test.docx');
    const pptxPath = path.join(TMP_DIR, 'edit_test.pptx');
    const pyExe = PY_EXE;

    const gen = spawnSync(pyExe, [
      '-c',
      [
        'from docx import Document',
        'from pptx import Presentation',
        'd = Document()',
        'p = d.add_paragraph()',
        'r = p.add_run("原标题文字")',
        'r.bold = True',
        't = d.add_table(rows=2, cols=2)',
        't.cell(0, 0).text = "姓名"',
        't.cell(1, 0).text = "旧名字"',
        `d.save(r"${docxPath}")`,
        'prs = Presentation()',
        'slide = prs.slides.add_slide(prs.slide_layouts[0])',
        'slide.shapes.title.text = "PPT原标题"',
        'slide.placeholders[1].text = "PPT旧正文"',
        `prs.save(r"${pptxPath}")`,
      ].join('\n'),
    ], { windowsHide: true });
    assert.equal(gen.status, 0, `生成测试 docx/pptx 失败: ${gen.stderr?.toString()}`);

    const dBlocks = await call('app_extract_office_blocks', { path: docxPath });
    assert(dBlocks?.ok && dBlocks.blocks.length >= 3, `提取 docx 失败: ${JSON.stringify(dBlocks)}`);
    const titleBlock = dBlocks.blocks.find((b) => b.text === '原标题文字');
    const cellBlock = dBlocks.blocks.find((b) => b.text === '旧名字');
    assert(titleBlock && cellBlock, '未找到预期 docx 文本块');

    const dEdit = await call('app_apply_office_edits', {
      path: docxPath,
      edits: [
        { id: titleBlock.id, text: '新标题文字-已改' },
        { id: cellBlock.id, text: '新名字-小明' },
      ],
    });
    assert(dEdit?.ok && dEdit.updated === 2, `docx 写回失败: ${JSON.stringify(dEdit)}`);

    const pBlocks = await call('app_extract_office_blocks', { path: pptxPath });
    assert(pBlocks?.ok && pBlocks.blocks.length >= 2, `提取 pptx 失败: ${JSON.stringify(pBlocks)}`);
    const sTitle = pBlocks.blocks.find((b) => b.text === 'PPT原标题');
    const sBody = pBlocks.blocks.find((b) => b.text === 'PPT旧正文');
    assert(sTitle && sBody, '未找到预期 pptx 文本块');

    const pEdit = await call('app_apply_office_edits', {
      path: pptxPath,
      edits: [
        { id: sTitle.id, text: 'PPT新标题-已改' },
        { id: sBody.id, text: 'PPT新正文-已改' },
      ],
    });
    assert(pEdit?.ok && pEdit.updated === 2, `pptx 写回失败: ${JSON.stringify(pEdit)}`);

    const verify = spawnSync(pyExe, [
      '-c',
      [
        'from docx import Document',
        'from pptx import Presentation',
        `d = Document(r"${docxPath}")`,
        'assert d.paragraphs[0].text == "新标题文字-已改", d.paragraphs[0].text',
        'assert d.paragraphs[0].runs[0].bold is True, "bold 样式丢失"',
        'assert d.tables[0].cell(1, 0).text == "新名字-小明", d.tables[0].cell(1, 0).text',
        `prs = Presentation(r"${pptxPath}")`,
        'assert prs.slides[0].shapes.title.text == "PPT新标题-已改", prs.slides[0].shapes.title.text',
        'assert prs.slides[0].placeholders[1].text == "PPT新正文-已改", prs.slides[0].placeholders[1].text',
        'print("VERIFY_OK")',
      ].join('\n'),
    ], { windowsHide: true, encoding: 'utf8' });
    assert(verify.status === 0 && verify.stdout.includes('VERIFY_OK'), `回读校验失败: ${verify.stdout} ${verify.stderr}`);

    const officeHtml = fs.readFileSync(path.join(PLUGIN_ROOT, 'ui', 'dist-office.html'), 'utf8');
    const officeKb = Buffer.byteLength(officeHtml, 'utf8') / 1024;
    assert(officeKb < 280, `dist-office.html 体积超预算: ${officeKb.toFixed(1)}KB >= 280KB`);
    assert(officeHtml.includes('app_apply_office_edits'), 'dist-office.html 缺少 app_apply_office_edits');
    return `docx(2处+bold保留) + pptx(2处) 回读通过, dist-office=${officeKb.toFixed(1)}KB`;
  });
} finally {
  await client.close();
  fs.rmSync(TMP_DIR, { recursive: true, force: true });
}

const passed = results.filter((r) => r.ok).length;
console.log(`\nSUMMARY: ${passed}/${results.length} passed`);
if (passed !== results.length) process.exit(1);
