import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import esbuild from 'esbuild';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const UI_DIR = path.join(__dirname, 'ui');

const pruneZodLocales = {
  name: 'prune-zod-locales',
  setup(build) {
    // 只保留英文与简体中文校验报错文案，裁掉其余 40+ 语种以大幅减小体积（RE2 兼容写法）
    build.onLoad({ filter: /zod[\\/]v4[\\/]locales[\\/].*\.js$/ }, (args) => {
      if (/[\\/](en|zh-CN|index)\.js$/i.test(args.path)) return null;
      return { contents: 'export default function(){ return { localeError: () => "" }; }', loader: 'js' };
    });
  },
};

const stubPptxPreview = {
  name: 'stub-pptx-preview',
  setup(build) {
    // Word / PDF 专包裁掉 pptx-preview 及其拉入的 3.25MB echarts / zrender / lodash
    build.onResolve({ filter: /^pptx-preview$/ }, () => ({
      path: 'pptx-preview-stub',
      namespace: 'pptx-stub',
    }));
    build.onLoad({ filter: /.*/, namespace: 'pptx-stub' }, () => ({
      contents: "export function init() { throw new Error('PPTX preview is handled by dist-ppt.html'); }",
      loader: 'js',
    }));
  },
};

async function buildBundle(entryName, outName, wrapHtml, extraPlugins = []) {
  const result = await esbuild.build({
    entryPoints: [path.join(UI_DIR, entryName)],
    bundle: true,
    minify: true,
    format: 'iife',
    target: ['es2022'],
    plugins: [pruneZodLocales, ...extraPlugins],
    write: false,
  });
  const js = result.outputFiles[0].text.replace(/<\/script>/gi, '<\\/script>');
  const html = wrapHtml(js);
  const outPath = path.join(UI_DIR, outName);
  fs.writeFileSync(outPath, html, 'utf8');
  const kb = (Buffer.byteLength(html, 'utf8') / 1024).toFixed(1);
  console.log(`Built ${outName}: ${kb} KB`);
  return { outName, bytes: Buffer.byteLength(html, 'utf8'), kb };
}

function extractOfficeCss() {
  const cssPath = path.join(UI_DIR, 'office.css');
  return fs.existsSync(cssPath) ? fs.readFileSync(cssPath, 'utf8') : 'body{font-family:sans-serif;margin:0;}';
}

const editorHtml = (js) => `<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width,initial-scale=1" />
<title>文件工作台 · File Studio</title>
<style>
  :root {
    --fs-bg: #ffffff;
    --fs-bg-sub: #f8f8fa;
    --fs-fg: #1f2329;
    --fs-muted: #646a73;
    --fs-border: rgba(15, 23, 42, 0.08);
    --fs-accent: #2563eb;
    --fs-accent-bg: rgba(37, 99, 235, 0.08);
    --fs-ok: #059669;
    --fs-warn: #d97706;
    --fs-err: #dc2626;
    --fs-font-size: 13px;
    --fs-line-height: 20px;
  }
  [data-theme="dark"], .dark {
    --fs-bg: #14171d;
    --fs-bg-sub: #1a1e26;
    --fs-fg: #e5e7eb;
    --fs-muted: #9ca3af;
    --fs-border: rgba(255, 255, 255, 0.09);
    --fs-accent: #60a5fa;
    --fs-accent-bg: rgba(96, 165, 250, 0.14);
  }
  * { box-sizing: border-box; }
  html, body {
    margin: 0; padding: 0; width: 100%; height: 100%;
    background: var(--fs-bg); color: var(--fs-fg);
    font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", "PingFang SC", sans-serif;
    overflow: hidden;
  }
  .fs-app { display: flex; flex-direction: column; width: 100%; height: 100%; }
  .fs-bar {
    display: flex; align-items: center; gap: 5px; flex-wrap: nowrap;
    padding: 5px 8px; position: relative;
    background: var(--fs-bg-sub);
    border-bottom: 1px solid var(--fs-border);
    flex-shrink: 0;
  }
  .fs-path-input {
    flex: 1 1 120px; min-width: 80px;
    height: 27px; padding: 0 8px;
    border-radius: 6px; border: 1px solid var(--fs-border);
    background: var(--fs-bg); color: var(--fs-fg);
    font-size: 12px; font-family: ui-monospace, SFMono-Regular, Consolas, monospace;
    outline: none;
  }
  .fs-menu-wrap { position: relative; flex-shrink: 0; }
  .fs-menu {
    display: none; position: absolute; top: 32px; right: 0; z-index: 60;
    min-width: 210px; padding: 5px;
    border-radius: 10px; border: 1px solid var(--fs-border);
    background: var(--fs-bg); color: var(--fs-fg);
    box-shadow: 0 10px 28px rgba(15, 23, 42, 0.16);
  }
  .fs-menu.open { display: flex; flex-direction: column; gap: 2px; }
  .fs-menu-item {
    display: flex; align-items: center; justify-content: space-between; gap: 10px;
    width: 100%; height: 30px; padding: 0 10px; border: none; border-radius: 6px;
    background: transparent; color: var(--fs-fg); font-size: 12.5px; cursor: pointer; text-align: left;
  }
  .fs-menu-item:hover:not(:disabled) { background: var(--fs-accent-bg); }
  .fs-menu-item:disabled { opacity: 0.4; cursor: not-allowed; }
  .fs-menu-item .k { font-size: 11px; color: var(--fs-muted); }
  .fs-menu-sep { height: 1px; background: var(--fs-border); margin: 4px 6px; }
  .fs-menu-zoom {
    display: flex; align-items: center; justify-content: space-between; gap: 6px;
    padding: 4px 10px; font-size: 12.5px;
  }
  .fs-zoom-ctrl { display: inline-flex; align-items: center; gap: 3px; }
  .fs-zoom-btn {
    height: 24px; min-width: 26px; padding: 0 6px; border-radius: 5px;
    border: 1px solid var(--fs-border); background: var(--fs-bg-sub); color: var(--fs-fg);
    font-size: 12px; cursor: pointer;
  }
  .fs-zoom-btn:hover { background: var(--fs-accent-bg); }
  .fs-path-input:focus { border-color: var(--fs-accent); }
  .fs-btn {
    height: 27px; padding: 0 9px; border-radius: 6px;
    border: 1px solid var(--fs-border);
    background: var(--fs-bg); color: var(--fs-fg);
    font-size: 12px; cursor: pointer; white-space: nowrap;
    display: inline-flex; align-items: center; gap: 4px;
  }
  .fs-btn:hover { background: var(--fs-accent-bg); }
  .fs-btn.primary { background: var(--fs-accent); color: #fff; border-color: var(--fs-accent); }
  .fs-btn.warn { background: rgba(217, 119, 6, 0.14); color: var(--fs-warn); border-color: rgba(217, 119, 6, 0.4); }
  .fs-btn.run { background: rgba(5, 150, 105, 0.14); color: var(--fs-ok); border-color: rgba(5, 150, 105, 0.4); font-weight: 600; }
  .fs-btn.stop { background: rgba(220, 38, 38, 0.14); color: var(--fs-err); border-color: rgba(220, 38, 38, 0.4); font-weight: 600; }
  .fs-btn:disabled { opacity: 0.45; cursor: not-allowed; }
  .fs-select {
    height: 27px; padding: 0 6px; border-radius: 6px;
    border: 1px solid var(--fs-border);
    background: var(--fs-bg); color: var(--fs-fg); font-size: 11.5px;
  }
  .fs-seg {
    display: inline-flex; padding: 2px; border-radius: 7px;
    background: rgba(128, 128, 128, 0.12); gap: 1px;
  }
  .fs-seg button {
    border: none; background: transparent; color: var(--fs-muted);
    font-size: 11.5px; padding: 3px 8px; border-radius: 5px; cursor: pointer;
  }
  .fs-seg button.active {
    background: var(--fs-bg); color: var(--fs-fg); font-weight: 600;
    box-shadow: 0 1px 2px rgba(0,0,0,0.12);
  }
  .fs-group { display: none; align-items: center; gap: 4px; }
  .fs-dirty-dot { width: 7px; height: 7px; border-radius: 999px; background: var(--fs-warn); display: none; flex-shrink: 0; }
  .fs-dirty-dot.show { display: inline-block; }

  .fs-subbar {
    display: none; align-items: center; gap: 6px; flex-wrap: wrap;
    padding: 5px 8px; background: var(--fs-bg-sub);
    border-bottom: 1px solid var(--fs-border); font-size: 12px; flex-shrink: 0;
  }
  .fs-subbar.open { display: flex; }
  .fs-subbar input {
    height: 25px; padding: 0 8px; border-radius: 5px;
    border: 1px solid var(--fs-border); background: var(--fs-bg); color: var(--fs-fg);
    font-size: 12px; outline: none;
  }
  .fs-toast {
    display: none; padding: 6px 10px; font-size: 12px;
    border-bottom: 1px solid var(--fs-border); flex-shrink: 0;
  }
  .fs-toast.show { display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap; }
  .fs-toast.ok { background: rgba(5, 150, 105, 0.1); color: var(--fs-ok); }
  .fs-toast.warn { background: rgba(217, 119, 6, 0.12); color: var(--fs-warn); }
  .fs-toast.err { background: rgba(220, 38, 38, 0.1); color: var(--fs-err); }

  .fs-tabbar {
    height: 29px; display: flex; align-items: stretch;
    background: var(--fs-bg-sub); border-bottom: 1px solid var(--fs-border);
    flex-shrink: 0; overflow: hidden;
  }
  .fs-tabs-scroll {
    flex: 1; min-width: 0; display: flex; align-items: stretch;
    overflow-x: auto; overflow-y: hidden; scrollbar-width: none;
  }
  .fs-tabs-scroll::-webkit-scrollbar { display: none; }
  .fs-tab {
    display: inline-flex; align-items: center; gap: 5px;
    max-width: 180px; min-width: 72px; padding: 0 8px 0 10px;
    border: none; border-right: 1px solid var(--fs-border);
    border-bottom: 2px solid transparent;
    background: transparent; color: var(--fs-muted);
    font-size: 11.5px; cursor: pointer; white-space: nowrap; flex-shrink: 0;
  }
  .fs-tab:hover { background: var(--fs-accent-bg); color: var(--fs-fg); }
  .fs-tab.active {
    background: var(--fs-bg); color: var(--fs-fg); font-weight: 600;
    border-bottom-color: var(--fs-accent);
  }
  .fs-tab-name { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
  .fs-tab-dot { width: 6px; height: 6px; border-radius: 999px; background: var(--fs-warn); flex-shrink: 0; }
  .fs-tab-close {
    width: 15px; height: 15px; line-height: 14px; text-align: center;
    border-radius: 4px; font-size: 12px; color: var(--fs-muted);
    opacity: 0; flex-shrink: 0;
  }
  .fs-tab:hover .fs-tab-close, .fs-tab.active .fs-tab-close { opacity: 0.75; }
  .fs-tab-close:hover { opacity: 1; background: rgba(128,128,128,0.22); color: var(--fs-fg); }
  .fs-tab-add {
    width: 28px; border: none; border-left: 1px solid var(--fs-border);
    background: transparent; color: var(--fs-muted); cursor: pointer; font-size: 15px; flex-shrink: 0;
  }
  .fs-tab-add:hover { background: var(--fs-accent-bg); color: var(--fs-fg); }

  .fs-body-row { flex: 1; min-height: 0; display: flex; overflow: hidden; }
  .fs-tree-pane {
    display: none; flex-direction: column; width: 215px; flex-shrink: 0;
    background: var(--fs-bg-sub); border-right: 1px solid var(--fs-border);
    min-height: 0; overflow: hidden;
  }
  .fs-tree-pane.open { display: flex; }
  .fs-tree-head {
    display: flex; align-items: center; gap: 4px; padding: 5px 6px;
    border-bottom: 1px solid var(--fs-border); flex-shrink: 0;
  }
  .fs-tree-path {
    flex: 1; min-width: 0; font-size: 11px; color: var(--fs-muted);
    overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
    font-family: ui-monospace, Consolas, monospace;
  }
  .fs-tree-list { flex: 1; overflow-y: auto; padding: 4px; display: flex; flex-direction: column; gap: 1px; }
  .fs-tree-item {
    display: flex; align-items: center; gap: 6px; padding: 4px 7px;
    border: none; border-radius: 5px; background: transparent; color: var(--fs-fg);
    font-size: 12px; text-align: left; cursor: pointer; white-space: nowrap; overflow: hidden;
  }
  .fs-tree-item:hover { background: var(--fs-accent-bg); }
  .fs-tree-item.active { background: var(--fs-accent-bg); color: var(--fs-accent); font-weight: 600; }
  .fs-tree-item.is-dir { color: var(--fs-fg); font-weight: 500; }
  .fs-tree-item-name { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; flex: 1; }
  .fs-tree-icon { width: 14px; text-align: center; font-size: 11px; color: var(--fs-muted); flex-shrink: 0; }
  .fs-tree-empty { padding: 12px 8px; font-size: 11.5px; color: var(--fs-muted); }

  .fs-main { flex: 1; min-width: 0; min-height: 0; display: flex; flex-direction: column; overflow: hidden; }
  .fs-home {
    flex: 1; padding: 18px; overflow-y: auto; display: flex; flex-direction: column; gap: 12px;
  }
  .fs-home h3 { margin: 0; font-size: 15px; }
  .fs-home p { margin: 0; font-size: 12px; color: var(--fs-muted); line-height: 1.5; }
  .fs-recent-list { display: flex; flex-direction: column; gap: 6px; }
  .fs-recent-item {
    display: flex; align-items: center; gap: 10px; padding: 8px 10px;
    border-radius: 8px; border: 1px solid var(--fs-border);
    background: var(--fs-bg-sub); cursor: pointer; text-align: left; color: inherit;
  }
  .fs-recent-item:hover { border-color: var(--fs-accent); }
  .fs-badge {
    font-size: 9.5px; font-weight: 700; padding: 2px 6px; border-radius: 4px;
    color: #fff; background: #64748b; flex-shrink: 0;
  }
  .fs-badge.k-pdf { background: #dc2626; }
  .fs-badge.k-word { background: #2563eb; }
  .fs-badge.k-ppt { background: #ea580c; }
  .fs-badge.k-excel, .fs-badge.k-csv { background: #16a34a; }
  .fs-badge.k-markdown { background: #7c3aed; }
  .fs-badge.k-html, .fs-badge.k-svg { background: #0891b2; }
  .fs-badge.k-image { background: #db2777; }
  .fs-recent-name { font-size: 12.5px; font-weight: 600; }
  .fs-recent-path {
    font-size: 11px; color: var(--fs-muted);
    font-family: ui-monospace, SFMono-Regular, Consolas, monospace;
    overflow: hidden; text-overflow: ellipsis; white-space: nowrap;
  }

  .fs-workspace { flex: 1; min-height: 0; display: none; overflow: hidden; }
  .fs-editor-pane { flex: 1 1 100%; min-width: 0; display: flex; overflow: hidden; }
  .fs-gutter {
    width: 44px; padding: 10px 6px 10px 0;
    background: var(--fs-bg-sub); color: var(--fs-muted);
    border-right: 1px solid var(--fs-border);
    text-align: right; user-select: none; overflow: hidden;
    font-family: 'Cascadia Code', 'JetBrains Mono', 'Fira Code', 'Consolas', monospace;
    font-size: var(--fs-font-size); line-height: var(--fs-line-height); white-space: pre; flex-shrink: 0;
  }
  .fs-gutter-inner { will-change: transform; }
  .fs-code-stack {
    position: relative; flex: 1; min-width: 0; height: 100%; overflow: hidden; background: var(--fs-bg);
  }
  .fs-highlight {
    position: absolute; inset: 0; margin: 0; padding: 10px 12px;
    overflow: hidden; pointer-events: none;
    font-family: 'Cascadia Code', 'JetBrains Mono', 'Fira Code', 'Consolas', monospace;
    font-size: var(--fs-font-size); line-height: var(--fs-line-height);
    tab-size: 2; white-space: pre; color: var(--fs-fg);
  }
  .fs-highlight-inner { will-change: transform; white-space: pre; }
  .fs-textarea {
    position: relative; z-index: 1;
    width: 100%; height: 100%;
    padding: 10px 12px; margin: 0; border: none; outline: none; resize: none;
    background: var(--fs-bg); color: var(--fs-fg);
    font-family: 'Cascadia Code', 'JetBrains Mono', 'Fira Code', 'Consolas', monospace;
    font-size: var(--fs-font-size); line-height: var(--fs-line-height);
    tab-size: 2; white-space: pre; overflow: auto;
  }
  .fs-textarea.hl-on {
    color: transparent; caret-color: var(--fs-fg); background: transparent;
  }
  .tok-kw { color: #7c3aed; font-weight: 600; }
  .tok-str { color: #059669; }
  .tok-cmt { color: #94a3b8; font-style: italic; }
  .tok-num { color: #d97706; }
  .tok-tag { color: #2563eb; }
  [data-theme="dark"] .tok-kw, .dark .tok-kw { color: #c084fc; }
  [data-theme="dark"] .tok-str, .dark .tok-str { color: #4ade80; }
  [data-theme="dark"] .tok-cmt, .dark .tok-cmt { color: #64748b; }
  [data-theme="dark"] .tok-num, .dark .tok-num { color: #fbbf24; }
  [data-theme="dark"] .tok-tag, .dark .tok-tag { color: #60a5fa; }
  .fs-splitter {
    width: 5px; cursor: col-resize; background: var(--fs-border);
    flex-shrink: 0; display: none;
  }
  .fs-splitter:hover { background: var(--fs-accent); }
  .fs-preview-pane {
    flex: 1 1 50%; min-width: 0; display: none; flex-direction: column;
    background: var(--fs-bg); overflow: hidden;
  }
  .fs-md {
    flex: 1; overflow: auto; padding: 14px 18px; line-height: 1.65; font-size: 13.5px;
  }
  .fs-md h1, .fs-md h2, .fs-md h3 { margin: 0.7em 0 0.35em; }
  .fs-md pre { background: var(--fs-bg-sub); padding: 10px; border-radius: 6px; overflow: auto; border: 1px solid var(--fs-border); }
  .fs-md code { background: var(--fs-bg-sub); padding: 1px 4px; border-radius: 4px; font-family: ui-monospace, Consolas, monospace; }
  .fs-md pre code { background: transparent; padding: 0; }
  .fs-md table { border-collapse: collapse; margin: 8px 0; }
  .fs-md th, .fs-md td { border: 1px solid var(--fs-border); padding: 5px 9px; }
  .fs-md blockquote { margin: 6px 0; padding: 4px 12px; border-left: 3px solid var(--fs-accent); color: var(--fs-muted); }
  .fs-html-frame { flex: 1; width: 100%; border: none; background: #fff; }
  .fs-svg-wrap {
    flex: 1; display: none; align-items: center; justify-content: center; overflow: auto; padding: 16px;
    background-image: linear-gradient(45deg, #e5e7eb 25%, transparent 25%), linear-gradient(-45deg, #e5e7eb 25%, transparent 25%), linear-gradient(45deg, transparent 75%, #e5e7eb 75%), linear-gradient(-45deg, transparent 75%, #e5e7eb 75%);
    background-size: 16px 16px; background-position: 0 0, 0 8px, 8px -8px, -8px 0;
  }
  .fs-svg-wrap img { max-width: 100%; max-height: 100%; }

  .fs-csv-pane { flex: 1; display: none; flex-direction: column; overflow: hidden; }
  .fs-csv-bar { padding: 5px 8px; border-bottom: 1px solid var(--fs-border); background: var(--fs-bg-sub); flex-shrink: 0; }
  .fs-csv-wrap { flex: 1; overflow: auto; }
  .fs-csv-table { border-collapse: collapse; font-size: 12px; min-width: 100%; }
  .fs-csv-table tbody tr { height: 26px; }
  .fs-csv-table th, .fs-csv-table td { border: 1px solid var(--fs-border); padding: 2px 8px; min-width: 64px; height: 26px; max-height: 26px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; max-width: 240px; }
  .fs-csv-table tr.fs-csv-spacer td { border: none; padding: 0; height: auto; max-height: none; pointer-events: none; }
  .fs-csv-table th { background: var(--fs-bg-sub); color: var(--fs-muted); font-weight: 600; position: sticky; top: 0; z-index: 1; }
  .fs-csv-table td:focus { outline: 2px solid var(--fs-accent); outline-offset: -2px; background: var(--fs-accent-bg); white-space: pre-wrap; overflow: visible; }

  @keyframes fs-pulse {
    0%, 100% { opacity: 0.45; }
    50% { opacity: 0.9; }
  }
  .fs-loading {
    flex: 1; padding: 22px 24px; display: flex; flex-direction: column; gap: 12px;
    background: var(--fs-bg);
  }
  .fs-skel-title {
    width: 38%; max-width: 260px; height: 18px; border-radius: 6px;
    background: var(--fs-border); animation: fs-pulse 1.2s ease-in-out infinite;
  }
  .fs-skel-line {
    height: 13px; border-radius: 5px;
    background: var(--fs-border); animation: fs-pulse 1.2s ease-in-out infinite;
  }
  .fs-skel-tip {
    margin-top: 6px; font-size: 12px; color: var(--fs-muted);
  }

  .fs-image-view {
    flex: 1; display: none; flex-direction: column; align-items: center; justify-content: center;
    padding: 16px; gap: 10px; overflow: auto; background: var(--fs-bg-sub);
  }
  .fs-image-view img { max-width: 100%; max-height: calc(100% - 36px); border-radius: 6px; box-shadow: 0 2px 12px rgba(0,0,0,0.14); }

  .fs-console {
    display: none; flex-direction: column; height: 220px; flex-shrink: 0;
    border-top: 2px solid var(--fs-border); background: var(--fs-bg-sub);
  }
  .fs-console.open { display: flex; }
  .fs-console-head {
    display: flex; align-items: center; justify-content: space-between; gap: 8px;
    padding: 4px 8px; border-bottom: 1px solid var(--fs-border); font-size: 11.5px;
  }
  .fs-shell-bar {
    display: flex; align-items: center; gap: 5px;
    padding: 4px 8px; border-bottom: 1px solid var(--fs-border); background: var(--fs-bg);
    flex-shrink: 0;
  }
  .fs-shell-bar input {
    flex: 1; min-width: 120px; height: 24px; padding: 0 7px;
    border-radius: 5px; border: 1px solid var(--fs-border);
    background: var(--fs-bg-sub); color: var(--fs-fg);
    font-family: ui-monospace, Consolas, monospace; font-size: 11.5px; outline: none;
  }
  .fs-shell-bar input:focus { border-color: var(--fs-accent); }
  .fs-console-body { flex: 1; display: flex; min-height: 0; overflow: hidden; }
  .fs-stdin {
    width: 150px; border: none; border-right: 1px solid var(--fs-border);
    padding: 6px 8px; resize: none; outline: none; font-family: ui-monospace, Consolas, monospace;
    font-size: 12px; background: var(--fs-bg); color: var(--fs-fg);
  }
  .fs-out-wrap {
    flex: 1; display: flex; flex-direction: column; min-width: 0; overflow: auto; background: var(--fs-bg);
  }
  .fs-out {
    margin: 0; padding: 6px 10px;
    font-family: ui-monospace, Consolas, monospace; font-size: 12px; line-height: 1.45;
    white-space: pre-wrap; word-break: break-word; color: var(--fs-fg);
  }
  .fs-out.has-err { color: var(--fs-err); }
  .fs-console-imgs {
    display: flex; flex-wrap: wrap; gap: 8px; padding: 0 10px 8px;
  }
  .fs-console-imgs img {
    max-width: 100%; max-height: 220px; border-radius: 6px;
    border: 1px solid var(--fs-border); background: #fff; cursor: zoom-in;
  }

  .fs-status {
    height: 23px; padding: 0 10px; background: var(--fs-bg-sub);
    border-top: 1px solid var(--fs-border);
    display: flex; align-items: center; justify-content: space-between;
    font-size: 11px; color: var(--fs-muted); flex-shrink: 0;
  }
</style>
</head>
<body>
<div class="fs-app">
  <div class="fs-bar">
    <button class="fs-btn" id="treeBtn" title="目录树 (Ctrl+B)">目录</button>
    <span class="fs-dirty-dot" id="dirtyDot" title="未保存修改"></span>
    <input class="fs-path-input" id="pathInput" placeholder="输入本地文件绝对路径回车打开…" spellcheck="false" />
    <button class="fs-btn primary" id="saveBtn" disabled title="保存 (Ctrl+S)">保存</button>
    <div class="fs-group" id="modeGroup">
      <div class="fs-seg">
        <button id="modeCodeBtn">源码</button>
        <button id="modeSplitBtn">分屏</button>
        <button id="modePreviewBtn">预览</button>
      </div>
    </div>
    <div class="fs-group" id="runGroup">
      <select class="fs-select" id="runtimeSelect" title="选择本机运行环境"></select>
      <button class="fs-btn run" id="runBtn" title="运行 (Ctrl+Enter)">▶ 运行</button>
      <button class="fs-btn stop" id="stopBtn" style="display:none;">■ 停止</button>
    </div>
    <button class="fs-btn" id="findBtn" disabled title="查找/替换 (Ctrl+F)">查找</button>
    <div class="fs-menu-wrap">
      <button class="fs-btn" id="moreBtn" title="更多操作与缩放">⋯</button>
      <div class="fs-menu" id="moreMenu">
        <div class="fs-menu-zoom">
          <span>缩放</span>
          <div class="fs-zoom-ctrl">
            <button class="fs-zoom-btn" id="zoomOutBtn" title="缩小 (Ctrl+-)">−</button>
            <button class="fs-zoom-btn" id="zoomResetBtn" title="重置 100% (Ctrl+0)">100%</button>
            <button class="fs-zoom-btn" id="zoomInBtn" title="放大 (Ctrl+=)">+</button>
          </div>
        </div>
        <div class="fs-menu-sep"></div>
        <button class="fs-menu-item" id="revealBtn" disabled><span>打开所在文件夹</span></button>
        <button class="fs-menu-item" id="openExtBtn" disabled><span>在默认应用打开</span></button>
        <button class="fs-menu-item" id="copyPathBtn" disabled><span>复制绝对路径</span></button>
        <button class="fs-menu-item" id="copyContentBtn" disabled><span>复制全文 / Markdown</span></button>
        <div class="fs-menu-sep"></div>
        <button class="fs-menu-item" id="bindBtn" disabled><span>另存为</span><span class="k">Ctrl+Shift+S</span></button>
        <button class="fs-menu-item" id="reloadBtn" disabled><span>重新加载</span></button>
        <button class="fs-menu-item" id="consoleToggleBtn"><span>终端 / 输出面板</span></button>
        <button class="fs-menu-item" id="homeBtn"><span>首页 / 最近文件</span></button>
      </div>
    </div>
  </div>

  <div class="fs-subbar" id="bindBar">
    <span>绑定本地路径：</span>
    <input id="bindPathInput" style="flex:1;min-width:200px;" placeholder="例如 C:\\path\\to\\your\\file.py" />
    <button class="fs-btn primary" id="bindConfirmBtn">绑定并保存</button>
    <button class="fs-btn" id="bindCancelBtn">取消</button>
  </div>

  <div class="fs-subbar" id="findBar">
    <input id="findInput" style="width:180px;" placeholder="查找…" />
    <button class="fs-btn" id="findPrevBtn">↑</button>
    <button class="fs-btn" id="findNextBtn">↓</button>
    <input id="replaceInput" style="width:160px;" placeholder="替换为…" />
    <button class="fs-btn" id="replaceBtn">替换</button>
    <button class="fs-btn" id="replaceAllBtn">全部</button>
    <span id="findCount" style="color:var(--fs-muted);"></span>
    <button class="fs-btn" id="findCloseBtn">×</button>
  </div>

  <div class="fs-toast" id="toast"><span id="toastText"></span><span id="toastActions" style="display:flex;gap:5px;"></span></div>

  <div class="fs-tabbar" id="tabBar" style="display:none;">
    <div class="fs-tabs-scroll" id="tabsList"></div>
    <button class="fs-tab-add" id="tabAddBtn" title="首页 / 最近文件">+</button>
  </div>

  <div class="fs-body-row">
    <aside class="fs-tree-pane" id="treePane">
      <div class="fs-tree-head">
        <button class="fs-btn" id="treeUpBtn" title="上一级目录" style="height:22px;padding:0 6px;">↑</button>
        <span class="fs-tree-path" id="treePath" title="">目录</span>
        <button class="fs-btn" id="treeRefreshBtn" title="刷新目录" style="height:22px;padding:0 6px;">↻</button>
      </div>
      <div class="fs-tree-list" id="treeList"></div>
    </aside>

    <div class="fs-main">
    <div class="fs-loading" id="loadingView" style="display:none;">
      <div class="fs-skel-title"></div>
      <div class="fs-skel-line" style="width:72%"></div>
      <div class="fs-skel-line" style="width:88%"></div>
      <div class="fs-skel-line" style="width:55%"></div>
      <div class="fs-skel-tip" id="loadingTip">正在读取文件…</div>
    </div>

    <div class="fs-home" id="homeView">
      <h3>文件工作台 (File Studio)</h3>
      <p>统一轻重分离架构：支持 70+ 代码/文本格式秒开秒存、Markdown/HTML/SVG 分屏实时预览、CSV/TSV 表格编辑，并可直接调用本机 Python / PyTorch / GCC / G++ / Node / PowerShell 运行代码看输出。</p>
      <div class="fs-recent-list" id="recentList"></div>
    </div>

    <div class="fs-image-view" id="imageView">
      <img id="previewImg" alt="图片预览" />
      <div id="imageMeta" style="font-size:12px;color:var(--fs-muted);"></div>
    </div>

    <div class="fs-workspace" id="workspace">
      <div class="fs-editor-pane" id="editorPane">
        <div class="fs-gutter" id="gutter"><div class="fs-gutter-inner" id="gutterInner">1</div></div>
        <div class="fs-code-stack">
          <pre class="fs-highlight" id="highlightLayer" aria-hidden="true"><div class="fs-highlight-inner" id="highlightInner"></div></pre>
          <textarea class="fs-textarea" id="editor" spellcheck="false" wrap="off"></textarea>
        </div>
      </div>
      <div class="fs-splitter" id="splitter"></div>
      <div class="fs-preview-pane" id="previewPane">
        <div class="fs-md" id="mdPreview" style="display:none;"></div>
        <iframe class="fs-html-frame" id="htmlPreview" sandbox="allow-scripts" style="display:none;"></iframe>
        <div class="fs-svg-wrap" id="svgPreview"></div>
        <div class="fs-csv-pane" id="csvPane">
          <div class="fs-csv-bar"><button class="fs-btn" id="csvToolbar">+ 添加一行</button></div>
          <div class="fs-csv-wrap" id="csvTableWrap"></div>
        </div>
      </div>
    </div>

    <div class="fs-console" id="consolePane">
      <div class="fs-console-head">
        <span id="consoleMeta">运行输出 / 轻量终端</span>
        <div style="display:flex;gap:4px;">
          <button class="fs-btn" style="height:22px;font-size:11px;" id="consoleClearBtn">清空</button>
          <button class="fs-btn" style="height:22px;font-size:11px;" id="consoleCloseBtn">×</button>
        </div>
      </div>
      <div class="fs-shell-bar">
        <span style="font-family:ui-monospace,Consolas,monospace;font-size:11.5px;color:var(--fs-muted);">PS&gt;</span>
        <input id="shellInput" placeholder="输入单次 PowerShell 命令回车执行（↑↓ 翻历史，如 dir / pip list）" spellcheck="false" />
        <button class="fs-btn run" style="height:24px;font-size:11px;" id="shellRunBtn">执行</button>
        <button class="fs-btn stop" style="height:24px;font-size:11px;display:none;" id="shellStopBtn">停止</button>
      </div>
      <div class="fs-console-body">
        <textarea class="fs-stdin" id="stdinInput" placeholder="可选 stdin 输入…"></textarea>
        <div class="fs-out-wrap">
          <pre class="fs-out" id="consoleOut"></pre>
          <div class="fs-console-imgs" id="consoleImages"></div>
        </div>
      </div>
    </div>
    </div>
  </div>

  <div class="fs-status">
    <span id="statusLeft">就绪</span>
    <span id="statusRight">UTF-8</span>
  </div>
</div>
<script>${js}</script>
</body>
</html>`;

const sheetHtml = (js) => `<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<meta name="viewport" content="width=device-width,initial-scale=1" />
<title>表格工作台 · File Studio</title>
<style>
  :root {
    --sh-bg: #ffffff; --sh-sub: #f8f8fa; --sh-fg: #1f2329; --sh-muted: #646a73;
    --sh-border: rgba(15,23,42,0.08); --sh-accent: #2563eb; --sh-err: #dc2626; --sh-warn: #d97706;
  }
  [data-theme="dark"], .dark {
    --sh-bg: #14171d; --sh-sub: #1a1e26; --sh-fg: #e5e7eb; --sh-muted: #9ca3af; --sh-border: rgba(255,255,255,0.09); --sh-accent: #60a5fa;
  }
  * { box-sizing: border-box; }
  html, body { margin: 0; padding: 0; width: 100%; height: 100%; overflow: hidden; background: var(--sh-bg); color: var(--sh-fg); font-family: system-ui, sans-serif; }
  .sh-app { display: flex; flex-direction: column; width: 100%; height: 100%; }
  .sh-bar { display: flex; align-items: center; gap: 6px; padding: 5px 8px; background: var(--sh-sub); border-bottom: 1px solid var(--sh-border); flex-wrap: nowrap; position: relative; }
  .sh-input { height: 27px; padding: 0 8px; border-radius: 6px; border: 1px solid var(--sh-border); background: var(--sh-bg); color: var(--sh-fg); font-size: 12px; }
  .sh-btn { height: 27px; padding: 0 10px; border-radius: 6px; border: 1px solid var(--sh-border); background: var(--sh-bg); color: var(--sh-fg); font-size: 12px; cursor: pointer; white-space: nowrap; }
  .sh-btn.primary { background: var(--sh-accent); color: #fff; border-color: var(--sh-accent); }
  .sh-btn:disabled { opacity: 0.45; cursor: not-allowed; }
  .sh-menu-wrap { position: relative; flex-shrink: 0; }
  .sh-menu {
    display: none; position: absolute; top: 32px; right: 0; z-index: 60;
    min-width: 205px; padding: 5px; border-radius: 10px;
    border: 1px solid var(--sh-border); background: var(--sh-bg); color: var(--sh-fg);
    box-shadow: 0 10px 28px rgba(15, 23, 42, 0.16);
  }
  .sh-menu.open { display: flex; flex-direction: column; gap: 2px; }
  .sh-menu-item {
    display: flex; align-items: center; justify-content: space-between; gap: 8px;
    width: 100%; height: 30px; padding: 0 10px; border: none; border-radius: 6px;
    background: transparent; color: var(--sh-fg); font-size: 12.5px; cursor: pointer; text-align: left;
  }
  .sh-menu-item:hover:not(:disabled) { background: rgba(37,99,235,0.1); }
  .sh-menu-item:disabled { opacity: 0.4; cursor: not-allowed; }
  .sh-menu-sep { height: 1px; background: var(--sh-border); margin: 4px 6px; }
  .sh-menu-zoom { display: flex; align-items: center; justify-content: space-between; gap: 6px; padding: 4px 10px; font-size: 12.5px; }
  .sh-zoom-ctrl { display: inline-flex; align-items: center; gap: 3px; }
  .sh-zoom-btn { height: 24px; min-width: 26px; padding: 0 6px; border-radius: 5px; border: 1px solid var(--sh-border); background: var(--sh-sub); color: var(--sh-fg); font-size: 12px; cursor: pointer; }
  .sh-dot { width: 7px; height: 7px; border-radius: 999px; background: var(--sh-warn); display: none; }
  .sh-dot.show { display: inline-block; }
  .sh-toast { display: none; padding: 5px 10px; font-size: 12px; border-bottom: 1px solid var(--sh-border); }
  .sh-toast.show { display: block; }
  .sh-toast.ok { background: rgba(22,163,74,0.1); color: var(--sh-accent); }
  .sh-toast.warn { background: rgba(217,119,6,0.12); color: var(--sh-warn); }
  .sh-toast.err { background: rgba(220,38,38,0.1); color: var(--sh-err); }
  .sh-tabs { display: flex; gap: 4px; padding: 5px 8px 0; border-bottom: 1px solid var(--sh-border); background: var(--sh-sub); overflow-x: auto; }
  .sh-tab { border: 1px solid var(--sh-border); border-bottom: none; border-radius: 6px 6px 0 0; padding: 4px 12px; font-size: 12px; background: transparent; color: var(--sh-muted); cursor: pointer; }
  .sh-tab.active { background: var(--sh-bg); color: var(--sh-accent); font-weight: 600; }
  .sh-wrap { flex: 1; overflow: auto; }
  .sh-table { border-collapse: collapse; font-size: var(--sh-font-size, 12.5px); min-width: 100%; }
  .sh-table tbody tr { height: var(--sh-row-h, 28px); }
  .sh-table th, .sh-table td { border: 1px solid var(--sh-border); padding: 2px 8px; min-width: 72px; height: var(--sh-row-h, 28px); max-height: var(--sh-row-h, 28px); white-space: nowrap; overflow: hidden; text-overflow: ellipsis; max-width: 260px; }
  .sh-table tr.sh-spacer td { border: none; padding: 0; height: auto; max-height: none; pointer-events: none; }
  .sh-table th { background: var(--sh-sub); color: var(--sh-muted); font-weight: 600; position: sticky; top: 0; z-index: 1; }
  .sh-table td:focus { outline: 2px solid var(--sh-accent); outline-offset: -2px; white-space: pre-wrap; overflow: visible; }
  .sh-table td.hit { background: #fef08a; color: #111; }
  .sh-loading { padding: 24px; color: var(--sh-muted); font-size: 13px; }
  .sh-status { height: 23px; padding: 0 10px; background: var(--sh-sub); border-top: 1px solid var(--sh-border); display: flex; justify-content: space-between; align-items: center; font-size: 11px; color: var(--sh-muted); }
</style>
</head>
<body>
<div class="sh-app">
  <div class="sh-bar">
    <span class="sh-dot" id="dirtyDot"></span>
    <input class="sh-input" id="pathInput" style="flex:1;min-width:100px;" placeholder="输入 .xlsx/.xls/.ods 路径回车打开…" />
    <button class="sh-btn primary" id="saveBtn" disabled title="保存 (Ctrl+S)">保存</button>
    <button class="sh-btn" id="addRowBtn" disabled>+ 行</button>
    <input class="sh-input" id="searchInput" style="width:130px;" placeholder="搜索 (Ctrl+F)…" />
    <div class="sh-menu-wrap">
      <button class="sh-btn" id="moreBtn" title="更多操作与缩放">⋯</button>
      <div class="sh-menu" id="moreMenu">
        <div class="sh-menu-zoom">
          <span>缩放</span>
          <div class="sh-zoom-ctrl">
            <button class="sh-zoom-btn" id="zoomOutBtn" title="缩小 (Ctrl+-)">−</button>
            <button class="sh-zoom-btn" id="zoomResetBtn" title="重置 100% (Ctrl+0)">100%</button>
            <button class="sh-zoom-btn" id="zoomInBtn" title="放大 (Ctrl+=)">+</button>
          </div>
        </div>
        <div class="sh-menu-sep"></div>
        <button class="sh-menu-item" id="copyMdBtn" disabled><span>复制为 Markdown 表格</span></button>
        <button class="sh-menu-item" id="copyPathBtn" disabled><span>复制绝对路径</span></button>
        <div class="sh-menu-sep"></div>
        <button class="sh-menu-item" id="revealBtn" disabled><span>打开所在文件夹</span></button>
        <button class="sh-menu-item" id="externalBtn" disabled><span>在默认应用打开</span></button>
        <button class="sh-menu-item" id="reloadBtn" disabled><span>重新加载</span></button>
      </div>
    </div>
  </div>
  <div class="sh-toast" id="toast"><span id="toastText"></span></div>
  <div class="sh-tabs" id="sheetTabs"></div>
  <div class="sh-wrap" id="tableWrap"></div>
  <div class="sh-status"><span id="statusLeft">就绪</span><span id="statusRight"></span></div>
</div>
<script>${js}</script>
</body>
</html>`;

const officeCss = extractOfficeCss();
const officeHtml = (js) => `<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>文档预览 · File Studio</title>
<style>${officeCss}</style>
</head>
<body>
<div id="app"><div class="center-loading"><div class="spinner"></div><div>正在启动文档预览器...</div></div></div>
<script>${js}</script>
</body>
</html>`;

await buildBundle('editor.ts', 'dist-editor.html', editorHtml);
await buildBundle('sheet.ts', 'dist-sheet.html', sheetHtml);
await buildBundle('office.ts', 'dist-office.html', officeHtml, [stubPptxPreview]);
await buildBundle('office.ts', 'dist-ppt.html', officeHtml);
