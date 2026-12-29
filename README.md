<div align="center">
  <img src="assets/logo.svg" alt="File Studio Logo" width="56" height="56" />
  <h1>File Studio · 文件工作台</h1>
  <p><strong>Antigravity 轻重分离的统一文件预览、原地编辑与本地运行 MCP App 工作台</strong></p>
  <p>Unified MCP App workbench for instant code/Markdown/Excel/Word/PPT preview, inline DOM editing (<code>Ctrl+S</code>), and local code execution.</p>
  <p>
    <img src="https://img.shields.io/badge/Antigravity-Plugin-2563eb?style=flat-square" alt="Antigravity Plugin" />
    <img src="https://img.shields.io/badge/Protocol-MCP_Apps-111827?style=flat-square" alt="MCP Apps" />
    <img src="https://img.shields.io/badge/Architecture-4--Bundle_Lite-0f766e?style=flat-square" alt="4-Bundle Lite" />
    <img src="https://img.shields.io/badge/Self--Test-16%2F16_Passed-16a34a?style=flat-square" alt="Self-Test 16/16" />
    <img src="https://img.shields.io/badge/License-MIT-6b7280?style=flat-square" alt="MIT License" />
  </p>
</div>

---

## 核心特性

| 模块 | 能力亮点 |
| :--- | :--- |
| **Word / PPT 原地编辑** | 在预览画面 DOM 节点上直接 `contenteditable` 打字改字 + **`Ctrl+S`** 原子写回并保留原排版样式（加粗/表格/幻灯片结构）；右侧「列表」抽屉改为可选折叠兜底，用于搜索筛选与复杂组合图形修改。 |
| **代码与文本秒开工作台** | 支持 70+ 代码与文本格式、语法高亮、虚拟视口滚动、多 Tab 秒切、左侧目录树（自动过滤 `node_modules`）、`mtime` 冲突检测及 SHA-256 自动定位本地路径。 |
| **Markdown / HTML / SVG 分屏** | 内置实时分屏渲染，边写边看；零外部 CDN 依赖，纯离线可用。 |
| **Excel 表格编辑** | 支持 `.xlsx` / `.xls` / `.xlsm` / `.ods` / `.csv` 虚拟滚动表格查看、直接编辑单元格、多 Sheet 切换与原子保存写回。 |
| **PDF / Office 高速预览** | 常驻 Python Worker 驱动渲染，连续翻页低延迟；Word/PPT 支持纯前端极速 DOM 预览与本机 Office 原版排版双模式切换。 |
| **本机代码运行与绘图** | 接入本机 Python / PyTorch / GCC / G++ / Node / PowerShell，支持 `stdin`、超时强杀保护、轻量命令框以及 `matplotlib` 图像内联捕获。 |

---

## 轻重四包分离架构

为了保证打开轻量文本、表格或 Word 时不被重型 PPT 渲染库拖慢，File Studio 将前端拆分为 **4 个独立按需加载的 MCP App 资源**：

```mermaid
flowchart LR
  Host["Antigravity 宿主"] --> MCP["server.mjs (MCP Server)"]
  MCP -->|"open_text_studio"| E["dist-editor.html (~60 KB)<br/>代码 / MD / HTML / CSV"]
  MCP -->|"open_office_studio"| O["dist-office.html (~275 KB)<br/>PDF / DOCX 原地编辑"]
  MCP -->|"open_sheet_studio"| S["dist-sheet.html (~345 KB)<br/>XLSX / XLS / ODS 虚拟表格"]
  MCP -->|"open_ppt_studio"| P["dist-ppt.html (~1.5 MB)<br/>PPTX 极速预览 + 原地编辑"]
  MCP --> Py["scripts/doc_engine.py<br/>常驻 Python Worker"]
```

| UI 资源 | 入口工具 | 实测体积 | 职责说明 |
| :--- | :--- | ---: | :--- |
| `ui/dist-editor.html` | `open_text_studio` | **59.7 KB** | 70+ 文本/代码、虚拟视口、多 Tab、目录树、分屏预览、代码运行 |
| `ui/dist-office.html` | `open_office_studio` | **274.7 KB** | Word (`.docx`) 纯前端渲染与 DOM 原地编辑 + PDF 常驻 Worker 预览（预算 `< 280 KB`） |
| `ui/dist-sheet.html` | `open_sheet_studio` | **344.9 KB** | Excel / ODS 虚拟滚动表格编辑与写回 |
| `ui/dist-ppt.html` | `open_ppt_studio` | **1,509.0 KB** | PPTX 纯前端幻灯片/滚动双模式预览与 DOM 原地编辑 |

> 全部 4 个预构建 HTML 均随仓库提交，克隆后即可被 Antigravity 插件系统直接加载；界面采用极简浅灰白 / 深色自适应设计，与 Antigravity 宿主视觉风格保持一致。

---

## Word / PPT 原地编辑工作流

1. 在右侧边栏打开任意 `.docx` 或 `.pptx` 文件。
2. 点击顶部工具栏 **「改字」**，预览画面中的可编辑文本节点即刻开启 `contenteditable`（hover 虚线框 / focus 蓝框 / 未保存左标提示）。
3. 直接在画面文字上修改，支持粘贴自动纯文本化、`Enter` 软换行，并自动屏蔽 `contenteditable` 焦点下的翻页/缩放快捷键冲突。
4. 按 **`Ctrl+S`**（或点击 **「保存」**）原子写回磁盘，自动刷新预览并重新绑定，支持连续多轮编辑。
5. 若遇未映射的组合图形或需要全局搜索段落，点击工具栏 **「列表」** 展开折叠抽屉兜底编辑，抽屉与画面双向实时同步。
6. 按 **`Esc`** 先退出输入焦点，再次按下退出原地编辑模式。

> [!NOTE]
> 所有提取、自动定位、DOM 绑定与写回结果均会落盘记录到插件数据目录下的 `office-edit.log`（自动限制 200 KB 滚动截断），便于排查与验收。

---

## 安装与开发

### 作为 Antigravity 插件安装

将仓库克隆到 Antigravity 插件目录即可开箱即用（无需手动执行构建，预构建产物已包含在内）：

```bash
git clone https://github.com/yolaidea/file-studio.git ~/.gemini/config/plugins/file-studio
```

在插件管理中启用 `file-studio` 后，可直接使用：
- `open_in_studio(path=...)` — 按文件类型自动路由到对应轻量工作台
- `preview_document(path=...)` — 预览 `.pdf` / `.docx` / `.pptx` / `.xlsx` 文档

### 本地开发与自测

```bash
# 安装依赖
npm install

# 重新构建 4 个轻重分离 UI 包
npm run build

# 运行全量 16 项端到端自测
npm test
```

自测覆盖：4 包注册与体积预算、文本读写与 `mtime` 冲突检测、SHA-256 定位缓存、Excel 读写回环、Python/PyTorch/GCC/G++/Node/PowerShell 环境探测与超时强杀、常驻 Worker PDF 连续渲染、`matplotlib` 绘图内联捕获、多 Tab 目录树，以及 Word/PPT 原地改字保留排版写回。

### 可选环境变量

默认会自动探测 `~/miniconda3/python.exe`（Windows），未找到时回退到系统 `python` / `python3`。如需指定自定义解释器，可在 MCP 配置中设置：

| 环境变量 | 说明 |
| :--- | :--- |
| `FILE_STUDIO_PYTHON` | 主 Python 解释器路径（用于 PDF/Office 引擎及代码运行） |
| `FILE_STUDIO_PYTORCH_PYTHON` | 可选 PyTorch 虚拟环境 Python 路径 |
| `FILE_STUDIO_DATA_DIR` | 自定义缓存与 `office-edit.log` 存储目录 |

---

## 许可协议

基于 [MIT License](LICENSE) 开源。
