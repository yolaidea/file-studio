# 文件工作台 (file-studio) 规则

你已接入本地 `file-studio` 插件（MCP server `file-studio_studio`），统一负责文件预览、编辑、分屏渲染、表格编辑与代码运行。

- 用户想在右侧边栏打开/编辑代码、文本、配置、Markdown、HTML、SVG、CSV、图片或运行代码时，调用 `open_in_studio(path=...)`（留空打开统一首页与最近记录）。
- 新建、修改或用户想预览 `.pdf`/`.docx`/`.doc`/`.pptx`/`.ppt` 或 `.xlsx`/`.xls`/`.xlsm`/`.ods` 时，主动调用 `preview_document(path=...)`（覆写修改后传 `force_refresh: true`），后端会自动分流到轻量的表格编辑器或文档预览器。
- 文字回复中仍附上可点击的 `file:///` 链接，方便定位。
