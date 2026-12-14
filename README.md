<div align="center">

<img src="assets/logo.svg" width="96" height="96" alt="Antigravity Doc Preview Logo" />

# Antigravity Doc Preview

**在 Google Antigravity 2.0 右侧边栏直接高保真预览 Word / PPT / PDF / Excel 的开源 MCP App 插件**

[![Platform](https://img.shields.io/badge/Antigravity-2.0%20MCP%20App-3b82f6?style=flat-square)](#)
[![Formats](https://img.shields.io/badge/Formats-DOCX%20%7C%20PPTX%20%7C%20PDF%20%7C%20XLSX-10b981?style=flat-square)](#核心特性)
[![Node.js](https://img.shields.io/badge/Node.js-%E2%89%A518-339933?style=flat-square&logo=node.js&logoColor=white)](#环境要求)
[![Python](https://img.shields.io/badge/Python-%E2%89%A53.10-3776ab?style=flat-square&logo=python&logoColor=white)](#环境要求)
[![License: MIT](https://img.shields.io/badge/License-MIT-f59e0b?style=flat-square)](LICENSE)

[简体中文](README.md) · [English](README.en.md)

</div>

---

## 为什么做这个插件？

当你让 **Google Antigravity 2.0** 帮你写一份 Word 报告、做一套 PPT 汇报、导出 PDF 文档或整理 Excel 表格时，通常不得不：
> 切出 Antigravity → 翻文件夹找到文件 → 等 Office 打开 → 看完排版再切回来说哪里要改……

**Antigravity Doc Preview** 基于官方 **MCP Apps (`@modelcontextprotocol/ext-apps`)** 协议构建，让 AI **一生成或修改完文档，就直接在右侧边栏（Aux Pane）弹出高保真预览**——真正实现「边聊、边改、边看排版」的沉浸式体验。

---

## 核心特性

| 能力模块 | 亮点说明 |
| :--- | :--- |
| **⚡ v2.0 纯前端极速秒开（默认）** | `.pptx` (`pptx-preview`)、`.docx` (`docx-preview`)、`.xlsx` (`SheetJS`) 均在浏览器内**毫秒级（< 0.2 秒）直接渲染**，无需冷启动 Office，零等待、文字可直接选中复制，连未装 Office 的电脑也能开箱即用 |
| **🎨 一键切换 Office 原版高保真** | 工具栏随时点击 **`🎨 Office 原版`**，调用本机 Microsoft Office COM → WPS COM → LibreOffice 转 PDF，**100% 像素级还原复杂公式、SmartArt 与精确版式**，并按文件哈希缓存 |
| **原生文件链接接管 (`type: file`)** | 接管 Antigravity 内置文件查看器！无论是**历史旧对话、新对话还是文件树**，直接点击任意 `.docx` / `.pptx` / `.pdf` / `.xlsx` 链接即秒开预览，彻底告别 `Preview is not available for this file type` |
| **智能哈希缓存** | 按 `路径 + 大小 + mtime` 缓存转换结果与页面 WebP，原文件未修改时**毫秒级秒开** |
| **双阅读视图模式** | **连续滚动模式**（Word / PDF 默认，IntersectionObserver 懒加载）+ **单页幻灯片模式**（PPT 默认，自适应居中 + 上下页预加载） |
| **缩略图与目录大纲** | 自动提取 Word 标题书签、PPT 每页标题与 PDF 原生 TOC，一键跳转任意章节 |
| **全文搜索 + 页面高亮** | `Ctrl+F` 跨全文档关键词检索，侧边列出命中摘录，并在页面对应位置叠加**精准黄色高亮框** |
| **效率小工具** | 一键**复制本页文字**、**HD 超清渲染开关**、**热刷新**（AI 改完即刷）、**用本机软件打开**、**在资源管理器中定位** |
| **拖拽 & 历史记录** | 从侧边栏 `+` 或全局菜单随时打开首页，支持粘贴路径、拖入本地文件或一键重开最近浏览文档 |
| **AI 自动联动** | 内置 `rules/AGENTS.md`，AI 新建或改写 Office / PDF 文件后自动推送到右侧边栏 |
| **原生主题融合** | 自动监听并跟随 Antigravity 浅色 / 深色主题变量切换 |

---

## 工作原理

```mermaid
flowchart LR
  A["Antigravity 2.0 对话 / AI 生成文档"] -->|调用 preview_document| B["server.mjs<br/>Node.js MCP Server"]
  B -->|转换与渲染| C["scripts/doc_engine.py<br/>Office COM / WPS / LibreOffice + PyMuPDF"]
  C -->|PDF + WebP + TOC + 搜索坐标| B
  B -->|ui://doc-preview/app.html| D["右侧边栏 / 全局预览器<br/>MCP App 单文件前端"]
  D -.->|按需翻页 / 搜索 / 拖拽| B
```

- **单页按需拉取**：通过隐藏的 `app-only` 工具按页获取 WebP 渲染图，避开 MCP 单次工具返回 1 MiB 限制，几十上百页的文档也能流畅浏览。
- **不干扰你正在编辑的文档**：Office COM 采用只读方式转换，且绝不误关你桌面上已打开的 Word / PowerPoint 窗口。

---

## 环境要求

1. **Google Antigravity 2.0** 桌面端
2. **Node.js** `>= 18`
3. **Python** `>= 3.10`，安装依赖：
   ```bash
   pip install -r requirements.txt
   ```
   > 包含 `pymupdf`、`pillow`，以及 Windows 下的 `pywin32`。
4. **文档转换引擎**（预览 Word / PPT / Excel 需要，满足任意其一即可；纯预览 PDF 无需额外软件）：
   - **Windows**：Microsoft Office / WPS Office / LibreOffice（按此优先级自动探测）
   - **macOS / Linux**：[LibreOffice](https://www.libreoffice.org/)（确保 `soffice` 在 `PATH` 中）

---

## 快速安装

### Windows (PowerShell)

```powershell
git clone https://github.com/leonlee111/antigravity-doc-preview.git "$env:USERPROFILE\.gemini\config\plugins\doc-preview"
cd "$env:USERPROFILE\.gemini\config\plugins\doc-preview"
pip install -r requirements.txt
npm install
npm run build:ui
```

### macOS / Linux

```bash
git clone https://github.com/leonlee111/antigravity-doc-preview.git ~/.gemini/config/plugins/doc-preview
cd ~/.gemini/config/plugins/doc-preview
pip install -r requirements.txt
npm install
npm run build:ui
```

> Antigravity 2.0 会自动发现 `~/.gemini/config/plugins/doc-preview`，**无需手动修改 `config.json`**。安装完成后新开一轮对话（或在 Customizations 页面刷新插件）即可生效。

---

## 使用方法

### 1. AI 生成文档后自动弹出预览（推荐）
直接像平时一样让 Antigravity 干活即可，例如：
- `帮我把这份实验数据整理成一份带目录的 Word 报告`
- `根据这个架构图生成一份 8 页项目汇报 PPT`
- `把这份 Markdown 导出成 PDF 给我看看排版`

生成完毕后，AI 会自动调用 `preview_document`，**右侧边栏直接弹出文档预览**；让你修改后再次保存时，也会自动刷新。

### 2. 直接点击任意新/旧对话或文件树里的文档链接
插件注册了 Antigravity 官方的 `file` entrypoint（文件查看器接管）：**无论是一周前的旧对话，还是右侧文件列表，直接点击 `.docx` / `.pptx` / `.pdf` / `.xlsx` 链接**，都会自动调用本预览器秒开渲染。
- **突破 10 MiB 宿主限制（`v2.1.0`）**：Antigravity 宿主本身的 `antigravity-file://` 通道限制单文件 ≤ 10 MiB；遇到超过 10 MiB 的高清 PPT / PDF 时，插件会**自动按文件名在本地目录极速定位原文件**并无缝切换为本地 512 KB 分片直读 / PyMuPDF 逐页渲染（最高支持 100 MB 极速直读 / 300 MB 分片导入），基本感觉不到 10 MiB 限制。

### 3. 对话里直接点名预览本地文件
- `预览 F:\docs\proposal.docx`
- `帮我看看 C:\Users\me\Desktop\slides.pptx 第 5 页`
- `打开文档预览器`（打开首页和最近浏览记录）

### 3. 从侧边栏随时手动打开
点击 Antigravity 右侧边栏的 **`+`** 菜单或左侧全局导航栏中的 **「文档预览」**：
- 直接粘贴本地文档路径打开
- 直接把电脑里的 `.docx` / `.pptx` / `.pdf` / `.xlsx` 拖进窗口即可预览
- 一键点开历史记录

---

## 快捷键速查

| 快捷键 | 功能 |
| :--- | :--- |
| `←` / `PageUp` | 上一页 |
| `→` / `PageDown` / `Space`（幻灯片模式） | 下一页 |
| `Ctrl + F` / `⌘ + F` | 打开全文关键词搜索并定位高亮 |
| `+` / `-` | 放大 / 缩小页面 |
| `0` | 重置缩放至 100% |

---

## 进阶环境变量（可选）

可在 `mcp_config.json` 的 `env` 中覆盖默认配置：

| 变量名 | 说明 | 默认值 |
| :--- | :--- | :--- |
| `DOC_PREVIEW_PYTHON` | 指定运行 `doc_engine.py` 的 Python 可执行文件路径（如 Conda / venv） | `python` |
| `DOC_PREVIEW_DATA_DIR` | 自定义转换缓存、上传文件与历史记录存放目录 | `${PLUGIN_DATA}` |
| `DOC_PREVIEW_APP_HTML` | 开发调试时指定前端 HTML 路径，修改后重开面板即热更新 | `ui/dist-app.html` |

---

## 常见问题 (FAQ)

<details>
<summary><b>Q1: 极速模式和 Office 原版模式有什么区别？</b></summary>
<b>⚡ 极速模式（默认）</b>纯前端解析 <code>.docx</code> / <code>.pptx</code> / <code>.xlsx</code>，不启动本地 Office 进程，打开耗时通常仅 <b>50–200 ms</b>，非常适合日常快速阅读与审稿；<b>🎨 Office 原版模式</b>会在你点击切换时调用本机 Microsoft Office / WPS / LibreOffice 导出高保真 PDF，用于核对复杂 SmartArt、生僻字体或像素级排版（首次转换约 5–30 秒，转换后自动按文件哈希缓存，二次秒开）。PDF 始终由 PyMuPDF 毫秒级原生渲染。
</details>

<details>
<summary><b>Q2: 修改了源文件后，预览还是旧内容怎么办？</b></summary>
引擎会根据文件大小与修改时间自动失效旧缓存。你也可以点击预览器右上角的 <b>↻ 热刷新</b> 按钮，或让 AI 传 <code>force_refresh: true</code> 强制重新转换。
</details>

<details>
<summary><b>Q3: 提示找不到 fitz / win32com 怎么办？</b></summary>
请确认默认 <code>python</code> 环境中已安装依赖（<code>pip install -r requirements.txt</code>）。如果你使用的是 Anaconda 或虚拟环境，在 <code>mcp_config.json</code> 中配置 <code>env.DOC_PREVIEW_PYTHON</code> 指向对应环境的 <code>python.exe</code> 即可。
</details>

---

## 项目结构

```text
doc-preview/
├── plugin.json           # Antigravity 插件元数据清单
├── mcp_config.json       # MCP Server 启动配置
├── server.mjs            # Node.js MCP Server & App-only 工具路由
├── scripts/
│   └── doc_engine.py     # Office COM / WPS / LibreOffice 转 PDF + PyMuPDF 渲染与搜索
├── ui/
│   ├── app.ts            # MCP App 前端交互式阅读器 (@modelcontextprotocol/ext-apps)
│   └── dist-app.html     # esbuild 打包产物（构建后生成，已加入 .gitignore）
├── build-ui.mjs          # 单文件 HTML 打包脚本
├── rules/AGENTS.md       # AI 自动推送预览规则
├── assets/logo.svg       # 插件图标
├── requirements.txt      # Python 依赖清单
└── LICENSE               # MIT License
```

---

## License

本项目采用 [MIT License](LICENSE) 开源，欢迎 Star、Issue 与 PR！
