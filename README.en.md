<div align="center">

<img src="assets/logo.svg" width="96" height="96" alt="Antigravity Doc Preview Logo" />

# Antigravity Doc Preview

**High-fidelity Word, PowerPoint, PDF & Excel preview inside Google Antigravity 2.0's side pane — built as an MCP App.**

[![Platform](https://img.shields.io/badge/Antigravity-2.0%20MCP%20App-3b82f6?style=flat-square)](#)
[![Formats](https://img.shields.io/badge/Formats-DOCX%20%7C%20PPTX%20%7C%20PDF%20%7C%20XLSX-10b981?style=flat-square)](#features)
[![Node.js](https://img.shields.io/badge/Node.js-%E2%89%A518-339933?style=flat-square&logo=node.js&logoColor=white)](#prerequisites)
[![Python](https://img.shields.io/badge/Python-%E2%89%A53.10-3776ab?style=flat-square&logo=python&logoColor=white)](#prerequisites)
[![License: MIT](https://img.shields.io/badge/License-MIT-f59e0b?style=flat-square)](LICENSE)

[简体中文](README.md) · [English](README.en.md)

</div>

---

## Overview

When **Google Antigravity 2.0** generates or edits a `.docx` report, `.pptx` presentation, `.pdf` manual, or `.xlsx` spreadsheet, **Antigravity Doc Preview** automatically opens a high-fidelity preview right in Antigravity's **Auxiliary Side Pane** (and global sidebar) — no context switching required.

Built on the open **MCP Apps (`@modelcontextprotocol/ext-apps`)** specification.

## Features

- **⚡ v2.0 Sub-Second Instant Preview (Default)**: Renders `.pptx` (`pptx-preview`), `.docx` (`docx-preview`), and `.xlsx` (`SheetJS`) directly in-browser in **< 200 ms** with zero Office startup delay and selectable text.
- **🎨 One-Click Office Fidelity Mode**: Need pixel-perfect verification for complex SmartArt, equations, or custom fonts? Click **Office 原版** in the toolbar anytime to switch to Microsoft Office COM → WPS COM → LibreOffice PDF rendering with hash caching.
- **Native File Link Interception (`type: "file"` entrypoint) + Automatic >10 MiB Relay (`v2.1.0`)**: Replaces Antigravity's built-in file viewer for `.docx`/`.doc`/`.pptx`/`.ppt`/`.pdf`/`.xlsx`/`.xls` in both new and old conversations. When a clicked file exceeds Antigravity's 10 MiB `antigravity-file://` limit, the plugin automatically locates the local file and seamlessly relays it via 512 KB chunked streaming or PyMuPDF page-on-demand rendering (up to 100 MB instant / 300 MB chunked).
- **Smart Hash Caching**: Caches converted PDFs and rendered WebP pages by file path, size, and mtime for instant re-opening.
- **Dual View Modes**:
  - **Continuous Scroll** (default for Word / PDF) with IntersectionObserver lazy loading.
  - **Slide Deck Mode** (default for PowerPoint) with centered fit, adjacent-slide prefetching, and keyboard navigation.
- **Thumbnails & Document Outline (TOC)**: Extracts Word heading bookmarks, PowerPoint slide titles, and PDF outlines automatically.
- **Full-Text Search with Visual Highlights**: Press `Ctrl+F` (`⌘+F`) to search across all pages with bounding-box highlights overlaid directly on rendered pages.
- **Productivity Actions**: Copy current page text, HD rendering toggle, hot-reload after agent edits, open in system default app, reveal in file explorer, drag-and-drop file preview, and recent history.
- **Auto-Preview Agent Rule**: Ships with `rules/AGENTS.md` so Antigravity automatically pushes newly created or updated documents to the side pane.

## Prerequisites

- **Google Antigravity 2.0**
- **Node.js** `>= 18`
- **Python** `>= 3.10` with `pip install -r requirements.txt` (`pymupdf`, `pillow`, and `pywin32` on Windows)
- For Office formats (`.docx`/`.pptx`/`.xlsx`): **Microsoft Office**, **WPS Office**, or **LibreOffice** installed locally.

## Quick Install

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

Antigravity 2.0 automatically discovers `~/.gemini/config/plugins/doc-preview` without editing `config.json`.

## Usage

- **Automatic**: Ask Antigravity to generate or update any Word, PowerPoint, PDF, or Excel file — it will automatically appear in the side pane.
- **On-Demand**: Ask `"Preview /path/to/slides.pptx"` or `"Open the document previewer"`.
- **Manual**: Click the **`+`** button in the side pane (or the global sidebar) and choose **文档预览** to paste a path, drag-and-drop a file, or reopen a recent document.

## Keyboard Shortcuts

| Shortcut | Action |
| :--- | :--- |
| `←` / `PageUp` | Previous page / slide |
| `→` / `PageDown` / `Space` (slide mode) | Next page / slide |
| `Ctrl+F` / `⌘+F` | Full-text search & highlight |
| `+` / `-` / `0` | Zoom in / out / reset to 100% |

## License

[MIT](LICENSE)
