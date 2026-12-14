import * as esbuild from 'esbuild';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));

const css = `
* { box-sizing: border-box; }
html, body {
  margin: 0;
  padding: 0;
  width: 100%;
  height: 100%;
  overflow: hidden;
  font-family: var(--font-sans, system-ui, -apple-system, "Segoe UI", "Microsoft YaHei", sans-serif);
  background: var(--color-background-primary, #ffffff);
  color: var(--color-text-primary, #1f1f1f);
  font-size: 13px;
}
#app {
  width: 100%;
  height: 100%;
}

/* Type pills */
.type-pill {
  flex: 0 0 auto;
  font-size: 10px;
  font-weight: 700;
  letter-spacing: 0.4px;
  padding: 2px 6px;
  border-radius: 5px;
  color: #fff;
}
.type-pill.t-pdf { background: #dc2626; }
.type-pill.t-word { background: #2563eb; }
.type-pill.t-ppt { background: #ea580c; }
.type-pill.t-excel { background: #16a34a; }
.type-pill.t-unknown { background: #64748b; }

/* Buttons & inputs */
.btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 5px;
  padding: 6px 12px;
  font-size: 12.5px;
  font-weight: 500;
  border-radius: 8px;
  border: 1px solid var(--color-border-primary, rgba(128,128,128,0.28));
  background: var(--color-background-secondary, rgba(128,128,128,0.08));
  color: var(--color-text-primary, #1f1f1f);
  cursor: pointer;
  white-space: nowrap;
}
.btn:hover { opacity: 0.88; }
.btn-primary {
  background: #2563eb;
  border-color: #2563eb;
  color: #fff;
}
.icon-btn {
  border: none;
  background: transparent;
  color: var(--color-text-secondary, #777);
  cursor: pointer;
  padding: 4px 6px;
  border-radius: 6px;
}
.icon-btn:hover {
  background: var(--color-background-secondary, rgba(128,128,128,0.14));
  color: var(--color-text-primary, #111);
}

/* Viewer Layout */
.viewer-shell {
  display: flex;
  flex-direction: column;
  width: 100%;
  height: 100vh;
}
.toolbar {
  flex: 0 0 auto;
  display: flex;
  align-items: center;
  justify-content: space-between;
  flex-wrap: wrap;
  gap: 6px 10px;
  padding: 6px 10px;
  border-bottom: 1px solid var(--color-border-primary, rgba(128,128,128,0.2));
  background: var(--color-background-primary, #fff);
  z-index: 10;
}
.tb-left, .tb-center, .tb-right {
  display: flex;
  align-items: center;
  gap: 4px;
  min-width: 0;
}
.tb-left {
  flex: 1 1 160px;
  overflow: hidden;
}
.doc-name {
  font-weight: 600;
  font-size: 12.5px;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}
.tb-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-width: 26px;
  height: 26px;
  padding: 0 6px;
  border-radius: 6px;
  border: 1px solid transparent;
  background: transparent;
  color: var(--color-text-primary, #222);
  font-size: 12px;
  cursor: pointer;
  user-select: none;
}
.tb-btn:hover {
  background: var(--color-background-secondary, rgba(128,128,128,0.14));
}
.tb-btn.active {
  background: rgba(37, 99, 235, 0.16);
  color: #2563eb;
  border-color: rgba(37, 99, 235, 0.35);
  font-weight: 600;
}
.tb-sep {
  width: 1px;
  height: 16px;
  background: var(--color-border-primary, rgba(128,128,128,0.25));
  margin: 0 2px;
}
.page-jump {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  font-size: 12px;
  color: var(--color-text-secondary, #666);
}
.page-jump input {
  width: 44px;
  height: 24px;
  text-align: center;
  font-size: 12px;
  border-radius: 5px;
  border: 1px solid var(--color-border-primary, rgba(128,128,128,0.3));
  background: var(--color-background-secondary, rgba(128,128,128,0.08));
  color: var(--color-text-primary, #111);
}
.zoom-val {
  min-width: 42px;
  text-align: center;
  font-size: 11.5px;
  font-variant-numeric: tabular-nums;
  cursor: pointer;
  color: var(--color-text-secondary, #555);
}
.seg {
  display: inline-flex;
  padding: 2px;
  border-radius: 7px;
  background: var(--color-background-secondary, rgba(128,128,128,0.12));
}
.seg-btn {
  border: none;
  background: transparent;
  color: var(--color-text-secondary, #666);
  font-size: 11.5px;
  padding: 3px 8px;
  border-radius: 5px;
  cursor: pointer;
}
.seg-btn.active {
  background: var(--color-background-primary, #fff);
  color: var(--color-text-primary, #111);
  font-weight: 600;
  box-shadow: 0 1px 2px rgba(0,0,0,0.12);
}

/* Search Bar */
.search-bar {
  flex: 0 0 auto;
  padding: 6px 10px;
  border-bottom: 1px solid var(--color-border-primary, rgba(128,128,128,0.2));
  background: var(--color-background-secondary, rgba(128,128,128,0.06));
}
.search-form {
  display: flex;
  align-items: center;
  gap: 6px;
}
.search-form input {
  flex: 1 1 auto;
  padding: 5px 9px;
  border-radius: 6px;
  border: 1px solid var(--color-border-primary, rgba(128,128,128,0.3));
  background: var(--color-background-primary, #fff);
  color: var(--color-text-primary, #111);
  font-size: 12.5px;
  outline: none;
}
.search-form input:focus { border-color: #2563eb; }
.search-stat {
  font-size: 11.5px;
  color: var(--color-text-secondary, #666);
  white-space: nowrap;
}

/* Body: Sidebar + Stage */
.viewer-body {
  flex: 1 1 auto;
  display: flex;
  min-height: 0;
  overflow: hidden;
}
.sidebar {
  flex: 0 0 216px;
  display: flex;
  flex-direction: column;
  border-right: 1px solid var(--color-border-primary, rgba(128,128,128,0.2));
  background: var(--color-background-secondary, rgba(128,128,128,0.04));
  min-height: 0;
}
.side-tabs {
  flex: 0 0 auto;
  display: flex;
  border-bottom: 1px solid var(--color-border-primary, rgba(128,128,128,0.18));
  padding: 4px 6px 0;
  gap: 4px;
}
.side-tab {
  flex: 1;
  border: none;
  border-bottom: 2px solid transparent;
  background: transparent;
  color: var(--color-text-secondary, #666);
  font-size: 11.5px;
  padding: 6px 4px;
  cursor: pointer;
}
.side-tab.active {
  color: #2563eb;
  border-bottom-color: #2563eb;
  font-weight: 600;
}
.side-content {
  flex: 1 1 auto;
  overflow-y: auto;
  padding: 8px;
}
.side-empty {
  font-size: 12px;
  color: var(--color-text-tertiary, #888);
  text-align: center;
  padding: 24px 8px;
}

/* Thumbnails */
.thumb-list {
  display: flex;
  flex-direction: column;
  gap: 10px;
}
.thumb-card {
  width: 100%;
  border: 2px solid transparent;
  border-radius: 8px;
  background: var(--color-background-primary, #fff);
  padding: 6px;
  cursor: pointer;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 5px;
  box-shadow: 0 1px 3px rgba(0,0,0,0.08);
}
.thumb-card:hover { border-color: rgba(37,99,235,0.4); }
.thumb-card.active {
  border-color: #2563eb;
  background: rgba(37,99,235,0.08);
}
.thumb-box {
  width: 100%;
  background: #f8fafc;
  border-radius: 4px;
  overflow: hidden;
  display: flex;
  align-items: center;
  justify-content: center;
}
.thumb-box img {
  width: 100%;
  height: 100%;
  object-fit: contain;
  display: block;
}
.thumb-ph {
  font-size: 12px;
  color: #94a3b8;
}
.thumb-num {
  font-size: 11px;
  color: var(--color-text-secondary, #666);
}

/* TOC & Search list */
.toc-list, .search-list {
  display: flex;
  flex-direction: column;
  gap: 4px;
}
.toc-item, .search-item {
  width: 100%;
  text-align: left;
  border: none;
  border-radius: 6px;
  background: transparent;
  color: var(--color-text-primary, #222);
  padding: 6px 8px;
  cursor: pointer;
  font-size: 12px;
}
.toc-item {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 6px;
}
.toc-title {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.toc-page {
  flex: 0 0 auto;
  font-size: 11px;
  color: var(--color-text-tertiary, #888);
}
.toc-item:hover, .search-item:hover {
  background: var(--color-background-tertiary, rgba(128,128,128,0.12));
}
.toc-item.active, .search-item.active {
  background: rgba(37,99,235,0.14);
  color: #2563eb;
  font-weight: 600;
}
.search-item-head {
  display: flex;
  justify-content: space-between;
  align-items: center;
  margin-bottom: 3px;
  font-weight: 600;
  font-size: 11.5px;
}
.search-snippet {
  font-size: 11px;
  color: var(--color-text-secondary, #666);
  line-height: 1.4;
  display: -webkit-box;
  -webkit-line-clamp: 2;
  -webkit-box-orient: vertical;
  overflow: hidden;
}
.badge {
  font-size: 10px;
  padding: 1px 6px;
  border-radius: 999px;
  background: rgba(37,99,235,0.15);
  color: #2563eb;
}

/* Main Stage */
.stage-container {
  flex: 1 1 auto;
  min-width: 0;
  min-height: 0;
  position: relative;
  background: var(--color-background-tertiary, rgba(128,128,128,0.12));
  overflow: hidden;
}
.scroll-stage {
  width: 100%;
  height: 100%;
  overflow: auto;
  padding: 18px 16px 36px;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 16px;
  --page-width: 720px;
}
.page-wrapper {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 6px;
}
.page-frame {
  position: relative;
  background: #ffffff;
  border-radius: 4px;
  box-shadow: 0 2px 12px rgba(0, 0, 0, 0.14);
  overflow: hidden;
  display: flex;
  align-items: center;
  justify-content: center;
}
.scroll-frame {
  width: var(--page-width);
  max-width: none;
}
.page-img {
  width: 100%;
  height: 100%;
  display: block;
  object-fit: contain;
}
.page-footer-num {
  font-size: 11px;
  color: var(--color-text-tertiary, #888);
}
.page-loading {
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 8px;
  color: #64748b;
  font-size: 12px;
  padding: 24px;
}
.page-loading.err { color: #dc2626; }

/* Slide Stage */
.slide-stage {
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
  position: relative;
  padding: 14px 44px;
  overflow: auto;
}
.slide-canvas-wrap {
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
}
.slide-frame {
  max-width: 100%;
  max-height: 100%;
  transition: transform 0.14s ease;
}
.slide-frame .page-img {
  max-width: 100%;
  max-height: calc(100vh - 110px);
  width: auto;
  height: auto;
}
.slide-nav {
  position: absolute;
  top: 50%;
  transform: translateY(-50%);
  width: 34px;
  height: 54px;
  border-radius: 10px;
  border: 1px solid var(--color-border-primary, rgba(128,128,128,0.22));
  background: var(--color-background-primary, rgba(255,255,255,0.88));
  color: var(--color-text-primary, #111);
  font-size: 24px;
  line-height: 1;
  cursor: pointer;
  z-index: 6;
  opacity: 0.72;
  transition: opacity 0.14s ease;
}
.slide-nav:hover { opacity: 1; }
.slide-nav.prev { left: 6px; }
.slide-nav.next { right: 6px; }

/* Search Highlights */
.hl-layer {
  position: absolute;
  inset: 0;
  pointer-events: none;
}
.hl-rect {
  position: absolute;
  background: rgba(250, 204, 21, 0.42);
  border: 1px solid rgba(234, 179, 8, 0.85);
  border-radius: 2px;
}

/* Statusbar */
.statusbar {
  flex: 0 0 auto;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  padding: 4px 10px;
  font-size: 11px;
  color: var(--color-text-tertiary, #777);
  border-top: 1px solid var(--color-border-primary, rgba(128,128,128,0.18));
  background: var(--color-background-primary, #fff);
}
.status-item {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.status-right {
  flex: 0 0 auto;
  display: flex;
  gap: 6px;
}

/* Home View */
.home-shell {
  width: 100%;
  height: 100vh;
  overflow-y: auto;
  padding: 20px;
  display: flex;
  flex-direction: column;
  gap: 18px;
  max-width: 780px;
  margin: 0 auto;
}
.home-hero {
  display: flex;
  flex-direction: column;
  gap: 14px;
}
.home-title-row {
  display: flex;
  align-items: center;
  gap: 12px;
}
.home-logo {
  font-size: 28px;
  width: 46px;
  height: 46px;
  border-radius: 12px;
  background: linear-gradient(135deg, #3b82f6, #6366f1);
  display: flex;
  align-items: center;
  justify-content: center;
}
.home-title {
  margin: 0;
  font-size: 18px;
  font-weight: 700;
}
.home-sub {
  font-size: 12px;
  color: var(--color-text-secondary, #666);
  margin-top: 2px;
}
.open-form {
  display: flex;
  gap: 8px;
}
.open-form input {
  flex: 1 1 auto;
  padding: 8px 11px;
  border-radius: 8px;
  border: 1px solid var(--color-border-primary, rgba(128,128,128,0.3));
  background: var(--color-background-secondary, rgba(128,128,128,0.06));
  color: var(--color-text-primary, #111);
  font-size: 12.5px;
  outline: none;
}
.open-form input:focus { border-color: #2563eb; }
.drop-zone {
  padding: 18px;
  border-radius: 12px;
  border: 1.5px dashed var(--color-border-primary, rgba(128,128,128,0.38));
  background: var(--color-background-secondary, rgba(128,128,128,0.04));
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 4px;
  text-align: center;
}
.drop-zone-icon { font-size: 20px; }
.drop-zone-text {
  font-size: 12.5px;
  color: var(--color-text-secondary, #666);
}
.section-head {
  font-size: 12.5px;
  font-weight: 600;
  color: var(--color-text-secondary, #666);
  margin-bottom: 8px;
}
.recent-list {
  display: flex;
  flex-direction: column;
  gap: 6px;
}
.recent-item {
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 9px 11px;
  border-radius: 10px;
  border: 1px solid var(--color-border-primary, rgba(128,128,128,0.2));
  background: var(--color-background-secondary, rgba(128,128,128,0.05));
  cursor: pointer;
  transition: border-color 0.12s ease;
}
.recent-item:hover { border-color: #2563eb; }
.recent-item.missing { opacity: 0.55; }
.recent-info {
  flex: 1 1 auto;
  min-width: 0;
}
.recent-name {
  font-weight: 600;
  font-size: 13px;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}
.recent-sub {
  font-size: 11px;
  color: var(--color-text-tertiary, #888);
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
  margin-top: 2px;
}
.recent-meta {
  flex: 0 0 auto;
  display: flex;
  gap: 8px;
  font-size: 11px;
  color: var(--color-text-secondary, #666);
}
.empty-hint {
  font-size: 12.5px;
  line-height: 1.7;
  color: var(--color-text-secondary, #666);
  padding: 16px;
  border-radius: 10px;
  background: var(--color-background-secondary, rgba(128,128,128,0.06));
}
.empty-hint code {
  padding: 1px 5px;
  border-radius: 4px;
  background: var(--color-background-tertiary, rgba(128,128,128,0.16));
}

/* Error & Loading */
.err-box {
  margin-top: 24px;
  padding: 18px;
  border-radius: 12px;
  border: 1px solid rgba(220, 38, 38, 0.35);
  background: rgba(220, 38, 38, 0.06);
  display: flex;
  flex-direction: column;
  gap: 10px;
}
.err-title { font-size: 15px; font-weight: 700; color: #dc2626; }
.err-msg { font-size: 12.5px; line-height: 1.5; word-break: break-word; }
.err-path { font-size: 11.5px; color: var(--color-text-secondary, #666); word-break: break-all; }
.err-actions { display: flex; gap: 8px; }

.center-loading {
  width: 100%;
  height: 100vh;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 10px;
  color: var(--color-text-secondary, #666);
  padding: 20px;
  text-align: center;
}
.sub-path {
  font-size: 11px;
  color: var(--color-text-tertiary, #888);
  max-width: 90%;
  word-break: break-all;
}

.spinner {
  width: 26px;
  height: 26px;
  border: 3px solid rgba(37, 99, 235, 0.2);
  border-top-color: #2563eb;
  border-radius: 50%;
  animation: spin 0.8s linear infinite;
}
.spinner.small { width: 18px; height: 18px; border-width: 2px; }
@keyframes spin { to { transform: rotate(360deg); } }

/* Busy & Drop overlays */
.busy-overlay {
  position: fixed;
  inset: 0;
  z-index: 60;
  background: rgba(0,0,0,0.35);
  backdrop-filter: blur(2px);
  display: none;
  align-items: center;
  justify-content: center;
}
.busy-overlay.visible { display: flex; }
.busy-card {
  padding: 18px 24px;
  border-radius: 12px;
  background: var(--color-background-primary, #fff);
  border: 1px solid var(--color-border-primary, rgba(128,128,128,0.25));
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 10px;
  max-width: 360px;
  text-align: center;
}
.busy-text {
  font-size: 12.5px;
  white-space: pre-line;
  word-break: break-all;
}

.global-drop-hint {
  position: fixed;
  inset: 10px;
  z-index: 70;
  display: none;
  align-items: center;
  justify-content: center;
  border: 2px dashed #2563eb;
  border-radius: 14px;
  background: rgba(37, 99, 235, 0.14);
  backdrop-filter: blur(3px);
  font-size: 14px;
  font-weight: 600;
  color: #2563eb;
  pointer-events: none;
}
.global-drop-hint.visible { display: flex; }

.toast {
  position: fixed;
  left: 50%;
  bottom: 18px;
  transform: translateX(-50%) translateY(14px);
  opacity: 0;
  pointer-events: none;
  z-index: 90;
  padding: 7px 14px;
  border-radius: 999px;
  background: rgba(20, 20, 24, 0.9);
  color: #fff;
  font-size: 12px;
  transition: opacity 0.16s ease, transform 0.16s ease;
}
.toast.show { opacity: 1; transform: translateX(-50%) translateY(0); }
.toast.err { background: #dc2626; }

/* v2.0 Instant Renderer Styles */
.hidden { display: none !important; }
.ver-tag {
  font-size: 11px;
  font-weight: 600;
  padding: 2px 7px;
  border-radius: 999px;
  background: rgba(16, 185, 129, 0.16);
  color: #059669;
  vertical-align: middle;
}
.engine-chip {
  flex: 0 0 auto;
  font-size: 10.5px;
  font-weight: 600;
  padding: 2px 7px;
  border-radius: 999px;
  white-space: nowrap;
}
.engine-chip.instant {
  background: rgba(16, 185, 129, 0.15);
  color: #059669;
}
.engine-chip.office {
  background: rgba(99, 102, 241, 0.16);
  color: #4f46e5;
}
.tb-btn.office-switch {
  border: 1px solid rgba(99, 102, 241, 0.35);
  background: rgba(99, 102, 241, 0.08);
  color: #4f46e5;
  font-weight: 500;
  padding: 0 8px;
}
.tb-btn.office-switch:hover {
  background: rgba(99, 102, 241, 0.18);
}
.tb-btn.instant-switch {
  border: 1px solid rgba(16, 185, 129, 0.4);
  background: rgba(16, 185, 129, 0.1);
  color: #059669;
  font-weight: 500;
  padding: 0 8px;
}

.instant-container {
  display: flex;
  flex-direction: column;
}
.instant-stage {
  width: 100%;
  height: 100%;
  overflow: auto;
  position: relative;
}
.instant-stage.instant-ppt {
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 12px 44px;
}
.instant-stage.instant-ppt.ppt-stage-list {
  align-items: flex-start;
  padding: 14px 16px 32px;
}
.pptx-mount.pptx-mode-list {
  width: 100%;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 14px;
  padding: 8px 0 28px;
}
.pptx-mount.pptx-mode-slide {
  display: flex;
  align-items: center;
  justify-content: center;
}
.pptx-mount .pptx-preview-wrapper {
  background: transparent !important;
  overflow: visible !important;
}
.pptx-mount .pptx-preview-slide-wrapper {
  background: #ffffff;
  border-radius: 6px;
  box-shadow: 0 3px 16px rgba(0, 0, 0, 0.16);
  margin: 0 auto 14px;
}
.pptx-mount.pptx-mode-slide .pptx-preview-slide-wrapper {
  margin-bottom: 0;
}

/* Instant DOCX */
.instant-stage.instant-word {
  padding: 14px 12px 36px;
}
.docx-mount .docx-wrapper {
  background: transparent !important;
  padding: 0 !important;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 16px;
}
.docx-mount section.docx-instant {
  background: #ffffff !important;
  color: #111111 !important;
  box-shadow: 0 2px 14px rgba(0, 0, 0, 0.14) !important;
  border-radius: 4px;
  margin: 0 !important;
}

/* Instant Excel */
.sheet-bar {
  flex: 0 0 auto;
  display: flex;
  gap: 4px;
  padding: 5px 10px 0;
  overflow-x: auto;
  border-bottom: 1px solid var(--color-border-primary, rgba(128,128,128,0.2));
  background: var(--color-background-secondary, rgba(128,128,128,0.05));
}
.sheet-tab {
  flex: 0 0 auto;
  border: 1px solid var(--color-border-primary, rgba(128,128,128,0.22));
  border-bottom: none;
  border-radius: 6px 6px 0 0;
  background: transparent;
  color: var(--color-text-secondary, #666);
  padding: 5px 12px;
  font-size: 12px;
  cursor: pointer;
}
.sheet-tab.active {
  background: var(--color-background-primary, #fff);
  color: #16a34a;
  font-weight: 600;
}
.instant-stage.instant-excel {
  background: var(--color-background-primary, #fff);
  padding: 12px;
}
.xlsx-sheet-wrap table {
  border-collapse: collapse;
  font-size: 12.5px;
  background: #ffffff;
  color: #111827;
  min-width: 100%;
}
.xlsx-sheet-wrap td, .xlsx-sheet-wrap th {
  border: 1px solid #d1d5db;
  padding: 5px 9px;
  white-space: pre-wrap;
  vertical-align: middle;
}
.xlsx-sheet-wrap tr:first-child td {
  background: #f3f4f6;
  font-weight: 600;
}
.xlsx-sheet-wrap td.xlsx-hit, .xlsx-sheet-wrap th.xlsx-hit {
  background: #fef08a !important;
  outline: 2px solid #eab308;
}

mark.dom-hl {
  background: #fde047;
  color: #111;
  padding: 0 1px;
  border-radius: 2px;
}

.large-box {
  margin-top: 12px;
  padding: 18px;
  border-radius: 12px;
  border: 1px solid rgba(37, 99, 235, 0.3);
  background: rgba(37, 99, 235, 0.04);
  display: flex;
  flex-direction: column;
  gap: 10px;
}
.large-title {
  font-size: 15px;
  font-weight: 700;
  color: #2563eb;
}
.large-sub {
  font-size: 12px;
  line-height: 1.5;
  color: var(--color-text-secondary, #666);
}
`;

const result = await esbuild.build({
  entryPoints: [path.join(__dirname, 'ui', 'app.ts')],
  bundle: true,
  minify: true,
  format: 'iife',
  target: ['es2020'],
  write: false,
});

const js = result.outputFiles[0].text.replace(/<\/script/gi, '<\\/script');
const html = `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>文档预览器</title>
<style>${css}</style>
</head>
<body>
<div id="app"><div class="center-loading"><div class="spinner"></div><div>正在启动文档预览器...</div></div></div>
<script>${js}</script>
</body>
</html>`;

const outPath = path.join(__dirname, 'ui', 'dist-app.html');
fs.writeFileSync(outPath, html, 'utf8');
console.log(`Built ${outPath} (${(Buffer.byteLength(html) / 1024).toFixed(1)} KB)`);
