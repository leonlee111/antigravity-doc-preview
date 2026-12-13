import { renderAsync as renderDocxAsync } from 'docx-preview';
import { init as initPptxPreview, type PPTXPreviewer } from 'pptx-preview';
import * as XLSX from 'xlsx';

export interface InstantSource {
  fileName: string;
  ext: string;
  fileType: 'word' | 'ppt' | 'excel';
  sizeBytes: number;
  arrayBuffer: ArrayBuffer;
  base64Data?: string;
  filePath?: string;
  opaqueFile?: { name: string; resourceUri: string };
  elapsedMs: number;
}

export function base64ToArrayBuffer(b64: string): ArrayBuffer {
  const bin = atob(b64);
  const len = bin.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) {
    bytes[i] = bin.charCodeAt(i);
  }
  return bytes.buffer;
}

export function arrayBufferToBase64(buf: ArrayBuffer): string {
  const bytes = new Uint8Array(buf);
  let bin = '';
  const step = 0x8000;
  for (let i = 0; i < bytes.length; i += step) {
    bin += String.fromCharCode(...bytes.subarray(i, i + step));
  }
  return btoa(bin);
}

export function isInstantExt(ext: string): boolean {
  return ['.docx', '.pptx', '.xlsx', '.xls', '.xlsm'].includes(ext.toLowerCase());
}

export interface PptxController {
  destroy(): void;
  slideCount: number;
  getCurrentPage(): number;
  goToPage(page1Based: number): void;
  next(): void;
  prev(): void;
  setMode(mode: 'slide' | 'list'): Promise<void>;
  getMode(): 'slide' | 'list';
  resize(): Promise<void>;
  getSlideText(page1Based: number): string;
}

export async function mountInstantPptx(
  hostEl: HTMLElement,
  buffer: ArrayBuffer,
  initialMode: 'slide' | 'list',
  onPageChange: (page: number, total: number) => void,
): Promise<PptxController> {
  let mode: 'slide' | 'list' = initialMode;
  let previewer: PPTXPreviewer | null = null;
  let currentPage = 1;
  let slideCount = 1;

  const computeDimensions = () => {
    const rect = hostEl.getBoundingClientRect();
    const availW = Math.max(320, Math.floor(rect.width - 28));
    const availH = Math.max(220, Math.floor(rect.height - 28));
    if (mode === 'list') {
      const w = Math.min(960, availW);
      const h = Math.round((w * 9) / 16);
      return { width: w, height: h };
    }
    // Fit 16:9 slide neatly inside viewport (pptx-preview automatically preserves actual slide aspect)
    const targetW = Math.min(availW, Math.floor((availH * 16) / 9));
    const targetH = Math.min(availH, Math.floor((targetW * 9) / 16));
    return { width: Math.max(320, targetW), height: Math.max(200, targetH) };
  };

  const mount = async (targetPage = 1) => {
    if (previewer) {
      try {
        previewer.destroy();
      } catch {
        // ignore
      }
      previewer = null;
    }
    hostEl.innerHTML = '';
    const inner = document.createElement('div');
    inner.className = `pptx-mount pptx-mode-${mode}`;
    hostEl.appendChild(inner);

    const { width, height } = computeDimensions();
    previewer = initPptxPreview(inner, { width, height, mode });
    // Pass a fresh slice so repeated re-mounts never hit detached buffers
    await previewer.preview(buffer.slice(0));
    slideCount = Math.max(1, previewer.slideCount || 1);
    currentPage = Math.max(1, Math.min(slideCount, targetPage));
    if (mode === 'slide' && currentPage > 1) {
      previewer.renderSingleSlide(currentPage - 1);
    }
    // Hide library's built-in duplicate nav buttons when in slide mode; we provide unified toolbar + keyboard
    inner.querySelectorAll<HTMLElement>('.pptx-preview-wrapper > button, .pptx-preview-pagination').forEach((el) => {
      el.style.display = 'none';
    });
    onPageChange(currentPage, slideCount);
  };

  await mount(1);

  return {
    destroy() {
      if (previewer) {
        try {
          previewer.destroy();
        } catch {
          // ignore
        }
        previewer = null;
      }
      hostEl.innerHTML = '';
    },
    get slideCount() {
      return slideCount;
    },
    getCurrentPage() {
      return currentPage;
    },
    goToPage(page1Based: number) {
      const clamped = Math.max(1, Math.min(slideCount, page1Based));
      currentPage = clamped;
      if (mode === 'slide' && previewer) {
        previewer.renderSingleSlide(clamped - 1);
      } else {
        const slides = hostEl.querySelectorAll<HTMLElement>('.pptx-preview-slide-wrapper');
        slides[clamped - 1]?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
      onPageChange(currentPage, slideCount);
    },
    next() {
      this.goToPage(currentPage + 1);
    },
    prev() {
      this.goToPage(currentPage - 1);
    },
    async setMode(nextMode: 'slide' | 'list') {
      if (nextMode === mode) return;
      mode = nextMode;
      await mount(currentPage);
    },
    getMode() {
      return mode;
    },
    async resize() {
      await mount(currentPage);
    },
    getSlideText(page1Based: number): string {
      if (mode === 'slide') {
        return (hostEl.innerText || '').trim();
      }
      const slides = hostEl.querySelectorAll<HTMLElement>('.pptx-preview-slide-wrapper');
      return (slides[page1Based - 1]?.innerText || hostEl.innerText || '').trim();
    },
  };
}

export async function mountInstantDocx(
  hostEl: HTMLElement,
  buffer: ArrayBuffer,
): Promise<{ pageCount: number }> {
  hostEl.innerHTML = '';
  const bodyWrap = document.createElement('div');
  bodyWrap.className = 'docx-mount';
  hostEl.appendChild(bodyWrap);

  await renderDocxAsync(buffer.slice(0), bodyWrap, undefined, {
    className: 'docx-instant',
    inWrapper: true,
    ignoreWidth: false,
    ignoreHeight: false,
    ignoreFonts: false,
    breakPages: true,
    ignoreLastRenderedPageBreak: false,
    experimental: false,
    trimXmlDeclaration: true,
    useBase64URL: true,
    renderHeaders: true,
    renderFooters: true,
    renderFootnotes: true,
    renderEndnotes: true,
  });

  const sections = bodyWrap.querySelectorAll('section.docx-instant');
  return { pageCount: Math.max(1, sections.length) };
}

export interface ExcelController {
  sheetNames: string[];
  activeSheet: number;
  selectSheet(idx: number): void;
  filterText(query: string): number;
  getCurrentText(): string;
}

export function mountInstantExcel(
  hostEl: HTMLElement,
  buffer: ArrayBuffer,
  onSheetChange: (idx: number, names: string[]) => void,
): ExcelController {
  const wb = XLSX.read(buffer.slice(0), { type: 'array' });
  const sheetNames = wb.SheetNames.length > 0 ? wb.SheetNames : ['Sheet1'];
  let activeSheet = 0;

  const renderSheet = (idx: number) => {
    activeSheet = Math.max(0, Math.min(sheetNames.length - 1, idx));
    const ws = wb.Sheets[sheetNames[activeSheet]];
    const html = ws ? XLSX.utils.sheet_to_html(ws, { editable: false }) : '<p>空工作表</p>';
    hostEl.innerHTML = `<div class="xlsx-sheet-wrap">${html}</div>`;
    onSheetChange(activeSheet, sheetNames);
  };

  renderSheet(0);

  return {
    sheetNames,
    get activeSheet() {
      return activeSheet;
    },
    selectSheet(idx: number) {
      renderSheet(idx);
    },
    filterText(query: string): number {
      const q = query.trim().toLowerCase();
      let hits = 0;
      hostEl.querySelectorAll<HTMLElement>('td, th').forEach((cell) => {
        cell.classList.remove('xlsx-hit');
        if (q && (cell.textContent || '').toLowerCase().includes(q)) {
          cell.classList.add('xlsx-hit');
          hits++;
        }
      });
      if (hits > 0) {
        hostEl.querySelector<HTMLElement>('.xlsx-hit')?.scrollIntoView({ behavior: 'smooth', block: 'center' });
      }
      return hits;
    },
    getCurrentText(): string {
      const ws = wb.Sheets[sheetNames[activeSheet]];
      return ws ? XLSX.utils.sheet_to_csv(ws) : '';
    },
  };
}

/** Simple DOM keyword highlighter for instant DOCX / PPTX views */
export function highlightDomMatches(container: HTMLElement, query: string): number {
  // Remove previous highlights
  container.querySelectorAll('mark.dom-hl').forEach((m) => {
    const parent = m.parentNode;
    if (parent) {
      parent.replaceChild(document.createTextNode(m.textContent || ''), m);
      parent.normalize();
    }
  });
  const q = query.trim();
  if (!q) return 0;

  const qLow = q.toLowerCase();
  const walker = document.createTreeWalker(container, NodeFilter.SHOW_TEXT);
  const nodes: Text[] = [];
  let n: Node | null;
  while ((n = walker.nextNode())) {
    if (n.nodeValue && n.nodeValue.toLowerCase().includes(qLow)) {
      const p = n.parentElement;
      if (p && !['SCRIPT', 'STYLE'].includes(p.tagName)) {
        nodes.push(n as Text);
      }
    }
  }

  let total = 0;
  for (const textNode of nodes) {
    const val = textNode.nodeValue || '';
    const low = val.toLowerCase();
    const frag = document.createDocumentFragment();
    let lastIdx = 0;
    let idx = low.indexOf(qLow, lastIdx);
    while (idx >= 0) {
      if (idx > lastIdx) frag.appendChild(document.createTextNode(val.slice(lastIdx, idx)));
      const mark = document.createElement('mark');
      mark.className = 'dom-hl';
      mark.textContent = val.slice(idx, idx + q.length);
      frag.appendChild(mark);
      total++;
      lastIdx = idx + q.length;
      idx = low.indexOf(qLow, lastIdx);
    }
    if (lastIdx < val.length) frag.appendChild(document.createTextNode(val.slice(lastIdx)));
    textNode.parentNode?.replaceChild(frag, textNode);
  }

  container.querySelector<HTMLElement>('mark.dom-hl')?.scrollIntoView({ behavior: 'smooth', block: 'center' });
  return total;
}
