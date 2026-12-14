import fs from 'node:fs';
import path from 'node:path';
import crypto from 'node:crypto';
import { execFile, spawn } from 'node:child_process';
import { promisify } from 'node:util';
import { fileURLToPath } from 'node:url';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { z } from 'zod';

const execFileAsync = promisify(execFile);
const __dirname = path.dirname(fileURLToPath(import.meta.url));

const APP_URI = 'ui://doc-preview/app.html';
const APP_MIME = 'text/html;profile=mcp-app';
const ENGINE_PY = path.join(__dirname, 'scripts', 'doc_engine.py');
const HTML_PATH = process.env.DOC_PREVIEW_APP_HTML || path.join(__dirname, 'ui', 'dist-app.html');
const PYTHON_CMD =
  process.env.DOC_PREVIEW_PYTHON || (process.platform === 'win32' ? 'python' : 'python3');

function parseDataDir() {
  const idx = process.argv.indexOf('--data-dir');
  if (idx >= 0 && process.argv[idx + 1] && !process.argv[idx + 1].includes('${PLUGIN_DATA}')) {
    return path.resolve(process.argv[idx + 1]);
  }
  return path.resolve(
    process.env.DOC_PREVIEW_DATA_DIR ||
      path.join(process.env.USERPROFILE || process.env.HOME || __dirname, '.gemini', 'doc-preview-data'),
  );
}

const DATA_DIR = parseDataDir();
const CACHE_ROOT = path.join(DATA_DIR, 'cache');
const UPLOADS_DIR = path.join(DATA_DIR, 'uploads');
const HISTORY_PATH = path.join(DATA_DIR, 'history.json');
const SETTINGS_PATH = path.join(DATA_DIR, 'settings.json');
const uploadSessions = new Map();

const SKIP_DIR_NAMES = new Set([
  'node_modules',
  '.git',
  '.svn',
  '.hg',
  '$recycle.bin',
  'system volume information',
  'windows',
  'program files',
  'program files (x86)',
  'programdata',
  'appdata',
  'perflogs',
  'recovery',
  '__pycache__',
  '.venv',
  'venv',
  'anaconda3',
  'miniconda3',
  '.cache',
  'dist',
  'build',
  'target',
]);

function loadSettings() {
  try {
    if (fs.existsSync(SETTINGS_PATH)) {
      const parsed = JSON.parse(fs.readFileSync(SETTINGS_PATH, 'utf8'));
      if (parsed && typeof parsed === 'object') {
        return {
          searchRoots: Array.isArray(parsed.searchRoots) ? parsed.searchRoots : [],
        };
      }
    }
  } catch {
    // ignore
  }
  return { searchRoots: [] };
}

function saveSettings(settings) {
  ensureDirs();
  const tmp = `${SETTINGS_PATH}.tmp`;
  fs.writeFileSync(tmp, JSON.stringify(settings, null, 2), 'utf8');
  fs.renameSync(tmp, SETTINGS_PATH);
}

function getDefaultDriveRoots() {
  if (process.platform !== 'win32') return [];
  const drives = [];
  for (const letter of ['D', 'E', 'F', 'G', 'H']) {
    const root = `${letter}:\\`;
    try {
      if (fs.existsSync(root)) drives.push(root);
    } catch {
      // ignore
    }
  }
  return drives;
}

function findLocalFilesByName(targetName, { timeBudgetMs = 1800, maxMatches = 12 } = {}) {
  const cleanName = path.basename(String(targetName || '').trim());
  if (!cleanName) return [];
  const targetLow = cleanName.toLowerCase();
  const dataDirLow = path.resolve(DATA_DIR).toLowerCase();
  const deadline = Date.now() + timeBudgetMs;

  const seenDirs = new Set();
  const seenFiles = new Set();
  const matches = [];
  let firstHitDeadline = null;

  const queue = [];
  const enqueue = (dirPath, maxDepth) => {
    if (!dirPath) return;
    let resolved;
    try {
      resolved = path.resolve(dirPath);
    } catch {
      return;
    }
    const low = resolved.toLowerCase();
    if (seenDirs.has(low)) return;
    if (low === dataDirLow || low.startsWith(dataDirLow + path.sep)) return;
    try {
      if (!fs.existsSync(resolved) || !fs.statSync(resolved).isDirectory()) return;
    } catch {
      return;
    }
    seenDirs.add(low);
    queue.push({ dir: resolved, depth: 0, maxDepth });
  };

  // Priority 1: User-configured search roots
  const settings = loadSettings();
  for (const r of settings.searchRoots) enqueue(r, 5);

  // Priority 2: Parent & grandparent folders of recently opened documents
  for (const h of loadHistory()) {
    if (!h?.filePath) continue;
    const parent = path.dirname(h.filePath);
    enqueue(parent, 2);
    enqueue(path.dirname(parent), 3);
  }

  // Priority 3: Current working directory and its parent
  enqueue(process.cwd(), 4);
  enqueue(path.dirname(process.cwd()), 3);

  // Priority 4: Common user folders
  const home = process.env.USERPROFILE || process.env.HOME || '';
  if (home) {
    for (const sub of ['Desktop', 'Documents', 'Downloads']) {
      enqueue(path.join(home, sub), 4);
    }
  }

  // Priority 5: Non-system drives on Windows (shallow BFS up to depth 4)
  for (const drv of getDefaultDriveRoots()) {
    enqueue(drv, 4);
  }

  let head = 0;
  while (head < queue.length && Date.now() < deadline && matches.length < maxMatches) {
    if (firstHitDeadline && Date.now() >= firstHitDeadline) break;
    const { dir, depth, maxDepth } = queue[head++];
    let entries;
    try {
      entries = fs.readdirSync(dir, { withFileTypes: true });
    } catch {
      continue;
    }

    for (const ent of entries) {
      if (Date.now() >= deadline) break;
      if (firstHitDeadline && Date.now() >= firstHitDeadline) break;
      const nameLow = ent.name.toLowerCase();
      const fullPath = path.join(dir, ent.name);

      if (ent.isFile()) {
        if (nameLow === targetLow) {
          const fpLow = fullPath.toLowerCase();
          if (!seenFiles.has(fpLow)) {
            seenFiles.add(fpLow);
            try {
              const st = fs.statSync(fullPath);
              matches.push({
                filePath: fullPath,
                fileName: ent.name,
                ext: path.extname(ent.name).toLowerCase(),
                sizeBytes: st.size,
                mtimeMs: Math.round(st.mtimeMs),
              });
              if (!firstHitDeadline) {
                firstHitDeadline = Date.now() + 250;
              }
            } catch {
              // ignore
            }
          }
        }
      } else if (ent.isDirectory() && depth < maxDepth) {
        if (SKIP_DIR_NAMES.has(nameLow) || ent.name.startsWith('.')) continue;
        const low = fullPath.toLowerCase();
        if (seenDirs.has(low) || low === dataDirLow || low.startsWith(dataDirLow + path.sep)) continue;
        seenDirs.add(low);
        queue.push({ dir: fullPath, depth: depth + 1, maxDepth });
      }
    }
  }

  matches.sort((a, b) => (b.mtimeMs || 0) - (a.mtimeMs || 0));
  return matches;
}

const SUPPORTED_EXTS = new Set([
  '.pdf',
  '.docx',
  '.doc',
  '.rtf',
  '.odt',
  '.pptx',
  '.ppt',
  '.odp',
  '.xlsx',
  '.xls',
  '.xlsm',
  '.ods',
]);

const INSTANT_EXTS = new Set(['.docx', '.pptx', '.xlsx', '.xls', '.xlsm']);
const CHUNK_SIZE = 512 * 1024; // 512 KB per app-only chunk (< 1 MiB CallToolResult limit)

function detectFileTypeByExt(ext) {
  const e = (ext || '').toLowerCase();
  if (e === '.pdf') return 'pdf';
  if (['.docx', '.doc', '.rtf', '.odt'].includes(e)) return 'word';
  if (['.pptx', '.ppt', '.odp'].includes(e)) return 'ppt';
  if (['.xlsx', '.xls', '.xlsm', '.ods'].includes(e)) return 'excel';
  return 'unknown';
}

function resolveUserPath(rawPath) {
  const cleaned = String(rawPath || '')
    .trim()
    .replace(/^["']|["']$/g, '')
    .replace(/^file:\/\/\//i, '');
  if (!cleaned) return '';
  let resolved = cleaned;
  try {
    if (cleaned.includes('%')) {
      const decoded = decodeURIComponent(cleaned);
      if (fs.existsSync(decoded)) resolved = decoded;
    }
  } catch {
    // keep cleaned
  }
  return path.resolve(resolved);
}

function inspectInstantFile(rawPath) {
  const resolved = resolveUserPath(rawPath);
  if (!resolved || !fs.existsSync(resolved) || !fs.statSync(resolved).isFile()) {
    return { ok: false, error: `文件不存在: ${resolved || rawPath}` };
  }
  const stat = fs.statSync(resolved);
  const ext = path.extname(resolved).toLowerCase();
  if (!SUPPORTED_EXTS.has(ext)) {
    return { ok: false, error: `暂不支持该格式 (${ext})` };
  }
  const fileType = detectFileTypeByExt(ext);
  const canInstant = INSTANT_EXTS.has(ext) && stat.size <= 100 * 1024 * 1024;
  const info = {
    ok: true,
    fileName: path.basename(resolved),
    filePath: resolved,
    ext,
    fileType,
    sizeBytes: stat.size,
    mtimeMs: Math.round(stat.mtimeMs),
    canInstant,
    chunkSize: CHUNK_SIZE,
    chunkCount: Math.max(1, Math.ceil(stat.size / CHUNK_SIZE)),
    defaultViewMode: fileType === 'ppt' ? 'slide' : 'scroll',
  };
  recordHistory({
    docId: `instant_${crypto.createHash('sha256').update(resolved.toLowerCase()).digest('hex').slice(0, 12)}`,
    fileName: info.fileName,
    filePath: info.filePath,
    ext: info.ext,
    fileType: info.fileType,
    pageCount: 0,
    sizeBytes: info.sizeBytes,
  });
  return info;
}

// In-memory index of prepared docs: docId -> meta
const docRegistry = new Map();
let lastOpenedDocId = null;

function ensureDirs() {
  fs.mkdirSync(CACHE_ROOT, { recursive: true });
  fs.mkdirSync(UPLOADS_DIR, { recursive: true });
}

function loadHistory() {
  try {
    if (fs.existsSync(HISTORY_PATH)) {
      const parsed = JSON.parse(fs.readFileSync(HISTORY_PATH, 'utf8'));
      if (Array.isArray(parsed)) return parsed;
    }
  } catch {
    // ignore corrupted history
  }
  return [];
}

function saveHistory(items) {
  ensureDirs();
  const tmp = `${HISTORY_PATH}.tmp`;
  fs.writeFileSync(tmp, JSON.stringify(items.slice(0, 40), null, 2), 'utf8');
  fs.renameSync(tmp, HISTORY_PATH);
}

function recordHistory(meta) {
  const history = loadHistory().filter(
    (item) => item.filePath?.toLowerCase() !== meta.filePath.toLowerCase(),
  );
  history.unshift({
    docId: meta.docId,
    fileName: meta.fileName,
    filePath: meta.filePath,
    ext: meta.ext,
    fileType: meta.fileType,
    pageCount: meta.pageCount,
    sizeBytes: meta.sizeBytes,
    openedAt: new Date().toISOString(),
  });
  saveHistory(history);
}

function loadCachedDocMeta(docId) {
  if (docRegistry.has(docId)) return docRegistry.get(docId);
  const metaPath = path.join(CACHE_ROOT, docId, 'meta.json');
  if (fs.existsSync(metaPath)) {
    try {
      const meta = JSON.parse(fs.readFileSync(metaPath, 'utf8'));
      if (meta && meta.ok && meta.pdfPath) {
        docRegistry.set(docId, meta);
        return meta;
      }
    } catch {
      // ignore
    }
  }
  return null;
}

async function runEngine(args, timeoutMs = 120000) {
  ensureDirs();
  const { stdout, stderr } = await execFileAsync(PYTHON_CMD, [ENGINE_PY, ...args], {
    timeout: timeoutMs,
    maxBuffer: 25 * 1024 * 1024,
    windowsHide: true,
    env: {
      ...process.env,
      PYTHONIOENCODING: 'utf-8',
      PYTHONUTF8: '1',
    },
  });
  const text = (stdout || '').trim();
  const lastLine = text.split(/\r?\n/).filter(Boolean).pop() || '';
  try {
    return JSON.parse(lastLine);
  } catch {
    return {
      ok: false,
      error: `引擎返回异常: ${text.slice(0, 300)} ${stderr ? `| stderr: ${stderr.slice(0, 300)}` : ''}`,
    };
  }
}

async function prepareDocument(rawPath, { force = false, displayName = null } = {}) {
  const cleaned = String(rawPath || '')
    .trim()
    .replace(/^["']|["']$/g, '')
    .replace(/^file:\/\/\//i, '');
  if (!cleaned) {
    return { ok: false, error: '请提供本地文件路径' };
  }
  let resolved = cleaned;
  try {
    if (cleaned.includes('%')) {
      const decoded = decodeURIComponent(cleaned);
      if (fs.existsSync(decoded)) resolved = decoded;
    }
  } catch {
    // keep cleaned
  }
  resolved = path.resolve(resolved);
  const res = await runEngine(['prepare', resolved, CACHE_ROOT, force ? '1' : '0'], 150000);
  if (res && res.ok) {
    if (displayName) {
      res.fileName = displayName;
    }
    docRegistry.set(res.docId, res);
    lastOpenedDocId = res.docId;
    recordHistory(res);
  }
  return res;
}

function compactDocMeta(meta) {
  return {
    docId: meta.docId,
    fileName: meta.fileName,
    filePath: meta.filePath,
    ext: meta.ext,
    fileType: meta.fileType,
    defaultViewMode: meta.defaultViewMode,
    pageCount: meta.pageCount,
    pageSizes: meta.pageSizes,
    toc: meta.toc || [],
    engine: meta.engine,
    cached: Boolean(meta.cached),
    convertedMs: meta.convertedMs,
    sizeBytes: meta.sizeBytes,
    mtimeMs: meta.mtimeMs,
  };
}

function getRecentWithStatus() {
  return loadHistory().map((item) => ({
    ...item,
    exists: Boolean(item.filePath && fs.existsSync(item.filePath)),
  }));
}

function openExternalPath(filePath, revealInFolder = false) {
  if (!filePath || !fs.existsSync(filePath)) {
    return { ok: false, error: '文件不存在' };
  }
  try {
    if (process.platform === 'win32') {
      if (revealInFolder) {
        const child = spawn('explorer.exe', ['/select,', path.resolve(filePath)], {
          detached: true,
          stdio: 'ignore',
        });
        child.unref();
      } else {
        const child = spawn('cmd.exe', ['/c', 'start', '', path.resolve(filePath)], {
          detached: true,
          stdio: 'ignore',
          windowsHide: true,
        });
        child.unref();
      }
      return { ok: true };
    }
    const opener = process.platform === 'darwin' ? 'open' : 'xdg-open';
    const child = spawn(opener, [revealInFolder ? path.dirname(filePath) : filePath], {
      detached: true,
      stdio: 'ignore',
    });
    child.unref();
    return { ok: true };
  } catch (err) {
    return { ok: false, error: String(err) };
  }
}

// ==========================================
// MCP Server setup
// ==========================================
const server = new McpServer(
  { name: 'doc-preview', version: '1.0.0' },
  { capabilities: { tools: {}, resources: {} } },
);

// 1. UI Resource
server.registerResource(
  'doc-preview-app',
  APP_URI,
  {
    description: 'High-fidelity local document previewer for Word, PowerPoint, PDF, and Excel',
    mimeType: APP_MIME,
    _meta: {
      ui: {
        prefersBorder: false,
      },
    },
  },
  async () => {
    const html = fs.readFileSync(HTML_PATH, 'utf8');
    return {
      contents: [
        {
          uri: APP_URI,
          mimeType: APP_MIME,
          text: html,
          _meta: {
            ui: {
              prefersBorder: false,
            },
          },
        },
      ],
    };
  },
);

// 2. Main Preview Tool (model-callable + aux_pane & global entrypoints)
server.registerTool(
  'preview_document',
  {
    title: '文档预览',
    description:
      '在反重力右侧边栏高保真预览本地 Word (.docx/.doc)、PPT (.pptx/.ppt)、PDF 或 Excel (.xlsx/.xls) 文档。传入绝对路径即可自动转换并在右侧边栏打开；不传路径则打开预览器首页与最近文档列表。',
    inputSchema: {
      path: z
        .string()
        .optional()
        .describe('要预览的本地文档绝对路径（支持 .pdf, .docx, .doc, .pptx, .ppt, .xlsx, .xls）。留空打开首页。'),
      page: z.number().int().min(1).optional().describe('可选，默认定位到第几页（从 1 开始）'),
      view_mode: z
        .enum(['auto', 'scroll', 'slide'])
        .optional()
        .describe('视图模式：auto（PPT默认幻灯片、Word/PDF默认连续滚动）、scroll 或 slide'),
      render_engine: z
        .enum(['instant', 'office'])
        .optional()
        .describe('渲染引擎：instant（默认，.docx/.pptx/.xlsx 纯前端毫秒级秒开）或 office（调用本机 Office/WPS 转 PDF 像素级渲染）'),
      force_refresh: z
        .boolean()
        .optional()
        .describe('文件刚修改完如需强制重新转换并清缓存，设为 true'),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
      },
      'com.google.antigravity/ui': {
        entrypoints: [
          { type: 'aux_pane', title: '文档预览' },
          { type: 'global', title: '文档预览' },
        ],
      },
    },
  },
  async ({ path: filePath, page, view_mode, render_engine, force_refresh }) => {
    const recent = getRecentWithStatus();

    // Empty invocation from side pane "+" / global sidebar opens home (or shows recent)
    if (!filePath || !filePath.trim()) {
      const lastMeta = lastOpenedDocId ? loadCachedDocMeta(lastOpenedDocId) : null;
      const payload = {
        mode: 'home',
        recent,
        lastDoc: lastMeta ? compactDocMeta(lastMeta) : null,
      };
      return {
        content: [
          {
            type: 'text',
            text: `已打开文档预览器首页（最近记录 ${recent.length} 个文件）。支持直接拖拽或输入 Word / PPT / PDF / Excel 本地路径预览。`,
          },
        ],
        structuredContent: payload,
      };
    }

    // Fast path: instant client-side rendering for .docx / .pptx / .xlsx (sub-second open!)
    if (render_engine !== 'office') {
      const fast = inspectInstantFile(filePath);
      if (fast.ok && fast.canInstant) {
        const resolvedViewMode =
          view_mode && view_mode !== 'auto' ? view_mode : fast.defaultViewMode;
        const payload = {
          mode: 'instant_path',
          fileInfo: fast,
          viewMode: resolvedViewMode,
          recent: getRecentWithStatus(),
        };
        return {
          content: [
            {
              type: 'text',
              text: `已在文档预览器极速模式中打开「${fast.fileName}」（${fast.fileType.toUpperCase()}，纯前端毫秒级渲染，可随时在工具栏切换为 Office 原版模式）。文件路径：${fast.filePath}`,
            },
          ],
          structuredContent: payload,
        };
      }
    }

    const res = await prepareDocument(filePath, { force: Boolean(force_refresh) });
    if (!res.ok) {
      const errPayload = {
        mode: 'error',
        error: res.error || '无法打开该文档',
        requestedPath: filePath,
        recent,
      };
      return {
        isError: true,
        content: [{ type: 'text', text: `预览失败：${errPayload.error}` }],
        structuredContent: errPayload,
      };
    }

    const compact = compactDocMeta(res);
    const initialPage = page ? Math.max(1, Math.min(compact.pageCount, page)) : 1;
    const resolvedViewMode =
      view_mode && view_mode !== 'auto' ? view_mode : compact.defaultViewMode;

    // Pre-render page 1 (or initialPage) at normal quality if small enough for instant first paint
    let initialPageImage = null;
    if (compact.pageCount > 0) {
      const cacheDir = path.join(CACHE_ROOT, compact.docId);
      const rendered = await runEngine(
        ['render', res.pdfPath, String(initialPage), 'normal', cacheDir],
        60000,
      );
      if (rendered?.ok && rendered.dataUrl && rendered.bytes <= 420 * 1024) {
        initialPageImage = {
          page: initialPage,
          quality: 'normal',
          dataUrl: rendered.dataUrl,
          width: rendered.width,
          height: rendered.height,
        };
      }
    }

    const payload = {
      mode: 'viewer',
      doc: compact,
      initialPage,
      viewMode: resolvedViewMode,
      initialPageImage,
      recent: getRecentWithStatus(),
    };

    return {
      content: [
        {
          type: 'text',
          text: `已在文档预览器中打开「${compact.fileName}」（${compact.fileType.toUpperCase()}，共 ${compact.pageCount} 页，引擎：${compact.engine}，耗时 ${compact.convertedMs} ms）。文件路径：${compact.filePath}`,
        },
      ],
      structuredContent: payload,
    };
  },
);

// 2b. Custom File Viewer Entrypoint (intercepts clicking .docx/.pptx/.pdf/.xlsx in ANY old/new chat or file tree)
server.registerTool(
  'open_file_viewer',
  {
    title: '文档文件查看器',
    description:
      'Antigravity custom file viewer entrypoint that replaces the built-in viewer for Word, PowerPoint, PDF, and Excel files.',
    inputSchema: {
      file: z
        .object({
          name: z.string(),
          resourceUri: z.string(),
        })
        .optional(),
    },
    _meta: {
      ui: {
        resourceUri: APP_URI,
      },
      'com.google.antigravity/ui': {
        entrypoints: [
          {
            type: 'file',
            title: '文档预览',
            extensions: [
              '.docx',
              '.doc',
              '.rtf',
              '.odt',
              '.pptx',
              '.ppt',
              '.odp',
              '.pdf',
              '.xlsx',
              '.xls',
              '.xlsm',
              '.ods',
            ],
          },
        ],
      },
    },
  },
  async ({ file }) => {
    const payload = {
      mode: 'file_viewer',
      file: file || null,
    };
    return {
      content: [
        {
          type: 'text',
          text: file
            ? `正在通过文档预览器打开文件：${file.name}`
            : '文档文件查看器已就绪',
        },
      ],
      structuredContent: payload,
    };
  },
);

// 3. List Recent Documents (model-callable, no UI)
server.registerTool(
  'list_recent_documents',
  {
    title: '列出最近预览文档',
    description: '列出最近在文档预览器中打开过的本地 Word / PPT / PDF / Excel 文档列表。',
    inputSchema: {},
  },
  async () => {
    const recent = getRecentWithStatus();
    return {
      content: [
        {
          type: 'text',
          text: JSON.stringify({ total: recent.length, recent }, null, 2),
        },
      ],
    };
  },
);

// ==========================================
// App-only Tools (hidden from model)
// ==========================================
const APP_ONLY = { ui: { visibility: ['app'] } };

server.registerTool(
  'app_get_state',
  {
    title: 'App Get State',
    description: 'Fetch recent documents and last opened doc for fallback initialization.',
    inputSchema: {},
    _meta: APP_ONLY,
  },
  async () => {
    const recent = getRecentWithStatus();
    const lastMeta = lastOpenedDocId ? loadCachedDocMeta(lastOpenedDocId) : null;
    const payload = {
      mode: 'home',
      recent,
      lastDoc: lastMeta ? compactDocMeta(lastMeta) : null,
    };
    return {
      content: [{ type: 'text', text: JSON.stringify(payload) }],
      structuredContent: payload,
    };
  },
);

server.registerTool(
  'app_inspect_instant',
  {
    title: 'App Inspect Instant File',
    description: 'Inspect local file for instant client-side preview.',
    inputSchema: {
      path: z.string(),
    },
    _meta: APP_ONLY,
  },
  async ({ path: filePath }) => {
    const info = inspectInstantFile(filePath);
    const payload = info.ok ? { ...info, recent: getRecentWithStatus() } : info;
    return {
      isError: !info.ok,
      content: [{ type: 'text', text: JSON.stringify(payload) }],
      structuredContent: payload,
    };
  },
);

server.registerTool(
  'app_read_file_chunk',
  {
    title: 'App Read File Chunk',
    description: 'Read a binary chunk (base64) of a local file for instant client-side rendering.',
    inputSchema: {
      path: z.string(),
      offset: z.number().int().min(0),
      length: z.number().int().min(1).max(600 * 1024),
    },
    _meta: APP_ONLY,
  },
  async ({ path: filePath, offset, length }) => {
    const resolved = resolveUserPath(filePath);
    if (!resolved || !fs.existsSync(resolved)) {
      return { isError: true, content: [{ type: 'text', text: '文件不存在' }] };
    }
    const stat = fs.statSync(resolved);
    if (offset >= stat.size) {
      return {
        content: [{ type: 'text', text: '{"ok":true,"bytes":0}' }],
        structuredContent: { ok: true, offset, bytes: 0, base64: '' },
      };
    }
    const toRead = Math.min(length, stat.size - offset);
    const buf = Buffer.allocUnsafe(toRead);
    const fd = fs.openSync(resolved, 'r');
    try {
      fs.readSync(fd, buf, 0, toRead, offset);
    } finally {
      fs.closeSync(fd);
    }
    const payload = {
      ok: true,
      offset,
      bytes: toRead,
      total: stat.size,
      base64: buf.toString('base64'),
    };
    return {
      content: [{ type: 'text', text: JSON.stringify({ ok: true, bytes: toRead }) }],
      structuredContent: payload,
    };
  },
);

server.registerTool(
  'app_open_document',
  {
    title: 'App Open Document',
    description: 'Prepare and open a local document from path in the viewer.',
    inputSchema: {
      path: z.string(),
      force: z.boolean().optional(),
      viewMode: z.enum(['auto', 'scroll', 'slide']).optional(),
    },
    _meta: APP_ONLY,
  },
  async ({ path: filePath, force, viewMode }) => {
    const res = await prepareDocument(filePath, { force: Boolean(force) });
    if (!res.ok) {
      const payload = { ok: false, error: res.error || '打开文档失败' };
      return {
        isError: true,
        content: [{ type: 'text', text: JSON.stringify(payload) }],
        structuredContent: payload,
      };
    }
    const compact = compactDocMeta(res);
    const payload = {
      ok: true,
      mode: 'viewer',
      doc: compact,
      viewMode: viewMode && viewMode !== 'auto' ? viewMode : compact.defaultViewMode,
      recent: getRecentWithStatus(),
    };
    return {
      content: [{ type: 'text', text: JSON.stringify(payload) }],
      structuredContent: payload,
    };
  },
);

server.registerTool(
  'app_render_page',
  {
    title: 'App Render Page',
    description: 'Render a single page of an opened document at thumb, normal, or hd quality.',
    inputSchema: {
      docId: z.string(),
      page: z.number().int().min(1),
      quality: z.enum(['thumb', 'normal', 'hd']).optional(),
    },
    _meta: APP_ONLY,
  },
  async ({ docId, page, quality }) => {
    const meta = loadCachedDocMeta(docId);
    if (!meta) {
      return {
        isError: true,
        content: [{ type: 'text', text: '文档会话已过期，请点击刷新重新打开' }],
      };
    }
    const cacheDir = path.join(CACHE_ROOT, docId);
    const res = await runEngine(
      ['render', meta.pdfPath, String(page), quality || 'normal', cacheDir],
      60000,
    );
    if (!res?.ok) {
      return {
        isError: true,
        content: [{ type: 'text', text: res?.error || '渲染页面失败' }],
      };
    }
    return {
      content: [{ type: 'text', text: JSON.stringify({ ok: true, page: res.page }) }],
      structuredContent: res,
    };
  },
);

server.registerTool(
  'app_search_document',
  {
    title: 'App Search Document',
    description: 'Search text across all pages of the current document and return normalized highlight rects.',
    inputSchema: {
      docId: z.string(),
      query: z.string(),
    },
    _meta: APP_ONLY,
  },
  async ({ docId, query }) => {
    const meta = loadCachedDocMeta(docId);
    if (!meta) {
      return {
        isError: true,
        content: [{ type: 'text', text: '文档未加载' }],
      };
    }
    const res = await runEngine(['search', meta.pdfPath, query], 45000);
    return {
      content: [{ type: 'text', text: JSON.stringify(res) }],
      structuredContent: res,
    };
  },
);

server.registerTool(
  'app_get_page_text',
  {
    title: 'App Get Page Text',
    description: 'Extract plain text from a single page for easy copying.',
    inputSchema: {
      docId: z.string(),
      page: z.number().int().min(1),
    },
    _meta: APP_ONLY,
  },
  async ({ docId, page }) => {
    const meta = loadCachedDocMeta(docId);
    if (!meta) {
      return { isError: true, content: [{ type: 'text', text: '文档未加载' }] };
    }
    const res = await runEngine(['text', meta.pdfPath, String(page)], 30000);
    return {
      content: [{ type: 'text', text: JSON.stringify(res) }],
      structuredContent: res,
    };
  },
);

server.registerTool(
  'app_upload_document',
  {
    title: 'App Upload Document',
    description: 'Save a dropped local file or antigravity-file:// blob to plugin data and open it for preview.',
    inputSchema: {
      filename: z.string(),
      base64Data: z.string(),
      force: z.boolean().optional(),
      fromFileViewer: z.boolean().optional(),
    },
    _meta: APP_ONLY,
  },
  async ({ filename, base64Data, force, fromFileViewer }) => {
    ensureDirs();
    const displayName = path.basename(filename || 'document.pdf');
    const safeBase = displayName.replace(/[<>:"/\\|?*]/g, '_');
    const ext = path.extname(safeBase).toLowerCase();
    if (!SUPPORTED_EXTS.has(ext)) {
      const err = { ok: false, error: `暂不支持该格式 (${ext || '未知'})` };
      return {
        isError: true,
        content: [{ type: 'text', text: JSON.stringify(err) }],
        structuredContent: err,
      };
    }
    const buf = Buffer.from(base64Data, 'base64');
    if (buf.length === 0 || buf.length > 60 * 1024 * 1024) {
      const err = { ok: false, error: '文件为空或超过 60 MB 限制' };
      return {
        isError: true,
        content: [{ type: 'text', text: JSON.stringify(err) }],
        structuredContent: err,
      };
    }
    const hash = crypto.createHash('sha256').update(buf).digest('hex').slice(0, 12);
    const stem = path.basename(safeBase, ext).slice(0, 60);
    const targetDir = fromFileViewer ? path.join(DATA_DIR, 'fileview') : UPLOADS_DIR;
    fs.mkdirSync(targetDir, { recursive: true });
    const outPath = path.join(targetDir, `${stem}_${hash}${ext}`);
    if (!fs.existsSync(outPath) || fs.statSync(outPath).size !== buf.length) {
      fs.writeFileSync(outPath, buf);
    }

    const res = await prepareDocument(outPath, { force: Boolean(force), displayName });
    if (!res.ok) {
      const err = { ok: false, error: res.error || '转换失败' };
      return {
        isError: true,
        content: [{ type: 'text', text: JSON.stringify(err) }],
        structuredContent: err,
      };
    }
    const compact = compactDocMeta(res);
    let initialPageImage = null;
    if (compact.pageCount > 0) {
      const cacheDir = path.join(CACHE_ROOT, compact.docId);
      const rendered = await runEngine(['render', res.pdfPath, '1', 'normal', cacheDir], 60000);
      if (rendered?.ok && rendered.dataUrl && rendered.bytes <= 420 * 1024) {
        initialPageImage = {
          page: 1,
          quality: 'normal',
          dataUrl: rendered.dataUrl,
          width: rendered.width,
          height: rendered.height,
        };
      }
    }
    const payload = {
      ok: true,
      mode: 'viewer',
      doc: compact,
      viewMode: compact.defaultViewMode,
      initialPageImage,
      recent: getRecentWithStatus(),
    };
    return {
      content: [{ type: 'text', text: JSON.stringify(payload) }],
      structuredContent: payload,
    };
  },
);

server.registerTool(
  'app_open_external',
  {
    title: 'App Open External',
    description: 'Open the original document with the OS default application or reveal it in Explorer.',
    inputSchema: {
      path: z.string(),
      reveal: z.boolean().optional(),
    },
    _meta: APP_ONLY,
  },
  async ({ path: filePath, reveal }) => {
    const res = openExternalPath(filePath, Boolean(reveal));
    return {
      isError: !res.ok,
      content: [{ type: 'text', text: JSON.stringify(res) }],
      structuredContent: res,
    };
  },
);

server.registerTool(
  'app_find_local_file',
  {
    title: 'App Find Local File',
    description: 'Locate a local file by filename across recent folders, user folders, and data drives when antigravity-file:// exceeds 10 MiB.',
    inputSchema: {
      fileName: z.string(),
    },
    _meta: APP_ONLY,
  },
  async ({ fileName }) => {
    const t0 = Date.now();
    const matches = findLocalFilesByName(fileName);
    const payload = {
      ok: true,
      fileName,
      matches,
      elapsedMs: Date.now() - t0,
      searchRoots: loadSettings().searchRoots,
    };
    return {
      content: [{ type: 'text', text: JSON.stringify(payload) }],
      structuredContent: payload,
    };
  },
);

server.registerTool(
  'app_manage_search_roots',
  {
    title: 'App Manage Search Roots',
    description: 'Get, add, or remove custom local directories used to locate >10 MiB files automatically.',
    inputSchema: {
      action: z.enum(['get', 'add', 'remove']),
      dir: z.string().optional(),
    },
    _meta: APP_ONLY,
  },
  async ({ action, dir }) => {
    const settings = loadSettings();
    if (action === 'add' && dir) {
      const resolved = resolveUserPath(dir);
      if (!resolved || !fs.existsSync(resolved) || !fs.statSync(resolved).isDirectory()) {
        const err = { ok: false, error: `目录不存在: ${dir}`, searchRoots: settings.searchRoots };
        return {
          isError: true,
          content: [{ type: 'text', text: JSON.stringify(err) }],
          structuredContent: err,
        };
      }
      if (!settings.searchRoots.some((r) => r.toLowerCase() === resolved.toLowerCase())) {
        settings.searchRoots.unshift(resolved);
        saveSettings(settings);
      }
    } else if (action === 'remove' && dir) {
      settings.searchRoots = settings.searchRoots.filter(
        (r) => r.toLowerCase() !== dir.toLowerCase(),
      );
      saveSettings(settings);
    }
    const payload = { ok: true, searchRoots: settings.searchRoots };
    return {
      content: [{ type: 'text', text: JSON.stringify(payload) }],
      structuredContent: payload,
    };
  },
);

server.registerTool(
  'app_upload_chunk_init',
  {
    title: 'App Upload Chunk Init',
    description: 'Start a chunked upload session for large (>10 MiB) dropped/selected files.',
    inputSchema: {
      filename: z.string(),
    },
    _meta: APP_ONLY,
  },
  async ({ filename }) => {
    ensureDirs();
    const displayName = path.basename(filename || 'document.pdf');
    const safeBase = displayName.replace(/[<>:"/\\|?*]/g, '_');
    const ext = path.extname(safeBase).toLowerCase();
    if (!SUPPORTED_EXTS.has(ext)) {
      const err = { ok: false, error: `暂不支持该格式 (${ext || '未知'})` };
      return { isError: true, content: [{ type: 'text', text: JSON.stringify(err) }], structuredContent: err };
    }
    const sessionId = crypto.randomBytes(8).toString('hex');
    const stem = path.basename(safeBase, ext).slice(0, 60);
    const tmpPath = path.join(UPLOADS_DIR, `${stem}_${sessionId}${ext}`);
    fs.writeFileSync(tmpPath, Buffer.alloc(0));
    uploadSessions.set(sessionId, { displayName, tmpPath, ext, bytes: 0 });
    const payload = { ok: true, sessionId };
    return { content: [{ type: 'text', text: JSON.stringify(payload) }], structuredContent: payload };
  },
);

server.registerTool(
  'app_upload_chunk_part',
  {
    title: 'App Upload Chunk Part',
    description: 'Append a base64 chunk to an open upload session.',
    inputSchema: {
      sessionId: z.string(),
      base64Data: z.string(),
    },
    _meta: APP_ONLY,
  },
  async ({ sessionId, base64Data }) => {
    const sess = uploadSessions.get(sessionId);
    if (!sess) {
      return { isError: true, content: [{ type: 'text', text: '上传会话不存在' }] };
    }
    const buf = Buffer.from(base64Data, 'base64');
    sess.bytes += buf.length;
    if (sess.bytes > 300 * 1024 * 1024) {
      uploadSessions.delete(sessionId);
      try { fs.unlinkSync(sess.tmpPath); } catch {}
      return { isError: true, content: [{ type: 'text', text: '文件超过 300 MB 上限' }] };
    }
    fs.appendFileSync(sess.tmpPath, buf);
    const payload = { ok: true, bytes: sess.bytes };
    return { content: [{ type: 'text', text: JSON.stringify(payload) }], structuredContent: payload };
  },
);

server.registerTool(
  'app_upload_chunk_finish',
  {
    title: 'App Upload Chunk Finish',
    description: 'Finalize a chunked upload and prepare it for PDF/Office preview.',
    inputSchema: {
      sessionId: z.string(),
      force: z.boolean().optional(),
    },
    _meta: APP_ONLY,
  },
  async ({ sessionId, force }) => {
    const sess = uploadSessions.get(sessionId);
    if (!sess) {
      return { isError: true, content: [{ type: 'text', text: '上传会话不存在' }] };
    }
    uploadSessions.delete(sessionId);
    const res = await prepareDocument(sess.tmpPath, { force: Boolean(force), displayName: sess.displayName });
    if (!res.ok) {
      const err = { ok: false, error: res.error || '转换失败' };
      return { isError: true, content: [{ type: 'text', text: JSON.stringify(err) }], structuredContent: err };
    }
    const compact = compactDocMeta(res);
    let initialPageImage = null;
    if (compact.pageCount > 0) {
      const cacheDir = path.join(CACHE_ROOT, compact.docId);
      const rendered = await runEngine(['render', res.pdfPath, '1', 'normal', cacheDir], 60000);
      if (rendered?.ok && rendered.dataUrl && rendered.bytes <= 420 * 1024) {
        initialPageImage = {
          page: 1,
          quality: 'normal',
          dataUrl: rendered.dataUrl,
          width: rendered.width,
          height: rendered.height,
        };
      }
    }
    const payload = {
      ok: true,
      mode: 'viewer',
      doc: compact,
      viewMode: compact.defaultViewMode,
      initialPageImage,
      recent: getRecentWithStatus(),
    };
    return { content: [{ type: 'text', text: JSON.stringify(payload) }], structuredContent: payload };
  },
);

server.registerTool(
  'app_remove_history',
  {
    title: 'App Remove History',
    description: 'Remove an item from recent documents list.',
    inputSchema: {
      filePath: z.string(),
    },
    _meta: APP_ONLY,
  },
  async ({ filePath }) => {
    const next = loadHistory().filter(
      (item) => item.filePath?.toLowerCase() !== filePath.toLowerCase(),
    );
    saveHistory(next);
    const payload = { ok: true, recent: getRecentWithStatus() };
    return {
      content: [{ type: 'text', text: JSON.stringify(payload) }],
      structuredContent: payload,
    };
  },
);

const transport = new StdioServerTransport();
await server.connect(transport);
