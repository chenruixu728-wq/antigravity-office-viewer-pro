const http = require('http');
const { spawn } = require('child_process');
const crypto = require('node:crypto');
const { resolveDocument } = require('./lib/files');
const { CdpController, getJson } = require('./lib/cdp');
const { writeState, removeState, stopService } = require('./lib/service');
const VERSION = require('./package.json').version;
const path = require('path');
const fs = require('fs');

const DEFAULT_SERVER_PORT = 12399;
const serverPort = Number(process.env.OFFICE_VIEWER_PORT || DEFAULT_SERVER_PORT);

// Locate vscode-office webview directory
function findVscodeOfficeWebviewDir() {
  // 1. Check bundled / local webview
  const localWebview = path.join(__dirname, 'webview');
  if (fs.existsSync(path.join(localWebview, 'index.html'))) {
    return localWebview;
  }

  // 2. Check installed extension paths
  const userProfile = process.env.USERPROFILE || process.env.HOME || '';
  const searchBases = [
    path.join(userProfile, '.antigravity-ide', 'extensions'),
    path.join(userProfile, '.vscode', 'extensions'),
    path.join(userProfile, '.cursor', 'extensions'),
    path.join(userProfile, '.gemini', 'antigravity-ide', 'extensions')
  ];

  for (const baseDir of searchBases) {
    if (!fs.existsSync(baseDir)) continue;
    try {
      const entries = fs.readdirSync(baseDir);
      for (const e of entries) {
        if (e.startsWith('cweijan.vscode-office')) {
          const candidate = path.join(baseDir, e, 'out', 'webview');
          if (fs.existsSync(path.join(candidate, 'index.html'))) {
            return candidate;
          }
        }
      }
    } catch (err) {}
  }
  return null;
}

const WEBVIEW_DIR = findVscodeOfficeWebviewDir();
if (!WEBVIEW_DIR) {
  console.error('[Antigravity Office Viewer] Warning: webview directory not found. Previews may fail to load.');
} else {
  console.log('[Antigravity Office Viewer] Using webview engine from:', WEBVIEW_DIR);
}

const MIME_TYPES = {
  '.js': 'application/javascript; charset=utf-8',
  '.css': 'text/css; charset=utf-8',
  '.html': 'text/html; charset=utf-8',
  '.json': 'application/json',
  '.ttf': 'font/ttf',
  '.woff': 'font/woff',
  '.woff2': 'font/woff2',
  '.svg': 'image/svg+xml',
  '.png': 'image/png',
  '.jpg': 'image/jpeg',
  '.gif': 'image/gif',
  '.ico': 'image/x-icon'
};

function sendError(res, status, message) {
  if (res.headersSent) { res.destroy(); return; }
  res.writeHead(status, { 'Content-Type': 'text/plain; charset=utf-8', 'Cache-Control': 'no-store' });
  res.end(message);
}

function copyText(text) {
  return new Promise((resolve, reject) => {
    const proc = spawn('clip.exe', [], { windowsHide: true, stdio: ['pipe', 'ignore', 'pipe'] });
    const timer = setTimeout(() => { proc.kill(); reject(new Error('Clipboard write timed out')); }, 5000);
    const done = (error) => { clearTimeout(timer); error ? reject(error) : resolve(); };
    proc.on('error', done);
    proc.stdin.on('error', done);
    proc.on('close', code => done(code === 0 ? null : new Error('Clipboard write failed')));
    // clip.exe accepts UTF-16LE with a BOM, preserving Chinese text.
    proc.stdin.end(Buffer.from('\ufeff' + text, 'utf16le'));
  });
}

function createPreviewServer({ port = serverPort, token = crypto.randomBytes(32).toString('hex'), status = () => ({}), shutdown = () => {}, clipboard = copyText } = {}) {
  const documents = new Map();
  const documentIds = new Map();
  function registerDocument(file) {
    let id = documentIds.get(file);
    if (!id) {
      id = crypto.randomBytes(24).toString('hex');
      if (documents.size >= 1024) {
        const oldest = documents.keys().next().value;
        documentIds.delete(documents.get(oldest));
        documents.delete(oldest);
      }
      documents.set(id, file);
      documentIds.set(file, id);
    }
    return id;
  }
  const previewServer = http.createServer((req, res) => {
    res.setHeader('X-Content-Type-Options', 'nosniff');
    res.setHeader('Referrer-Policy', 'no-referrer');
    try {
    const reqUrl = new URL(req.url, 'http://127.0.0.1');
    const pathname = reqUrl.pathname;
    const localPort = previewServer.address()?.port || port;
    const allowedOrigins = new Set([`http://127.0.0.1:${localPort}`, `http://localhost:${localPort}`]);
    if (!allowedOrigins.has(`http://${req.headers.host}`)) { sendError(res, 403, 'Invalid host'); return; }
    if (req.headers.origin && !allowedOrigins.has(req.headers.origin)) { sendError(res, 403, 'Origin not allowed'); return; }
    const authorized = req.headers.authorization === `Bearer ${token}` || reqUrl.searchParams.get('token') === token;
    if (pathname === '/health' && req.method === 'GET') {
      res.writeHead(200, { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' });
      res.end(JSON.stringify({ service: 'antigravity-office-viewer', version: VERSION, ...status() }));
      return;
    }
    if (pathname === '/api/shutdown') {
      if (!authorized) { sendError(res, 403, 'Authentication required'); return; }
      if (req.method !== 'POST') { sendError(res, 405, 'Use POST'); return; }
      res.writeHead(200, { 'Content-Type': 'application/json' });
      res.end('{"ok":true}', () => shutdown());
      return;
    }
    if (['/', '/index.html', '/api/clipboard', '/api/save', '/api/open-external', '/api/reveal', '/api/meta'].includes(pathname) && !authorized) {
      sendError(res, 403, 'Authentication required'); return;
    }
    // 1. Root / index.html
    if (pathname === '/' || pathname === '/index.html') {
      const rawFile = reqUrl.searchParams.get('file') || '';
      if (req.method !== 'GET') { sendError(res, 405, 'Use GET'); return; }
      const targetFile = resolveDocument(rawFile);
      const documentId = registerDocument(targetFile);
      const ext = path.extname(targetFile).toLowerCase();

      let route = 'word';
      if (['.xlsx', '.xls', '.csv', '.tsv', '.ods', '.xlsm'].includes(ext)) {
        route = 'excel';
      } else if (['.pptx', '.ppt', '.pptm'].includes(ext)) {
        route = 'ppt';
      } else if (['.docx', '.dotx'].includes(ext)) {
        route = 'word';
      }

      if (!WEBVIEW_DIR) {
        res.writeHead(500, { 'Content-Type': 'text/plain; charset=utf-8' });
        res.end('vscode-office webview directory not found');
        return;
      }

      const indexPath = path.join(WEBVIEW_DIR, 'index.html');
      let html = fs.readFileSync(indexPath, 'utf8');

      const config = {
        route: route,
        isPro: true,
        language: 'zh-CN',
        config: {}
      };
      html = html.replace('{{configs}}', JSON.stringify(config).replace(/"/g, '&quot;'));

      const isPpt = route === 'ppt';
      const canInlineEdit = route === 'word' || route === 'excel';
      const isEdit = canInlineEdit && reqUrl.searchParams.get('edit') === '1';
      const bodyBg = isPpt ? '#ffffff' : 'var(--vscode-editor-background, #1e1e1e)';

      // Inject clean styles & bridge (read-only or inline edit mode)
      const injection = `
      <style>
        html, body, #root {
          width: 100% !important;
          height: 100% !important;
          margin: 0 !important;
          padding: 0 !important;
          overflow: hidden !important;
          background: ${bodyBg} !important;
        }
        body {
          background-color: ${bodyBg} !important;
        }

        /* 1. Global Cleanup */
        .excel-readonly-banner,
        .word-readonly-banner,
        .parquet-viewer__readonly-banner,
        [class*="readonly-banner"],
        .dark-mode-toggle,
        .color-mode-toggle,
        [class*="dark-mode-toggle"],
        [class*="color-mode-toggle"],
        .codicon-color-mode,
        .office-sponsor,
        .office-sponsor-bar,
        .office-sponsor--sidebar,
        .excel-bottombar-sponsor,
        .excel-bottombar-right,
        .word-sponsor-footer {
          display: none !important;
          height: 0 !important;
          margin: 0 !important;
          padding: 0 !important;
          overflow: hidden !important;
        }

        /* 2. Word: Pure Preview vs Edit Mode */
        ${isEdit ? '' : `
        [data-testid="editor-toolbar"],
        [data-testid="formatting-bar"],
        [data-testid="title-bar"],
        .docx-responsive-toolbar,
        .ep-toolbar,
        .ep-menubar,
        .ep-titlebar,
        .layout-table-resize-handle,
        .layout-table-edge-handle-bottom,
        .layout-table-edge-handle-right,
        .layout-table-row-resize-handle {
          display: none !important;
        }
        [contenteditable] {
          cursor: default !important;
          user-select: text !important;
          -webkit-user-modify: read-only !important;
        }
        `}
        .word-viewer {
          height: calc(100vh / var(--ag-zoom, 1)) !important;
        }
        .word-editor {
          height: 100% !important;
        }

        /* 3. Excel: Pure Preview vs Edit Mode */
        ${isEdit ? '' : `
        .x-spreadsheet-toolbar,
        .x-spreadsheet-editor,
        .x-spreadsheet-sheet-image-toolbar {
          display: none !important;
        }
        .x-spreadsheet-contextmenu .x-spreadsheet-item:not(.item-copy),
        .x-spreadsheet-contextmenu .divider {
          display: none !important;
        }
        `}
        .excel-viewer {
          height: calc(100vh / var(--ag-zoom, 1)) !important;
        }

        /* 4. PowerPoint: Continuous Vertical Layout & Pure White Background */
        .ppt-main {
          position: absolute !important;
          left: -9999px !important;
          top: -9999px !important;
          width: 1920px !important;
          height: 1080px !important;
          opacity: 0 !important;
          pointer-events: none !important;
          visibility: hidden !important;
        }
        .ppt-main-canvas {
          width: 1920px !important;
          height: 1080px !important;
        }
        .ppt-thumbnails-header,
        .ppt-statusbar {
          display: none !important;
        }
        ${isPpt ? `
        .office-viewer-themed,
        .ppt-viewer,
        .ppt-body,
        .ant-layout,
        .ant-layout-sider,
        .ant-layout-sider-children,
        .ppt-thumbnails,
        .ppt-thumbnails.ant-layout-sider,
        .ppt-thumbnails-inner,
        .ppt-thumbnails-list {
          background: #ffffff !important;
          background-color: #ffffff !important;
          --viewer-bg: #ffffff !important;
          --viewer-sider-bg: #ffffff !important;
          border: none !important;
        }
        .ppt-thumbnails,
        .ppt-thumbnails.ant-layout-sider {
          width: 100% !important;
          max-width: 100% !important;
          min-width: 100% !important;
          flex: 1 1 100% !important;
        }
        .ant-layout-sider-children,
        .ppt-thumbnails-inner {
          width: 100% !important;
          height: 100% !important;
        }
        .ppt-thumbnails-list {
          display: flex !important;
          flex-direction: column !important;
          align-items: center !important;
          gap: 20px !important;
          padding: 16px 14px !important;
          overflow-y: auto !important;
          height: 100% !important;
          background: #ffffff !important;
        }
        .ppt-thumb {
          width: calc(100% - 12px) !important;
          max-width: none !important;
          height: auto !important;
          aspect-ratio: 16/9 !important;
          flex: 0 0 auto !important;
          flex-shrink: 0 !important;
          margin: 0 !important;
          padding: 0 !important;
          border: 1px solid #e2e8f0 !important;
          border-radius: 8px !important;
          box-shadow: 0 4px 20px rgba(0, 0, 0, 0.08) !important;
          background: #ffffff !important;
          cursor: default !important;
          position: relative !important;
          overflow: hidden !important;
        }
        .ppt-thumb.is-active {
          border-color: #3b82f6 !important;
          box-shadow: 0 0 0 2px rgba(59, 130, 246, 0.25) !important;
        }
        .ppt-thumb img {
          width: 100% !important;
          height: auto !important;
          aspect-ratio: 16/9 !important;
          object-fit: contain !important;
          display: block !important;
          border-radius: 7px !important;
          background: #ffffff !important;
        }
        .ppt-thumb-placeholder {
          aspect-ratio: 16/9 !important;
          width: 100% !important;
          background: #f1f5f9 !important;
          border-radius: 8px !important;
        }
        .ppt-thumb-num {
          position: absolute !important;
          top: 12px !important;
          left: 12px !important;
          bottom: auto !important;
          background: rgba(0, 0, 0, 0.6) !important;
          color: #ffffff !important;
          font-size: 13px !important;
          font-weight: 600 !important;
          padding: 4px 10px !important;
          border-radius: 4px !important;
          backdrop-filter: blur(4px) !important;
        }
        ` : `
        .ppt-thumbnails,
        .ppt-thumbnails.ant-layout-sider {
          width: 100% !important;
          max-width: 100% !important;
          min-width: 100% !important;
          flex: 1 1 100% !important;
          background: var(--vscode-editor-background, #1e1e1e) !important;
          border: none !important;
        }
        .ppt-thumbnails-list {
          background: var(--vscode-editor-background, #1e1e1e) !important;
        }
        `}
      </style>
      <script>
      (function() {
        const urlParams = new URLSearchParams(window.location.search);
        const targetFile = ${JSON.stringify(targetFile).replace(/</g, '\\u003c')};
        const documentId = ${JSON.stringify(documentId)};
        const sessionToken = ${JSON.stringify(token)};
        const originalFetch = window.fetch.bind(window);
        window.fetch = function(input, init) {
          const url = new URL(typeof input === 'string' ? input : input.url, location.href);
          if (url.origin === location.origin && url.pathname === '/api/clipboard') {
            const headers = new Headers(init?.headers || (input instanceof Request ? input.headers : undefined));
            headers.set('Authorization', 'Bearer ' + sessionToken);
            init = { ...init, headers };
          }
          return originalFetch(input, init);
        };

        ${isPpt ? `
        try {
          localStorage.setItem('office-dark-mode', '0');
          document.body.classList.remove('office-dark');
          document.body.style.backgroundColor = '#ffffff';
        } catch(e) {}
        ` : `
        try {
          localStorage.setItem('office-dark-mode', '1');
          document.body.classList.add('office-dark');
        } catch(e) {}
        `}

        const isEditMode = ${isEdit};
        const canInlineEdit = ${canInlineEdit};
        let hasUnsaved = false;
        let lastKnownMtime = ${fs.statSync(targetFile).mtimeMs};
        let toastEl = null;
        let toastTimer = null;

        function showToast(text, color) {
          if (!document.body) return;
          if (!toastEl || !document.body.contains(toastEl)) {
            toastEl = document.createElement('div');
            toastEl.id = 'ag-office-toast';
            toastEl.style.cssText =
              'position:fixed;left:50%;top:14px;transform:translateX(-50%);z-index:100000;' +
              'padding:6px 14px;border-radius:8px;color:#fff;' +
              'font:600 13px/1.3 system-ui,-apple-system,Segoe UI,sans-serif;' +
              'box-shadow:0 4px 14px rgba(0,0,0,0.28);backdrop-filter:blur(6px);' +
              'pointer-events:none;opacity:0;transition:opacity 0.18s ease;';
            document.body.appendChild(toastEl);
          }
          toastEl.textContent = text;
          toastEl.style.background = color || 'rgba(22,163,74,0.92)';
          toastEl.style.opacity = '1';
          clearTimeout(toastTimer);
          toastTimer = setTimeout(function() { toastEl.style.opacity = '0'; }, 1800);
        }

        async function saveBytes(content) {
          if (!isEditMode || !content) return;
          try {
            const bytes = content instanceof Uint8Array ? content : new Uint8Array(content);
            showToast('正在保存...', 'rgba(37,99,235,0.92)');
            const res = await originalFetch('/api/save?id=' + encodeURIComponent(documentId), {
              method: 'POST',
              headers: {
                'Authorization': 'Bearer ' + sessionToken,
                'Content-Type': 'application/octet-stream'
              },
              body: bytes
            });
            if (!res.ok) {
              const errText = await res.text().catch(function() { return ''; });
              showToast('保存失败: ' + (errText || res.status), 'rgba(220,38,38,0.92)');
              return;
            }
            const saveResult = await res.json().catch(function() { return null; });
            if (saveResult && typeof saveResult.mtimeMs === 'number') {
              lastKnownMtime = saveResult.mtimeMs;
            }
            hasUnsaved = false;
            updateActionBar();
            showToast('已保存到原文件 ✓', 'rgba(22,163,74,0.92)');
          } catch (err) {
            showToast('保存出错: ' + (err && err.message ? err.message : err), 'rgba(220,38,38,0.92)');
          }
        }

        function updateActionBar() {
          const dot = document.getElementById('ag-office-dirty-dot');
          if (dot) dot.style.display = hasUnsaved ? 'inline-block' : 'none';
        }

        function mountActionBar() {
          if (!document.body || document.getElementById('ag-office-bottom-dock')) return;
          const dock = document.createElement('div');
          dock.id = 'ag-office-bottom-dock';
          dock.style.cssText =
            'position:fixed;right:18px;bottom:14px;z-index:99998;display:flex;align-items:center;gap:8px;' +
            'pointer-events:none;user-select:none;';

          const bar = document.createElement('div');
          bar.id = 'ag-office-action-bar';
          bar.style.cssText =
            'display:flex;align-items:center;gap:5px;padding:4px 6px;border-radius:10px;' +
            'background:rgba(24,26,32,0.34);border:1px solid rgba(255,255,255,0.14);' +
            'box-shadow:0 2px 10px rgba(0,0,0,0.12);backdrop-filter:blur(8px);' +
            'font:500 12px/1.2 system-ui,-apple-system,Segoe UI,sans-serif;' +
            'pointer-events:auto;opacity:0.78;transition:opacity 0.18s ease;';
          bar.addEventListener('mouseenter', function() { bar.style.opacity = '1'; });
          bar.addEventListener('mouseleave', function() { bar.style.opacity = '0.78'; });

          function makeBtn(label, bg, onClick) {
            const b = document.createElement('button');
            b.type = 'button';
            b.textContent = label;
            b.style.cssText =
              'border:none;border-radius:7px;padding:5px 10px;cursor:pointer;color:#fff;' +
              'background:' + bg + ';font:inherit;white-space:nowrap;';
            b.addEventListener('click', onClick);
            return b;
          }

          if (canInlineEdit) {
            const dirtyDot = document.createElement('span');
            dirtyDot.id = 'ag-office-dirty-dot';
            dirtyDot.title = '有未保存的修改 (按 Ctrl+S 保存)';
            dirtyDot.style.cssText =
              'display:none;width:7px;height:7px;border-radius:50%;background:#f59e0b;margin-left:4px;';
            bar.appendChild(dirtyDot);

            if (isEditMode) {
              bar.appendChild(makeBtn('保存 (Ctrl+S)', 'rgba(22,163,74,0.72)', function() {
                window.dispatchEvent(new KeyboardEvent('keydown', { key: 's', code: 'KeyS', ctrlKey: true, bubbles: true, cancelable: true }));
                document.dispatchEvent(new KeyboardEvent('keydown', { key: 's', code: 'KeyS', ctrlKey: true, bubbles: true, cancelable: true }));
              }));
              bar.appendChild(makeBtn('切回阅读', 'rgba(71,85,105,0.58)', function() {
                if (hasUnsaved && !confirm('当前有未保存的修改，确定切回阅读模式吗？')) return;
                const u = new URL(location.href);
                u.searchParams.delete('edit');
                location.href = u.toString();
              }));
            } else {
              bar.appendChild(makeBtn('✏️ 编辑', 'rgba(37,99,235,0.68)', function() {
                const u = new URL(location.href);
                u.searchParams.set('edit', '1');
                location.href = u.toString();
              }));
            }
          }

          bar.appendChild(makeBtn(canInlineEdit ? '外部打开' : '用 PPT/WPS 编辑', 'rgba(51,65,85,0.55)', async function() {
            try {
              const res = await originalFetch('/api/open-external?id=' + encodeURIComponent(documentId), {
                method: 'POST',
                headers: { 'Authorization': 'Bearer ' + sessionToken }
              });
              if (res.ok) {
                showToast('已调用系统默认程序打开', 'rgba(37,99,235,0.92)');
              } else {
                const msg = await res.text().catch(function() { return ''; });
                showToast('外部打开失败: ' + (msg || res.status), 'rgba(220,38,38,0.92)');
              }
            } catch (err) {
              showToast('外部打开出错: ' + (err && err.message ? err.message : err), 'rgba(220,38,38,0.92)');
            }
          }));

          bar.appendChild(makeBtn('📂 定位', 'rgba(51,65,85,0.48)', async function() {
            try {
              const res = await originalFetch('/api/reveal?id=' + encodeURIComponent(documentId), {
                method: 'POST',
                headers: { 'Authorization': 'Bearer ' + sessionToken }
              });
              if (res.ok) {
                showToast('已在资源管理器中定位文件', 'rgba(37,99,235,0.92)');
              } else {
                showToast('定位失败: ' + res.status, 'rgba(220,38,38,0.92)');
              }
            } catch (err) {
              showToast('定位出错: ' + (err && err.message ? err.message : err), 'rgba(220,38,38,0.92)');
            }
          }));

          dock.appendChild(bar);
          document.body.appendChild(dock);
          updateActionBar();
        }

        if (document.readyState === 'loading') {
          document.addEventListener('DOMContentLoaded', mountActionBar);
        } else {
          mountActionBar();
        }

        window.acquireVsCodeApi = function() {
          return {
            postMessage: function(msg) {
              if (!msg) return;
              if (msg.type === 'init') {
                if (targetFile) {
                  const fName = targetFile.split(/[\\\\/]/).pop();
                  const fExt = '.' + fName.split('.').pop().toLowerCase();
                  setTimeout(function() {
                    window.postMessage({
                      type: 'open',
                      content: {
                        ext: fExt,
                        path: '/api/raw?id=' + documentId,
                        fileName: fName,
                        documentCacheId: ${JSON.stringify(targetFile + ':' + fs.statSync(targetFile).mtimeMs).replace(/</g, '\\u003c')},
                        readOnly: ${!isEdit}
                      }
                    }, '*');
                  }, 30);
                }
              } else if (msg.type === 'save' && isEditMode) {
                saveBytes(msg.content);
              } else if (msg.type === 'change' && isEditMode) {
                hasUnsaved = true;
                updateActionBar();
              }
            },
            getState: function() { return { darkMode: ${!isPpt} }; },
            setState: function() {}
          };
        };

        if (!isEditMode) {
          document.addEventListener('focusin', function(e) {
            if (e.target && e.target.getAttribute('contenteditable') === 'true') {
              e.target.setAttribute('contenteditable', 'false');
            }
          }, true);
        }

        // Ctrl + Wheel / Keyboard zoom (40% - 300%) + Auto-fit width on initial open
        (function initZoom() {
          let scale = 1;
          let userZoomed = false;
          const MIN_SCALE = 0.4;
          const MAX_SCALE = 3.0;
          const STEP = 0.1;
          let badge = null;
          let hideTimer = null;

          function ensureBadge() {
            if (badge && document.body && document.body.contains(badge)) return badge;
            if (!document.body) return null;
            badge = document.createElement('div');
            badge.id = 'ag-office-zoom-badge';
            badge.title = '单击切换 适应宽度/100%/125% · 双击适应宽度 (Ctrl+0)';
            badge.style.cssText =
              'padding:6px 11px;border-radius:10px;' +
              'background:rgba(24,26,32,0.34);border:1px solid rgba(255,255,255,0.14);color:#fff;' +
              'font:600 12.5px/1.2 system-ui,-apple-system,Segoe UI,sans-serif;' +
              'box-shadow:0 2px 10px rgba(0,0,0,0.12);backdrop-filter:blur(8px);' +
              'cursor:pointer;user-select:none;opacity:0;transition:opacity 0.18s ease;' +
              'pointer-events:auto;';
            let cycleIdx = 0;
            badge.addEventListener('click', function() {
              cycleIdx = (cycleIdx + 1) % 3;
              if (cycleIdx === 0) {
                userZoomed = false;
                if (!autoFitWidth(true)) applyZoom(1);
              } else if (cycleIdx === 1) {
                userZoomed = true;
                applyZoom(1, { force: true });
              } else {
                userZoomed = true;
                applyZoom(1.25, { force: true });
              }
            });
            badge.addEventListener('dblclick', function() {
              userZoomed = false;
              cycleIdx = 0;
              if (!autoFitWidth(true)) applyZoom(1);
            });
            const dock = document.getElementById('ag-office-bottom-dock');
            if (dock) {
              dock.insertBefore(badge, dock.firstChild);
            } else {
              badge.style.position = 'fixed';
              badge.style.right = '18px';
              badge.style.bottom = '14px';
              badge.style.zIndex = '99999';
              document.body.appendChild(badge);
            }
            return badge;
          }

          function findScrollContainers() {
            const root = document.getElementById('root');
            const list = [];
            if (!root) return list;
            const candidates = root.querySelectorAll('.word-editor, .ppt-thumbnails-list, .word-viewer, [class*="scroll"], [style*="overflow"]');
            const seen = new Set();
            function addIfScrollable(el) {
              if (!el || seen.has(el)) return;
              const style = getComputedStyle(el);
              const ox = style.overflowX;
              const oy = style.overflowY;
              if ((ox === 'auto' || ox === 'scroll' || oy === 'auto' || oy === 'scroll') &&
                  (el.scrollWidth > el.clientWidth + 1 || el.scrollHeight > el.clientHeight + 1)) {
                seen.add(el);
                list.push(el);
              }
            }
            candidates.forEach(addIfScrollable);
            if (!list.length) {
              root.querySelectorAll('div').forEach(addIfScrollable);
            }
            return list;
          }

          function applyZoom(nextScale, opts) {
            const silent = !!(opts && opts.silent);
            const force = !!(opts && opts.force);
            const prevScale = scale;
            scale = Math.round(Math.min(MAX_SCALE, Math.max(MIN_SCALE, nextScale)) * 100) / 100;
            if (!force && scale === prevScale) return;

            const scrollers = findScrollContainers().map(function(el) {
              const hasHScroll = el.scrollWidth > el.clientWidth + 2;
              const hasVScroll = el.scrollHeight > el.clientHeight + 2;
              return {
                el: el,
                xRatio: hasHScroll ? (el.scrollLeft + el.clientWidth / 2) / el.scrollWidth : 0.5,
                yRatio: hasVScroll ? (el.scrollTop + el.clientHeight / 2) / el.scrollHeight : 0
              };
            });

            const root = document.getElementById('root') || document.body;
            if (root) {
              document.documentElement.style.setProperty('--ag-zoom', String(scale));
              root.style.zoom = String(scale);
              root.style.setProperty('width', '100%', 'important');
              root.style.setProperty('height', (100 / scale) + '%', 'important');
            }

            // Re-center horizontally along the centerline and keep vertical reading position
            requestAnimationFrame(function() {
              const targets = scrollers.length ? scrollers : findScrollContainers().map(function(el) {
                return { el: el, xRatio: 0.5, yRatio: 0 };
              });
              for (const item of targets) {
                const el = item.el;
                if (el.scrollWidth > el.clientWidth + 1) {
                  el.scrollLeft = Math.max(0, Math.round(item.xRatio * el.scrollWidth - el.clientWidth / 2));
                }
                if (item.yRatio > 0 && el.scrollHeight > el.clientHeight + 1) {
                  el.scrollTop = Math.max(0, Math.round(item.yRatio * el.scrollHeight - el.clientHeight / 2));
                }
              }
            });

            if (!silent) {
              const el = ensureBadge();
              if (el) {
                el.textContent = Math.round(scale * 100) + '%';
                el.style.opacity = '1';
                clearTimeout(hideTimer);
                hideTimer = setTimeout(function() {
                  el.style.opacity = '0';
                }, 1200);
              }
            }
          }

          function detectPageWidth() {
            const root = document.getElementById('root');
            if (!root) return 0;
            const selectors = [
              '.word-editor [class*="page"]',
              '.word-viewer [class*="page"]',
              '.docx-wrapper section',
              '.word-editor .ProseMirror',
              '.word-editor [contenteditable]',
              '.word-editor canvas'
            ];
            let best = 0;
            for (const sel of selectors) {
              const nodes = root.querySelectorAll(sel);
              for (const node of nodes) {
                const w = node.offsetWidth || 0;
                if (w >= 400 && w <= 1600 && w > best) best = w;
              }
              if (best > 0) break;
            }
            return best;
          }

          function autoFitWidth(showBadge) {
            if (${JSON.stringify(route)} !== 'word') return false;
            const pageW = detectPageWidth();
            const vw = window.innerWidth || 0;
            if (!pageW || vw < 200) return false;
            const target = Math.max(MIN_SCALE, Math.min(2.0, (vw - 36) / pageW));
            applyZoom(target, { silent: !showBadge, force: true });
            return true;
          }

          if (${JSON.stringify(route)} === 'word') {
            let tries = 0;
            const fitTimer = setInterval(function() {
              tries++;
              if (userZoomed || tries > 30) {
                clearInterval(fitTimer);
                return;
              }
              if (autoFitWidth(false)) {
                clearInterval(fitTimer);
              }
            }, 180);

            // Auto-refit when dragging the split pane if user hasn't manually zoomed
            let resizeTimer = null;
            window.addEventListener('resize', function() {
              if (userZoomed) return;
              clearTimeout(resizeTimer);
              resizeTimer = setTimeout(function() {
                if (!userZoomed) autoFitWidth(false);
              }, 140);
            });
          }

          // Restore scroll position & show notice after live reload
          const reloadKey = 'ag-office-reload:' + documentId;
          try {
            const savedRaw = sessionStorage.getItem(reloadKey);
            if (savedRaw) {
              sessionStorage.removeItem(reloadKey);
              const saved = JSON.parse(savedRaw);
              showToast('文档已自动更新 ✓', 'rgba(22,163,74,0.92)');
              if (saved && typeof saved.yRatio === 'number' && saved.yRatio > 0) {
                let rTries = 0;
                const rTimer = setInterval(function() {
                  rTries++;
                  const list = findScrollContainers();
                  const sc = list.find(function(el) { return el.scrollHeight > el.clientHeight + 20; });
                  if (sc) {
                    sc.scrollTop = Math.round(saved.yRatio * sc.scrollHeight);
                    clearInterval(rTimer);
                  } else if (rTries > 25) {
                    clearInterval(rTimer);
                  }
                }, 200);
              }
            }
          } catch {}

          // Live Reload: poll file mtime every 2s so AI edits refresh automatically
          let externalWarned = false;
          setInterval(async function() {
            if (document.hidden) return;
            try {
              const res = await originalFetch('/api/meta?id=' + encodeURIComponent(documentId), {
                headers: { 'Authorization': 'Bearer ' + sessionToken },
                cache: 'no-store'
              });
              if (!res.ok) return;
              const meta = await res.json();
              if (meta && typeof meta.mtimeMs === 'number' && Math.abs(meta.mtimeMs - lastKnownMtime) > 50) {
                if (isEditMode && hasUnsaved) {
                  if (!externalWarned) {
                    externalWarned = true;
                    showToast('外部已修改原文件，请留意保存冲突', 'rgba(217,119,6,0.94)');
                  }
                  return;
                }
                lastKnownMtime = meta.mtimeMs;
                let yRatio = 0;
                const sc = findScrollContainers().find(function(el) { return el.scrollHeight > el.clientHeight + 20; });
                if (sc) yRatio = sc.scrollTop / sc.scrollHeight;
                try { sessionStorage.setItem(reloadKey, JSON.stringify({ yRatio: yRatio })); } catch {}
                location.reload();
              }
            } catch {}
          }, 2000);

          window.addEventListener('wheel', function(e) {
            if (!e.ctrlKey && !e.metaKey) return;
            e.preventDefault();
            e.stopPropagation();
            userZoomed = true;
            const delta = e.deltaY < 0 ? STEP : -STEP;
            applyZoom(scale + delta);
          }, { passive: false, capture: true });

          window.addEventListener('keydown', function(e) {
            if (!e.ctrlKey && !e.metaKey) return;
            if (e.key === '=' || e.key === '+') {
              e.preventDefault();
              userZoomed = true;
              applyZoom(scale + STEP);
            } else if (e.key === '-' || e.key === '_') {
              e.preventDefault();
              userZoomed = true;
              applyZoom(scale - STEP);
            } else if (e.key === '0') {
              e.preventDefault();
              userZoomed = false;
              if (!autoFitWidth(true)) applyZoom(1);
            }
          }, true);
        })();
      })();
      </script>
      `;

      html = html.replace('</head>', injection + '</head>');
      res.writeHead(200, { 'Content-Type': 'text/html; charset=utf-8', 'Cache-Control': 'no-store' });
      res.end(html);
      return;
    }

    if (pathname === '/api/raw') {
      if (req.method !== 'GET') { sendError(res, 405, 'Use GET'); return; }
      const targetFile = documents.get(reqUrl.searchParams.get('id'));
      if (!targetFile) { sendError(res, 403, 'Unknown document'); return; }
      const stat = fs.statSync(targetFile);
      res.writeHead(200, { 'Content-Type': 'application/octet-stream', 'Content-Length': stat.size, 'Cache-Control': 'no-store' });
      const stream = fs.createReadStream(targetFile);
      stream.on('error', () => res.destroy());
      res.on('close', () => stream.destroy());
      stream.pipe(res);
      return;
    }
    if (pathname === '/api/clipboard') {
      if (req.method !== 'POST') { sendError(res, 405, 'Use POST'); return; }
      let size = 0;
      const chunks = [];
      let tooLarge = false;
      req.on('error', () => { if (!res.writableEnded) sendError(res, 400, 'Invalid request body'); });
      req.on('data', chunk => {
        size += chunk.length;
        if (size > 1024 * 1024) {
          if (!tooLarge) sendError(res, 413, 'Clipboard text is too large');
          tooLarge = true;
          chunks.length = 0;
        } else if (!tooLarge) chunks.push(chunk);
      });
      req.on('end', async () => {
        if (tooLarge) return;
        try {
          const data = JSON.parse(Buffer.concat(chunks).toString('utf8'));
          if (typeof data.text !== 'string') { sendError(res, 400, 'Text is required'); return; }
          await clipboard(data.text);
          res.writeHead(200, { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' });
          res.end('{"ok":true}');
        } catch (error) { sendError(res, error instanceof SyntaxError ? 400 : 500, 'Clipboard write failed'); }
      });
      return;
    }
    if (pathname === '/api/save') {
      if (req.method !== 'POST') { sendError(res, 405, 'Use POST'); return; }
      const targetFile = documents.get(reqUrl.searchParams.get('id'));
      if (!targetFile) { sendError(res, 403, 'Unknown document'); return; }
      let size = 0;
      const chunks = [];
      let tooLarge = false;
      const MAX_SAVE_BYTES = 50 * 1024 * 1024;
      req.on('error', () => { if (!res.writableEnded) sendError(res, 400, 'Invalid save payload'); });
      req.on('data', chunk => {
        size += chunk.length;
        if (size > MAX_SAVE_BYTES) {
          if (!tooLarge) sendError(res, 413, 'Document too large');
          tooLarge = true;
          chunks.length = 0;
        } else if (!tooLarge) chunks.push(chunk);
      });
      req.on('end', () => {
        if (tooLarge) return;
        const buf = Buffer.concat(chunks);
        if (!buf.length) { sendError(res, 400, 'Empty document payload'); return; }
        const tmpFile = targetFile + '.tmp-' + crypto.randomBytes(4).toString('hex');
        try {
          fs.writeFileSync(tmpFile, buf);
          fs.renameSync(tmpFile, targetFile);
          const newStat = fs.statSync(targetFile);
          res.writeHead(200, { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' });
          res.end(JSON.stringify({ ok: true, size: buf.length, mtimeMs: newStat.mtimeMs }));
        } catch (error) {
          try { if (fs.existsSync(tmpFile)) fs.unlinkSync(tmpFile); } catch {}
          sendError(res, 500, 'Save failed: ' + error.message);
        }
      });
      return;
    }
    if (pathname === '/api/meta') {
      if (req.method !== 'GET') { sendError(res, 405, 'Use GET'); return; }
      const targetFile = documents.get(reqUrl.searchParams.get('id'));
      if (!targetFile || !fs.existsSync(targetFile)) { sendError(res, 404, 'Document not found'); return; }
      const stat = fs.statSync(targetFile);
      res.writeHead(200, { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' });
      res.end(JSON.stringify({ mtimeMs: stat.mtimeMs, size: stat.size }));
      return;
    }
    if (pathname === '/api/open-external') {
      if (req.method !== 'POST') { sendError(res, 405, 'Use POST'); return; }
      const targetFile = documents.get(reqUrl.searchParams.get('id'));
      if (!targetFile || !fs.existsSync(targetFile)) { sendError(res, 404, 'Document not found'); return; }
      const child = spawn('explorer.exe', [targetFile], { detached: true, stdio: 'ignore' });
      child.unref();
      res.writeHead(200, { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' });
      res.end('{"ok":true}');
      return;
    }
    if (pathname === '/api/reveal') {
      if (req.method !== 'POST') { sendError(res, 405, 'Use POST'); return; }
      const targetFile = documents.get(reqUrl.searchParams.get('id'));
      if (!targetFile || !fs.existsSync(targetFile)) { sendError(res, 404, 'Document not found'); return; }
      const explorer = spawn('explorer.exe', ['/select,' + targetFile], { detached: true, stdio: 'ignore' });
      explorer.unref();
      const revealScript = path.join(__dirname, 'lib', 'reveal.ps1');
      if (fs.existsSync(revealScript)) {
        const raiser = spawn(
          'powershell.exe',
          ['-NoProfile', '-ExecutionPolicy', 'Bypass', '-WindowStyle', 'Hidden', '-File', revealScript],
          { env: { ...process.env, OFFICE_TARGET: targetFile }, detached: true, stdio: 'ignore' }
        );
        raiser.unref();
      }
      res.writeHead(200, { 'Content-Type': 'application/json', 'Cache-Control': 'no-store' });
      res.end('{"ok":true}');
      return;
    }
    // 3. Static assets
    if (WEBVIEW_DIR) {
      if (req.method !== 'GET') { sendError(res, 405, 'Use GET'); return; }
      const cleanPath = decodeURIComponent(pathname);
      const assetPath = path.resolve(WEBVIEW_DIR, '.' + cleanPath);
      const relative = path.relative(WEBVIEW_DIR, assetPath);
      if (relative.startsWith('..') || path.isAbsolute(relative)) { sendError(res, 403, 'Invalid asset path'); return; }
      if (fs.existsSync(assetPath) && fs.statSync(assetPath).isFile()) {
        const realRelative = path.relative(fs.realpathSync(WEBVIEW_DIR), fs.realpathSync(assetPath));
        if (realRelative.startsWith('..') || path.isAbsolute(realRelative)) { sendError(res, 403, 'Invalid asset path'); return; }
        const ext = path.extname(assetPath).toLowerCase();
        const mime = MIME_TYPES[ext] || 'application/octet-stream';

        if (cleanPath.toLowerCase().includes('powerpoint') && cleanPath.endsWith('.js')) {
          let js = fs.readFileSync(assetPath, 'utf8');
          js = js.replace('ad=192,od=108', 'ad=1440,od=810');
          res.writeHead(200, {
            'Content-Type': 'application/javascript; charset=utf-8',
            'Cache-Control': 'no-cache'
          });
          res.end(js);
          return;
        }

        res.writeHead(200, {
          'Content-Type': mime,
          'Cache-Control': 'no-cache'
        });
        const stream = fs.createReadStream(assetPath);
        stream.on('error', () => res.destroy());
        res.on('close', () => stream.destroy());
        stream.pipe(res);
        return;
      }
    }

    sendError(res, 404, 'Not found');
    } catch (error) {
      const status = error.status || (['ENOENT', 'ENOTDIR'].includes(error.code) ? 404 : error instanceof URIError ? 400 : error.code === 'EACCES' ? 403 : 500);
      sendError(res, status, status === 404 ? 'Document or resource not found' : status === 500 ? 'Unable to load document or resource' : error.message);
    }
  });
  return { server: previewServer, token };
}

// In-window interceptor script injected via CDP
function normalizeOfficePath(raw) {
  if (!raw) return '';
  for (let i = 0; i < 2 && !/^(?:file:|[a-z]:[\/]|\\)/i.test(raw); i++) {
    try { const next = decodeURIComponent(raw); if (next === raw) break; raw = next; } catch { break; }
  }
  if (/^file:/i.test(raw)) {
    try {
      let normalizedUrl = raw;
      if (/^file:\/{1,2}(?:[a-zA-Z]:|[a-zA-Z]%3A)/i.test(normalizedUrl)) {
        normalizedUrl = normalizedUrl.replace(/^file:\/{1,2}/i, 'file:///');
      } else if (/^file:[^/]/i.test(normalizedUrl)) {
        normalizedUrl = normalizedUrl.replace(/^file:/i, 'file:///');
      }
      const url = new URL(normalizedUrl);
      raw = decodeURIComponent(url.pathname);
      if (url.hostname && url.hostname !== 'localhost') raw = '\\\\' + url.hostname + raw;
      else raw = raw.replace(/^\/([a-z]:)/i, '$1');
    } catch {
      try {
        const stripped = decodeURIComponent(raw.replace(/^file:\/+/i, ''));
        if (/^[a-zA-Z]:/i.test(stripped)) return stripped.replace(/\//g, '\\');
      } catch {}
      return '';
    }
  }
  return raw.replace(/\//g, '\\');
}

function buildInjectionScript(serverPort, token) {
return `
(() => {
  if (window.__ag_office_dispose) window.__ag_office_dispose();
  const abort = new AbortController();
  const pendingTimers = new Set();
  const later = (fn, delay) => { const id = setTimeout(() => { pendingTimers.delete(id); fn(); }, delay); pendingTimers.add(id); };
  if (window.__ag_office_timer) {
    clearInterval(window.__ag_office_timer);
    window.__ag_office_timer = null;
  }

  const oldV5 = document.getElementById('ag-office-container-v5');
  if (oldV5) oldV5.remove();

  console.log('[Antigravity Office Viewer] Interceptor active.');

  if (window.__ag_office_session !== '${token}') {
    const oldV6 = document.getElementById('ag-office-container-v6');
    if (oldV6) oldV6.remove();
    for (const frame of (window.__ag_office_iframe_pool || new Map()).values()) frame.remove();
    window.__ag_office_iframe_pool = new Map();
    window.__ag_office_session = '${token}';
  }
  const iframePool = window.__ag_office_iframe_pool || new Map();
  window.__ag_office_iframe_pool = iframePool;

  const normalizeOfficePath = ${normalizeOfficePath.toString()};

  function getActiveOfficePath(rightPane) {
    const tabBtns = Array.from(rightPane.querySelectorAll('button[data-tab-id]'));
    const activeBtn = tabBtns.find(b => b.classList.contains('bg-secondary') || b.className.includes('bg-secondary'));

    let tabId = activeBtn ? activeBtn.getAttribute('data-tab-id') : null;
    if (!tabId) {
      const header = rightPane.querySelector('[data-active-tab-id]');
      if (header) tabId = header.getAttribute('data-active-tab-id');
    }

    if (tabId && tabId.startsWith('file__')) {
      const normalized = normalizeOfficePath(tabId.slice(6));
      if (/\\.(docx|dotx|xlsx|xlsm|xls|csv|tsv|ods|pptx|ppt|pptm)$/i.test(normalized)) {
        return normalized;
      }
    }

    if (activeBtn) {
      const title = (activeBtn.getAttribute('title') || activeBtn.textContent || '').trim();
      if (/\\.(docx|dotx|xlsx|xlsm|xls|csv|tsv|ods|pptx|ppt|pptm)$/i.test(title)) {
        for (const knownPath of iframePool.keys()) {
          if (knownPath.toLowerCase().endsWith('\\\\' + title.toLowerCase())) {
            return knownPath;
          }
        }
      }
    }

    const queryTab = new URLSearchParams(window.location.search || '').get('tab');
    if (queryTab && queryTab.startsWith('file__')) {
      const normalized = normalizeOfficePath(queryTab.slice(6));
      if (/\\.(docx|dotx|xlsx|xlsm|xls|csv|tsv|ods|pptx|ppt|pptm)$/i.test(normalized)) return normalized;
    }

    return null;
  }

  function getEditorCell(rightPane) {
    const subbar = rightPane.querySelector('[class*="group/file-row"]');
    if (!subbar) return null;
    const body = subbar.nextElementSibling;
    if (!body) return null;
    const splitContainer = body.querySelector('[style*="container-type: size"]');
    if (splitContainer && splitContainer.firstElementChild) {
      return splitContainer.firstElementChild;
    }
    return body;
  }

  function tick() {
    const rightPane = document.querySelector('.relative.flex-1.flex.min-w-0.h-full');
    let overlay = document.getElementById('ag-office-container-v6');

    if (!rightPane) {
      if (overlay) overlay.style.display = 'none';
      return;
    }

    const normKey = getActiveOfficePath(rightPane);

    if (normKey) {
      const targetCell = getEditorCell(rightPane);
      if (!targetCell) return;

      if (getComputedStyle(targetCell).position === 'static') {
        targetCell.style.position = 'relative';
      }

      if (!overlay) {
        overlay = document.createElement('div');
        overlay.id = 'ag-office-container-v6';
        targetCell.appendChild(overlay);
      } else if (overlay.parentElement !== targetCell) {
        targetCell.appendChild(overlay);
      }

      overlay.style.cssText = 'position:absolute;top:0;left:0;width:100%;height:100%;z-index:20;overflow:hidden;';
      overlay.style.display = 'block';

      const isPpt = normKey.endsWith('.pptx') || normKey.endsWith('.ppt') || normKey.endsWith('.pptm');
      overlay.style.background = isPpt ? '#ffffff' : 'var(--background, #1e1e1e)';

      // Clean up any stale keys from iframePool that start with 'file:'
      for (const k of Array.from(iframePool.keys())) {
        if (k.startsWith('file:') || k.startsWith('file\\\\')) {
          const oldIfr = iframePool.get(k);
          if (oldIfr) oldIfr.remove();
          iframePool.delete(k);
        }
      }

      let iframe = iframePool.get(normKey);
      if (!iframe) {
        for (const [k, v] of iframePool.entries()) {
          if (k.toLowerCase() === normKey.toLowerCase()) {
            iframe = v;
            iframePool.delete(k);
            iframePool.set(normKey, iframe);
            break;
          }
        }
      }
      if (!iframe) {
        iframe = document.createElement('iframe');
        iframe.setAttribute('allow', 'clipboard-read; clipboard-write');
        iframe.style.cssText = 'position:absolute;top:0;left:0;width:100%;height:100%;border:none;display:block;' +
          (isPpt ? 'background:#ffffff;' : 'background:var(--background, #1e1e1e);');
        iframe.src = 'http://127.0.0.1:${serverPort}?token=${token}&file=' + encodeURIComponent(normKey);
        iframe.title = 'Office document preview';
        overlay.appendChild(iframe);
        iframePool.set(normKey, iframe);
      } else {
        if (iframe.parentElement !== overlay) {
          overlay.appendChild(iframe);
        }
        if (iframe.style.display !== 'block') {
          iframe.style.display = 'block';
        }
      }

      for (const [key, ifr] of iframePool.entries()) {
        if (key.toLowerCase() !== normKey.toLowerCase() && ifr.style.display !== 'none') {
          ifr.style.display = 'none';
        }
      }

      if (typeof overlay.querySelectorAll === 'function') {
        for (const child of Array.from(overlay.querySelectorAll('iframe'))) {
          if (!Array.from(iframePool.values()).includes(child)) {
            child.remove();
          }
        }
      }

      const tabBtns = Array.from(rightPane.querySelectorAll('button[data-tab-id]'));
      if (tabBtns.length > 0) {
        const openKeys = new Set();
        for (const btn of tabBtns) {
          const tabId = btn.getAttribute('data-tab-id') || '';
          if (tabId.startsWith('file__')) {
            const p = normalizeOfficePath(tabId.slice(6));
            if (p) {
              openKeys.add(p);
              openKeys.add(p.toLowerCase());
            }
          }
          const title = (btn.getAttribute('title') || btn.textContent || '').trim().toLowerCase();
          if (title) openKeys.add(title);
        }
        for (const [key, ifr] of iframePool.entries()) {
          const baseName = key.split('\\\\').pop().toLowerCase();
          const keyLower = key.toLowerCase();
          if (keyLower !== normKey.toLowerCase() && !openKeys.has(key) && !openKeys.has(keyLower) && !openKeys.has(baseName)) {
            ifr.remove();
            iframePool.delete(key);
          }
        }
      }

      tabBtns.forEach(btn => {
        if (btn.querySelector('.italic') || btn.querySelector('[class*="italic"]')) {
          btn.dispatchEvent(new MouseEvent('dblclick', { bubbles: true, cancelable: true }));
        }
      });

      // Filter out invalid actions from subbar more-actions menu
      document.querySelectorAll('[role="menuitem"]').forEach(item => {
        const text = item.innerText.trim();
        if (['Copy Content', 'Search', '复制内容', '搜索'].includes(text)) {
          item.style.setProperty('display', 'none', 'important');
        }
      });
    } else {
      if (overlay && overlay.style.display !== 'none') {
        overlay.style.display = 'none';
      }
      for (const ifr of iframePool.values()) {
        if (ifr.style.display !== 'none') {
          ifr.style.display = 'none';
        }
      }
      document.querySelectorAll('[role="menuitem"]').forEach(item => {
        if (item.style.display === 'none') {
          item.style.removeProperty('display');
        }
      });
    }
  }

  const originalHistory = {};
  const wrappedHistory = {};
  let menuObserver;
  try {
    ['pushState', 'replaceState'].forEach(method => {
      const orig = history[method];
      if (orig) {
        originalHistory[method] = orig;
        history[method] = wrappedHistory[method] = function() {
          const res = orig.apply(this, arguments);
          later(tick, 0);
          return res;
        };
      }
    });
    window.addEventListener('popstate', () => later(tick, 0), { signal: abort.signal });
    document.addEventListener('click', (e) => {
      if (e.target && e.target.closest && e.target.closest('button[data-tab-id]')) {
        later(tick, 0);
        later(tick, 40);
      }
    }, { capture: true, signal: abort.signal });

    window.addEventListener('message', (e) => {
      const trusted = e.origin === 'http://127.0.0.1:${serverPort}' && [...iframePool.values()].some(frame => frame.style.display !== 'none' && frame.contentWindow === e.source);
      if (trusted && e.data && e.data.type === 'ag_office_copy' && typeof e.data.text === 'string') {
        try {
          navigator.clipboard.writeText(e.data.text).catch(() => {});
        } catch(err) {}
      }
    }, { signal: abort.signal });

    menuObserver = new MutationObserver((mutations) => {
      const rightPane = document.querySelector('.relative.flex-1.flex.min-w-0.h-full');
      if (!rightPane || !getActiveOfficePath(rightPane)) return;
      for (const m of mutations) {
        for (const node of m.addedNodes) {
          if (node.nodeType === 1) {
            const items = node.matches && node.matches('[role="menuitem"]')
              ? [node]
              : Array.from(node.querySelectorAll ? node.querySelectorAll('[role="menuitem"]') : []);
            items.forEach(item => {
              const text = item.innerText.trim();
              if (['Copy Content', 'Search', '复制内容', '搜索'].includes(text)) {
                item.style.setProperty('display', 'none', 'important');
              }
            });
          }
        }
      }
    });
    menuObserver.observe(document.body, { childList: true, subtree: true });
  } catch(e) {}

  window.__ag_office_dispose = () => {
    abort.abort();
    if (menuObserver) menuObserver.disconnect();
    clearInterval(window.__ag_office_timer);
    for (const timer of pendingTimers) clearTimeout(timer);
    for (const method of Object.keys(originalHistory)) {
      if (history[method] === wrappedHistory[method]) history[method] = originalHistory[method];
    }
  };
  window.__ag_office_timer = setInterval(tick, 500);
  tick();
})();
`;
}

async function main() {
  if (!Number.isInteger(serverPort) || serverPort < 1 || serverPort > 65535) throw new Error('OFFICE_VIEWER_PORT must be an integer between 1 and 65535');
  if (process.argv.includes('--stop')) { await stopService(serverPort); return; }
  if (process.argv.includes('--status')) {
    const status = await getJson(serverPort, '/health');
    if (status?.service !== 'antigravity-office-viewer') throw new Error('Viewer service is not running');
    console.log(JSON.stringify(status, null, 2)); return;
  }
  if (typeof WebSocket !== 'function') throw new Error('Node.js 22 or later with built-in WebSocket support is required');
  if (!WEBVIEW_DIR) throw new Error('Bundled webview resources are missing; reinstall the viewer');
  let controller;
  let pollTimer;
  let stopping = false;
  const close = () => {
    if (stopping) return;
    stopping = true;
    clearInterval(pollTimer);
    controller?.stop();
    removeState(serverPort, token);
    server.close();
    server.closeAllConnections();
  };
  const { server, token } = createPreviewServer({ shutdown: close, status: () => ({ cdpPort: controller?.port || null, attachedPages: controller?.attachedPages || 0 }) });
  try {
    await new Promise((resolve, reject) => { server.once('error', reject); server.listen(serverPort, '127.0.0.1', resolve); });
  } catch (error) {
    if (error.code === 'EADDRINUSE') {
      const existing = await getJson(serverPort, '/health');
      if (existing?.service === 'antigravity-office-viewer') { console.log('[Antigravity Office Viewer] Service already running.'); return; }
    }
    throw error;
  }
  try {
    writeState(serverPort, token);
    const requestedPort = process.env.OFFICE_VIEWER_CDP_PORT ? Number(process.env.OFFICE_VIEWER_CDP_PORT) : null;
    if (requestedPort !== null && (!Number.isInteger(requestedPort) || requestedPort < 1 || requestedPort > 65535)) throw new Error('Invalid OFFICE_VIEWER_CDP_PORT');
    controller = new CdpController({ script: buildInjectionScript(serverPort, token), requestedPort, onHostGone: process.argv.includes('--daemon') ? close : () => {} });
    pollTimer = setInterval(() => controller.poll(), 3000);
    controller.poll();
    process.once('SIGINT', close);
    process.once('SIGTERM', close);
    server.on('error', error => { console.error(error.message); close(); });
    console.log(`[Antigravity Office Viewer] HTTP server listening on http://127.0.0.1:${serverPort}`);
    console.log('[Antigravity Office Viewer] Waiting for Antigravity CDP. Use --status or --stop to manage the service.');
  } catch (error) { close(); throw error; }
}

if (require.main === module) main().catch(error => { console.error('[Antigravity Office Viewer]', error.message); process.exitCode = 1; });
module.exports = { createPreviewServer, buildInjectionScript, normalizeOfficePath };
