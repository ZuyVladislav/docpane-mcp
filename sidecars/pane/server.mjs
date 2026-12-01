// Antigravity UI Sidecar for DocPane: serves dist/app.html in sidecar transport mode
// on ANTIGRAVITY_SIDECAR_WEB_PORT and proxies UI calls + preview page assets to the
// running docpane-mcp bridge.
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import http from 'node:http';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const pluginRoot = path.resolve(__dirname, '..', '..');
const appHtmlPath = process.env.DOCPANE_APP_HTML || path.join(pluginRoot, 'dist', 'app.html');
const WEB_PORT = Number(process.env.ANTIGRAVITY_SIDECAR_WEB_PORT || process.env.PORT || 0);
const MAX_BODY_BYTES = 16 * 1024 * 1024;

function isPidAlive(pid) {
  if (!Number.isInteger(pid) || pid <= 0) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch (err) {
    return err?.code === 'EPERM';
  }
}

function candidateBridgeFiles() {
  const dirs = [];
  if (process.env.DOCPANE_DATA_DIR) dirs.push(process.env.DOCPANE_DATA_DIR);
  const home = os.homedir();
  dirs.push(path.join(home, '.gemini', 'antigravity', 'plugin_data', 'docpane-mcp'));
  dirs.push(path.join(home, '.docpane-mcp'));
  const seen = new Set();
  const out = [];
  for (const d of dirs) {
    const resolved = path.resolve(d);
    if (seen.has(resolved)) continue;
    seen.add(resolved);
    out.push(path.join(resolved, 'bridge.json'));
  }
  return out;
}

function readActiveBridge() {
  let best = null;
  let bestMtime = 0;
  for (const file of candidateBridgeFiles()) {
    try {
      if (!fs.existsSync(file)) continue;
      const st = fs.statSync(file);
      const data = JSON.parse(fs.readFileSync(file, 'utf8'));
      if (!data || !Number.isInteger(data.port) || data.port <= 0 || !data.token) continue;
      if (data.pid && !isPidAlive(data.pid)) continue;
      if (st.mtimeMs >= bestMtime) {
        best = data;
        bestMtime = st.mtimeMs;
      }
    } catch {}
  }
  return best;
}

function renderSidecarHtml() {
  if (!fs.existsSync(appHtmlPath)) {
    return '<!doctype html><html><body style="font-family:system-ui;padding:20px"><h3>DocPane UI bundle missing</h3><p>Run <code>npm run build:ui</code> in docpane-mcp.</p></body></html>';
  }
  const html = fs.readFileSync(appHtmlPath, 'utf8');
  const inject = '<script>window.__DOCPANE_TRANSPORT__="sidecar";</script>';
  if (html.includes('</head>')) {
    return html.replace('</head>', `${inject}\n</head>`);
  }
  return inject + html;
}

function sendJson(res, statusCode, obj) {
  res.writeHead(statusCode, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
  });
  res.end(JSON.stringify(obj));
}

function proxyRequest(bridge, req, res, targetPath) {
  const headers = {
    Authorization: `Bearer ${bridge.token}`,
  };
  if (req.headers['content-type']) headers['Content-Type'] = req.headers['content-type'];
  if (req.headers['content-length']) headers['Content-Length'] = req.headers['content-length'];

  const upstream = http.request(
    {
      hostname: '127.0.0.1',
      port: bridge.port,
      path: targetPath,
      method: req.method,
      headers,
      timeout: 60000,
    },
    upRes => {
      const outHeaders = {};
      for (const k of ['content-type', 'content-length', 'cache-control']) {
        if (upRes.headers[k] !== undefined) outHeaders[k] = upRes.headers[k];
      }
      res.writeHead(upRes.statusCode || 500, outHeaders);
      upRes.pipe(res);
    }
  );
  upstream.on('timeout', () => upstream.destroy(new Error('Bridge request timed out')));
  upstream.on('error', err => {
    if (!res.headersSent) {
      sendJson(res, 503, {
        ok: false,
        waiting: true,
        code: 'WAITING',
        error: `DocPane MCP bridge unavailable: ${err?.message || String(err)}`,
      });
    } else {
      res.destroy();
    }
  });
  if (req.method === 'POST') {
    let seen = 0;
    req.on('data', chunk => {
      seen += chunk.length;
      if (seen > MAX_BODY_BYTES) {
        upstream.destroy(new Error('Body too large'));
        req.destroy();
      }
    });
    req.pipe(upstream);
  } else {
    upstream.end();
  }
}

export function createSidecarServer() {
  return http.createServer((req, res) => {
    const parsed = new URL(req.url || '/', 'http://127.0.0.1');
    const urlPath = parsed.pathname;

    if (req.method === 'GET' && (urlPath === '/health' || urlPath === '/api/health')) {
      const bridge = readActiveBridge();
      sendJson(res, 200, { ok: true, bridgeConnected: Boolean(bridge) });
      return;
    }

    if (
      (req.method === 'POST' && (urlPath.endsWith('/api/call') || urlPath.endsWith('/api/upload-blob'))) ||
      (req.method === 'GET' && urlPath.includes('/api/preview/'))
    ) {
      const bridge = readActiveBridge();
      if (!bridge) {
        sendJson(res, 503, {
          ok: false,
          waiting: true,
          code: 'WAITING',
          error: 'Waiting for DocPane MCP server…',
        });
        return;
      }
      const apiIdx = urlPath.indexOf('/api/');
      const targetPath = (apiIdx >= 0 ? urlPath.slice(apiIdx) : urlPath) + (parsed.search || '');
      proxyRequest(bridge, req, res, targetPath);
      return;
    }

    if (req.method === 'GET') {
      const html = renderSidecarHtml();
      res.writeHead(200, {
        'Content-Type': 'text/html; charset=utf-8',
        'Cache-Control': 'no-store',
      });
      res.end(html);
      return;
    }

    sendJson(res, 405, { ok: false, error: 'Method not allowed' });
  });
}

const isMain = process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isMain) {
  const server = createSidecarServer();
  const stop = () => {
    server.close(() => process.exit(0));
    server.closeAllConnections?.();
    setTimeout(() => process.exit(0), 1000).unref();
  };
  for (const sig of ['SIGINT', 'SIGTERM', 'SIGHUP']) {
    process.on(sig, stop);
  }
  server.on('error', err => {
    console.error(`DocPane sidecar failed on port ${WEB_PORT}: ${err.message}`);
    process.exit(1);
  });
  server.listen(WEB_PORT, '127.0.0.1', () => {
    const addr = server.address();
    const boundPort = typeof addr === 'object' && addr ? addr.port : WEB_PORT;
    console.error(`DocPane sidecar listening on http://127.0.0.1:${boundPort}`);
  });
}
