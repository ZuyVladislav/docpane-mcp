// Localhost-only authenticated HTTP bridge allowing both the official Antigravity Sidecar pane
// (`sidecars/pane/server.mjs`) and the sandboxed MCP App iframe (via resourceDomains/connectDomains CSP)
// to drive OfficeBroker and stream rendered DOM preview pages with 0-latency browser zoom & scrolling.
import fs from 'node:fs';
import path from 'node:path';
import http from 'node:http';
import crypto from 'node:crypto';

const MAX_CALL_BODY_BYTES = 256 * 1024;
const MAX_UPLOAD_BODY_BYTES = 16 * 1024 * 1024;

function safeTokenEqual(a, b) {
  const ba = Buffer.from(String(a || ''), 'utf8');
  const bb = Buffer.from(String(b || ''), 'utf8');
  if (ba.length !== bb.length || ba.length === 0) return false;
  return crypto.timingSafeEqual(ba, bb);
}

function readJsonBody(req, maxBytes = MAX_CALL_BODY_BYTES) {
  return new Promise((resolve, reject) => {
    const chunks = [];
    let total = 0;
    req.on('data', chunk => {
      total += chunk.length;
      if (total > maxBytes) {
        reject(Object.assign(new Error('Request body too large'), { statusCode: 413 }));
        req.destroy();
        return;
      }
      chunks.push(chunk);
    });
    req.on('end', () => {
      try {
        const raw = Buffer.concat(chunks).toString('utf8').trim();
        resolve(raw ? JSON.parse(raw) : {});
      } catch {
        reject(Object.assign(new Error('Invalid JSON body'), { statusCode: 400 }));
      }
    });
    req.on('error', reject);
  });
}

function corsHeaders(extra = {}) {
  return {
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Headers': 'Authorization, Content-Type',
    'Access-Control-Allow-Methods': 'GET, POST, OPTIONS',
    'Cross-Origin-Resource-Policy': 'cross-origin',
    ...extra,
  };
}

function sendJson(res, statusCode, payload) {
  const body = JSON.stringify(payload);
  res.writeHead(statusCode, corsHeaders({
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
  }));
  res.end(body);
}

function extractPresentedToken(req, parsedUrl) {
  const auth = req.headers.authorization || '';
  if (auth.startsWith('Bearer ')) return auth.slice(7);
  return parsedUrl.searchParams.get('token') || '';
}

export async function dispatchUiTool(broker, tool, args = {}) {
  switch (tool) {
    case 'docpane_status':
      return broker.status();
    case 'docpane_ui_list_files':
      return broker.listWorkspaceFiles(args.dir || process.cwd());
    case 'docpane_ui_register_path':
      return broker.registerPath(args.path, args.source || 'card');
    case 'docpane_ui_find_name':
      return { name: args.name || '', matches: broker.findByName(args.name || '') };
    case 'docpane_ui_preview':
      return broker.previewFile(args.path, {
        waitReadyMs: args.wait_ms ?? 4500,
        force: Boolean(args.force),
        live: Boolean(args.live),
      });
    case 'docpane_ui_preview_status':
      return {
        ...broker.preview.getStatus(args.preview_id),
        bridge: broker.publicBridgeInfo(),
      };
    case 'docpane_ui_preview_upload_blob': {
      const buf = Buffer.from(String(args.base64 || ''), 'base64');
      return broker.resolveUploadedBlob(args.name || 'document.docx', buf, {
        candidatePaths: Array.isArray(args.candidate_paths) ? args.candidate_paths : [],
        waitReadyMs: args.wait_ms ?? 4500,
      });
    }
    case 'docpane_ui_export_preview_pdf':
      return broker.preview.exportPreviewPdf(args.preview_id, args.output_path || null);
    case 'docpane_ui_open_file': {
      let targetPath = args.path;
      if (!targetPath && args.preview_id) {
        const job = broker.preview.getJob(args.preview_id);
        targetPath = job?.path || job?.sourceFile || '';
      }
      return broker.open(targetPath, {
        displayMode: args.display_mode || null,
        fromUi: !args.from_card,
        fallbackPopout: Boolean(args.fallback_popout),
      });
    }
    case 'docpane_ui_open_system':
      return broker.openInSystem(args.path, { reveal: Boolean(args.reveal) });
    case 'docpane_ui_sync_bounds':
      return broker.syncBounds({
        pointer: args.pointer || null,
        screenRect: args.screen_rect || null,
        slotSize: args.slot_size || null,
        visible: args.visible !== false,
        mode: args.mode || null,
      });
    case 'docpane_ui_heartbeat':
      return broker.heartbeat({ visible: args.visible !== false });
    case 'docpane_ui_save':
      return broker.save({
        saveAsPath: args.save_as_path || null,
        force: Boolean(args.force),
      });
    case 'docpane_ui_export_pdf':
      return broker.exportPdf(args.output_path || null, args);
    case 'docpane_ui_close':
      return broker.close({ discard: Boolean(args.discard) });
    case 'docpane_ui_get_selection':
      return broker.readSelection();
    case 'docpane_ui_agent_stop':
      return broker.stopAgent();
    case 'docpane_ui_agent_resume':
      return broker.resumeAgent();
    default:
      throw Object.assign(new Error(`Unsupported bridge tool: ${tool}`), { code: 'UNKNOWN_TOOL', statusCode: 400 });
  }
}

export async function startSidecarBridge({ broker, dataDir }) {
  const resolvedDir = path.resolve(dataDir);
  fs.mkdirSync(resolvedDir, { recursive: true });
  const bridgeFile = path.join(resolvedDir, 'bridge.json');
  const token = crypto.randomBytes(32).toString('hex');

  const server = http.createServer(async (req, res) => {
    if (req.method === 'OPTIONS') {
      res.writeHead(204, corsHeaders());
      res.end();
      return;
    }

    const parsedUrl = new URL(req.url || '/', 'http://127.0.0.1');
    const urlPath = parsedUrl.pathname;

    const presented = extractPresentedToken(req, parsedUrl);
    if (!safeTokenEqual(presented, token)) {
      sendJson(res, 401, { ok: false, error: 'Unauthorized' });
      return;
    }

    if (req.method === 'GET' && urlPath === '/api/health') {
      sendJson(res, 200, { ok: true, pid: process.pid });
      return;
    }

    if (req.method === 'POST' && urlPath === '/api/call') {
      try {
        const body = await readJsonBody(req, MAX_CALL_BODY_BYTES);
        const tool = String(body?.tool || '');
        const args = (body?.args && typeof body.args === 'object') ? body.args : {};
        const result = await dispatchUiTool(broker, tool, args);
        sendJson(res, 200, { ok: true, result });
      } catch (err) {
        const status = Number.isInteger(err?.statusCode) ? err.statusCode : 400;
        sendJson(res, status, {
          ok: false,
          error: err?.message || String(err),
          code: err?.code || 'ERROR',
        });
      }
      return;
    }

    if (req.method === 'POST' && urlPath === '/api/upload-blob') {
      try {
        const body = await readJsonBody(req, MAX_UPLOAD_BODY_BYTES);
        const buf = Buffer.from(String(body?.base64 || ''), 'base64');
        const result = await broker.resolveUploadedBlob(body?.name || 'document.docx', buf, {
          candidatePaths: Array.isArray(body?.candidate_paths) ? body.candidate_paths : [],
          waitReadyMs: body?.wait_ms ?? 4500,
        });
        sendJson(res, 200, { ok: true, result });
      } catch (err) {
        const status = Number.isInteger(err?.statusCode) ? err.statusCode : 400;
        sendJson(res, status, { ok: false, error: err?.message || String(err), code: err?.code || 'ERROR' });
      }
      return;
    }

    // Preview routes:
    //   GET /api/preview/:id/page/:page?dpi=150&token=...
    //   GET /api/preview/:id/text/:page?token=...
    //   GET /api/preview/:id/search?q=...&token=...
    const pageMatch = req.method === 'GET' ? /^\/api\/preview\/([^/]+)\/page\/(\d+)$/.exec(urlPath) : null;
    if (pageMatch) {
      const previewId = decodeURIComponent(pageMatch[1]);
      const pageNum = Number(pageMatch[2]);
      const dpi = Number(parsedUrl.searchParams.get('dpi') || '150');
      try {
        const pngPath = await broker.preview.getPagePngPath(previewId, pageNum, dpi);
        const st = fs.statSync(pngPath);
        res.writeHead(200, corsHeaders({
          'Content-Type': 'image/png',
          'Content-Length': st.size,
          'Cache-Control': 'public, max-age=3600',
        }));
        const stream = fs.createReadStream(pngPath);
        stream.on('error', () => {
          if (!res.headersSent) res.writeHead(500);
          res.end();
        });
        stream.pipe(res);
      } catch (err) {
        const status = Number.isInteger(err?.statusCode) ? err.statusCode : 500;
        sendJson(res, status, { ok: false, error: err?.message || String(err), code: err?.code || 'ERROR' });
      }
      return;
    }

    const textMatch = req.method === 'GET' ? /^\/api\/preview\/([^/]+)\/text\/(\d+)$/.exec(urlPath) : null;
    if (textMatch) {
      const previewId = decodeURIComponent(textMatch[1]);
      const pageNum = Number(textMatch[2]);
      try {
        const data = await broker.preview.getPageText(previewId, pageNum);
        sendJson(res, 200, { ok: true, ...data });
      } catch (err) {
        const status = Number.isInteger(err?.statusCode) ? err.statusCode : 500;
        sendJson(res, status, { ok: false, error: err?.message || String(err), code: err?.code || 'ERROR' });
      }
      return;
    }

    const searchMatch = req.method === 'GET' ? /^\/api\/preview\/([^/]+)\/search$/.exec(urlPath) : null;
    if (searchMatch) {
      const previewId = decodeURIComponent(searchMatch[1]);
      const q = parsedUrl.searchParams.get('q') || '';
      try {
        const data = await broker.preview.search(previewId, q);
        sendJson(res, 200, { ok: true, ...data });
      } catch (err) {
        const status = Number.isInteger(err?.statusCode) ? err.statusCode : 500;
        sendJson(res, status, { ok: false, error: err?.message || String(err), code: err?.code || 'ERROR' });
      }
      return;
    }

    sendJson(res, 404, { ok: false, error: 'Not found' });
  });

  await new Promise((resolve, reject) => {
    server.once('error', reject);
    server.listen(0, '127.0.0.1', () => {
      server.removeListener('error', reject);
      resolve();
    });
  });

  const addr = server.address();
  const port = typeof addr === 'object' && addr ? addr.port : 0;

  if (typeof broker?.setBridgeInfo === 'function') {
    broker.setBridgeInfo({ port, token });
  }

  const meta = {
    port,
    token,
    pid: process.pid,
    startedAt: new Date().toISOString(),
  };
  const tmpFile = `${bridgeFile}.${process.pid}.tmp`;
  fs.writeFileSync(tmpFile, JSON.stringify(meta, null, 2), { mode: 0o600 });
  fs.renameSync(tmpFile, bridgeFile);

  let closed = false;
  async function close() {
    if (closed) return;
    closed = true;
    try {
      if (fs.existsSync(bridgeFile)) {
        const cur = JSON.parse(fs.readFileSync(bridgeFile, 'utf8'));
        if (cur?.pid === process.pid) {
          fs.unlinkSync(bridgeFile);
        }
      }
    } catch {}
    await new Promise(resolve => {
      server.close(() => resolve());
      server.closeAllConnections?.();
    });
  }

  return { port, token, bridgeFile, close };
}
