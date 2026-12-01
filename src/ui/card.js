import {
  App,
  applyDocumentTheme,
  applyHostFonts,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';

const app = new App({ name: 'docpane-mcp-card', version: '0.5.0' }, {});
// Standard Schema v1 passthrough validator for Antigravity's custom toggle-aux-pane extension
const TOGGLE_AUX_PANE_SCHEMA = {
  '~standard': {
    version: 1,
    vendor: 'docpane-mcp',
    validate: (value) => ({ value: (value && typeof value === 'object') ? value : {} }),
  },
};

const el = {
  btnMain: document.getElementById('btn-main'),
  badge: document.getElementById('badge'),
  name: document.getElementById('doc-name'),
  sub: document.getElementById('doc-sub'),
  btnPane: document.getElementById('btn-pane'),
  btnPopout: document.getElementById('btn-popout'),
  btnSystem: document.getElementById('btn-system'),
  btnPdf: document.getElementById('btn-pdf'),
  status: document.getElementById('status'),
};

let card = null;
let busy = false;

function fmtSize(bytes) {
  if (!Number.isFinite(bytes) || bytes <= 0) return '';
  if (bytes < 1024) return `${bytes} B`;
  if (bytes < 1024 * 1024) return `${(bytes / 1024).toFixed(1)} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(2)} MB`;
}

function pathToFileUri(filePath) {
  const normalized = String(filePath || '').trim().replace(/\\/g, '/');
  if (!normalized) return '';
  if (/^[a-zA-Z]:\//.test(normalized)) {
    const drive = normalized.slice(0, 2);
    const rest = normalized
      .slice(2)
      .split('/')
      .map(seg => encodeURIComponent(seg))
      .join('/');
    return `file:///${drive}${rest}`;
  }
  const encoded = normalized
    .split('/')
    .map(seg => encodeURIComponent(seg))
    .join('/');
  return `file://${encoded.startsWith('/') ? '' : '/'}${encoded}`;
}

function setStatus(text, kind = '') {
  el.status.textContent = text || '';
  el.status.className = 'status' + (text ? ' show' : '') + (kind ? ' ' + kind : '');
}

function render() {
  if (!card) return;
  const ext = String(card.extension || 'doc').toUpperCase();
  el.badge.textContent = ext;
  el.badge.className = 'badge ' + (card.kind || 'word');
  el.name.textContent = card.name || card.fileName || card.path;
  el.btnMain.title = card.path || '';

  const parts = [];
  if (card.size) parts.push(fmtSize(card.size));
  if (card.note) parts.push(card.note);
  else if (card.path) parts.push(card.path);
  el.sub.textContent = parts.join(' · ');

  el.btnMain.disabled = busy;
  el.btnPane.disabled = busy;
  el.btnPopout.disabled = busy;
  if (el.btnSystem) el.btnSystem.disabled = busy;
  el.btnPdf.disabled = busy;
}

async function callTool(name, args = {}) {
  const res = await app.callServerTool({ name, arguments: args });
  if (res?.isError) {
    throw new Error(res?.structuredContent?.error || res?.content?.[0]?.text || 'Action failed');
  }
  return res?.structuredContent ?? {};
}

async function openInSidePane() {
  if (!card?.path || busy) return;
  busy = true;
  setStatus('Opening in DocPane…');
  render();
  try {
    // 1. Register exact disk path on the server so the native Antigravity file viewer
    //    resolves the real source file immediately (for Ctrl+S & live Office editing).
    await callTool('docpane_ui_register_path', { path: card.path, source: 'card' }).catch(() => {});

    // 2. Open natively in an Antigravity side-pane fileView tab (same UX as VideoPane / PDF).
    const fileUri = pathToFileUri(card.path);
    if (fileUri) {
      try {
        const res = await app.request(
          {
            method: 'com.google.antigravity/toggle-aux-pane',
            params: { tabType: 'fileView', uri: fileUri },
          },
          TOGGLE_AUX_PANE_SCHEMA
        );
        if (!res?.isError) {
          setStatus('Opened in DocPane tab.', 'ok');
          return;
        }
      } catch {
        // Other MCP hosts answer -32601 (method not found); fall back seamlessly below.
      }
    }

    // 3. Fallback for hosts without toggle-aux-pane (or global view without a side pane):
    //    dock if the DocPane pane is already open, otherwise open in a clean desktop window.
    const st = await callTool('docpane_ui_open_file', {
      path: card.path,
      display_mode: 'docked',
      from_card: true,
      fallback_popout: true,
    });
    if (st.displayMode === 'docked') {
      setStatus('Opened in the DocPane side pane.', 'ok');
    } else {
      setStatus('Opened in desktop window.', 'ok');
    }
  } catch (err) {
    setStatus(err.message, 'err');
  } finally {
    busy = false;
    render();
  }
}

async function openPopout() {
  if (!card?.path || busy) return;
  busy = true;
  setStatus('Opening desktop window…');
  render();
  try {
    await callTool('docpane_ui_open_file', {
      path: card.path,
      display_mode: 'popout',
      from_card: true,
    });
    setStatus('Opened in standalone desktop editor window.', 'ok');
  } catch (err) {
    setStatus(err.message, 'err');
  } finally {
    busy = false;
    render();
  }
}

async function openInSystem() {
  if (!card?.path || busy) return;
  busy = true;
  setStatus('Opening in system app…');
  render();
  try {
    await callTool('docpane_ui_open_system', { path: card.path });
    setStatus('Opened original file in default desktop app.', 'ok');
  } catch (err) {
    setStatus(err.message, 'err');
  } finally {
    busy = false;
    render();
  }
}

async function exportPdf() {
  if (!card?.path || busy) return;
  busy = true;
  setStatus('Exporting PDF…');
  render();
  try {
    // Headless preview pipeline exports PDF silently without flashing a desktop window.
    const prev = await callTool('docpane_ui_preview', {
      path: card.path,
      wait_ms: 25000,
    });
    if (prev.status === 'ready' && prev.previewId) {
      const res = await callTool('docpane_ui_export_preview_pdf', { preview_id: prev.previewId });
      setStatus(`Exported PDF: ${res.pdfPath}`, 'ok');
      return;
    }
    throw new Error(prev.error || 'PDF export failed');
  } catch (err) {
    setStatus(err.message, 'err');
  } finally {
    busy = false;
    render();
  }
}

el.btnMain.onclick = () => void openInSidePane();
el.btnPane.onclick = () => void openInSidePane();
el.btnPopout.onclick = () => void openPopout();
if (el.btnSystem) el.btnSystem.onclick = () => void openInSystem();
el.btnPdf.onclick = () => void exportPdf();

app.ontoolresult = (result) => {
  const sc = result?.structuredContent;
  if (sc && sc.path) {
    card = sc;
    render();
  }
};

app.onhostcontextchanged = (ctx) => {
  if (ctx?.theme) applyDocumentTheme(ctx.theme);
  if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
  if (ctx?.styles?.css?.fonts) applyHostFonts(ctx.styles.css.fonts);
};

async function boot() {
  await app.connect();
  const ctx = app.getHostContext();
  if (ctx?.theme) applyDocumentTheme(ctx.theme);
  if (ctx?.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
  if (ctx?.styles?.css?.fonts) applyHostFonts(ctx.styles.css.fonts);
  render();
}

boot().catch(err => setStatus(err?.message || String(err), 'err'));
