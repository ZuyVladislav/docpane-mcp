import {
  App,
  applyDocumentTheme,
  applyHostFonts,
  applyHostStyleVariables,
} from '@modelcontextprotocol/ext-apps';

const IS_SIDECAR = typeof window !== 'undefined' && window.__DOCPANE_TRANSPORT__ === 'sidecar';
const app = IS_SIDECAR ? null : new App({ name: 'docpane-mcp', version: '0.5.0' }, {});

const ALLOWED_DPIS = [96, 120, 150, 200, 240];

const el = {
  // Picker header & sections
  pickerHeader: document.getElementById('picker-header'),
  btnBackDoc: document.getElementById('btn-back-doc'),
  picker: document.getElementById('picker'),
  viewerFallbackCard: document.getElementById('viewer-fallback-card'),
  viewerFallbackReason: document.getElementById('viewer-fallback-reason'),
  viewerFallbackList: document.getElementById('viewer-fallback-list'),
  openForm: document.getElementById('open-form'),
  pathInput: document.getElementById('path-input'),
  probes: document.getElementById('probes'),
  recentList: document.getElementById('recent-list'),
  workspaceList: document.getElementById('workspace-list'),

  // Preview toolbar & viewport
  previewBar: document.getElementById('preview-bar'),
  pvBadge: document.getElementById('pv-badge'),
  pvTitle: document.getElementById('pv-title'),
  pvCopyTag: document.getElementById('pv-copy-tag'),
  pvPageNav: document.getElementById('pv-page-nav'),
  btnPrevPage: document.getElementById('btn-prev-page'),
  pageInput: document.getElementById('page-input'),
  pageTotal: document.getElementById('page-total'),
  btnNextPage: document.getElementById('btn-next-page'),
  btnZoomOut: document.getElementById('btn-zoom-out'),
  zoomLabel: document.getElementById('zoom-label'),
  btnZoomIn: document.getElementById('btn-zoom-in'),
  btnZoomFit: document.getElementById('btn-zoom-fit'),
  btnSearchToggle: document.getElementById('btn-search-toggle'),
  btnPvRefresh: document.getElementById('btn-pv-refresh'),
  btnPvSendSel: document.getElementById('btn-pv-send-sel'),
  btnEditLive: document.getElementById('btn-edit-live'),
  btnPvPopout: document.getElementById('btn-pv-popout'),
  btnPvPdf: document.getElementById('btn-pv-pdf'),
  btnPvFiles: document.getElementById('btn-pv-files'),

  // Search bar
  searchBar: document.getElementById('search-bar'),
  searchInput: document.getElementById('search-input'),
  searchCount: document.getElementById('search-count'),
  btnSearchPrev: document.getElementById('btn-search-prev'),
  btnSearchNext: document.getElementById('btn-search-next'),
  btnSearchClose: document.getElementById('btn-search-close'),

  // Popout strip above preview
  popoutStrip: document.getElementById('popout-strip'),
  popoutDot: document.getElementById('popout-dot'),
  popoutLabel: document.getElementById('popout-label'),
  btnPopoutDock: document.getElementById('btn-popout-dock'),
  btnPopoutSave: document.getElementById('btn-popout-save'),
  btnPopoutRefresh: document.getElementById('btn-popout-refresh'),

  // Preview canvas
  previewWrap: document.getElementById('preview-wrap'),
  previewViewport: document.getElementById('preview-viewport'),

  // Live docked Office slot & bottom bar
  slot: document.getElementById('office-slot'),
  slotHint: document.getElementById('slot-hint'),
  slotTitle: document.getElementById('slot-title'),
  slotDesc: document.getElementById('slot-desc'),
  btnRedock: document.getElementById('btn-redock'),
  btnSlotPreview: document.getElementById('btn-slot-preview'),
  btnSlotPopout: document.getElementById('btn-slot-popout'),
  btnSlotFiles: document.getElementById('btn-slot-files'),
  liveFooter: document.getElementById('live-footer'),
  btnLivePreview: document.getElementById('btn-live-preview'),
  liveFooterTitle: document.getElementById('live-footer-title'),
  btnLiveSave: document.getElementById('btn-live-save'),
  btnLivePopout: document.getElementById('btn-live-popout'),
  btnLiveClose: document.getElementById('btn-live-close'),

  // Bottom notification banner
  banner: document.getElementById('banner'),
  bannerText: document.getElementById('banner-text'),
  bannerActions: document.getElementById('banner-actions'),
};

// Shared state

let state = { open: false, displayMode: 'docked', probe: {}, recent: [], workspace: null, bridge: null };
let bridgeInfo = null; // { port, token }
let viewMode = 'picker'; // 'picker' | 'preview' | 'live'
let isFileViewerSurface = false;
let handledViewerKey = '';
let viewerFallback = null;

// Preview state
let preview = null; // { previewId, path, name, extension, kind, status, stage, pageCount, pages, hasTextLayer, isBlob, error }
let previewPollTimer = null;
let zoomMode = 'fit'; // 'fit' | 'custom'
let zoomScale = 1.0;
let currentPage = 1;
let renderedPreviewId = '';
let renderedPreviewCount = 0;
const pageNodes = new Map(); // pageNum -> { card, img, loading, textLayer, highlightLayer, pill, meta, loadedDpi, loadingDpi, textLoaded, textLoading }
const visiblePages = new Set();
let pageIo = null;
let dpiRefreshTimer = null;

// Search state
let searchOpen = false;
let searchQuery = '';
let searchHits = []; // [{ page, x, y, w, h }]
let currentHitIdx = -1;
let searchSeq = 0;

// Live Office overlay state
let manuallyHidden = false;
let autoHiddenByPane = false;
let busy = false;
let canUpdateContext = false;
let lastKnownLiveId = '';
let lastFilePath = '';

let lastPointerOrigin = null;
let syncTimer = null;
let syncInFlight = false;
let pendingSyncMode = undefined;
let lastShownError = '';
let heartbeatInFlight = false;
let bannerAutoClearTimer = null;

let isSlotIntersecting = true;
let lastRafAt = performance.now();

function pumpRaf() {
  lastRafAt = performance.now();
  if (viewMode === 'live' && autoHiddenByPane && state.open && !manuallyHidden && state.displayMode !== 'popout') {
    if (isSlotReallyVisible()) {
      autoHiddenByPane = false;
      scheduleSync('docked', 16);
    }
  }
  requestAnimationFrame(pumpRaf);
}
requestAnimationFrame(pumpRaf);

function snapDpi(raw) {
  const n = Number(raw);
  if (!Number.isFinite(n) || n <= 0) return 150;
  let best = ALLOWED_DPIS[0];
  let bestDiff = Math.abs(n - best);
  for (const c of ALLOWED_DPIS) {
    const d = Math.abs(n - c);
    if (d < bestDiff) { best = c; bestDiff = d; }
  }
  return best;
}

function appLabelForKind(kind) {
  if (kind === 'excel') return 'Excel';
  if (kind === 'powerpoint') return 'PowerPoint';
  return 'Word';
}

function absorbBridge(obj) {
  const b = obj?.bridge;
  if (b && Number.isInteger(b.port) && b.port > 0 && b.token) {
    bridgeInfo = { port: b.port, token: b.token };
  }
}

function buildApiUrl(subPath, query = {}) {
  const params = new URLSearchParams();
  for (const [k, v] of Object.entries(query)) {
    if (v !== undefined && v !== null && v !== '') params.set(k, String(v));
  }
  if (IS_SIDECAR) {
    const qs = params.toString();
    return `./api${subPath}${qs ? `?${qs}` : ''}`;
  }
  if (!bridgeInfo?.port || !bridgeInfo?.token) return '';
  params.set('token', bridgeInfo.token);
  return `http://127.0.0.1:${bridgeInfo.port}/api${subPath}?${params.toString()}`;
}

function isSlotReallyVisible() {
  if (viewMode !== 'live') return false;
  if (document.hidden) return false;
  if (!isSlotIntersecting) return false;
  const r = el.slot.getBoundingClientRect();
  if (r.width < 80 || r.height < 80) return false;
  if (typeof el.slot.checkVisibility === 'function') {
    try {
      if (!el.slot.checkVisibility({ checkOpacity: true, checkVisibilityCSS: true })) return false;
    } catch {}
  }
  if (!IS_SIDECAR && (performance.now() - lastRafAt > 350)) return false;
  return true;
}

function setBanner(text, kind = '', actions = [], autoHideMs = 0) {
  clearTimeout(bannerAutoClearTimer);
  el.bannerActions.innerHTML = '';
  if (!text) {
    const wasShown = el.banner.classList.contains('show');
    el.banner.className = 'banner';
    el.bannerText.textContent = '';
    if (wasShown && viewMode === 'live' && state.open && state.displayMode === 'docked') {
      requestAnimationFrame(() => scheduleSync('docked', 16));
    }
    return;
  }
  el.bannerText.textContent = text;
  el.banner.className = 'banner show' + (kind ? ' ' + kind : '');
  for (const act of actions) {
    const b = document.createElement('button');
    b.textContent = act.label;
    if (act.primary) b.className = 'primary';
    b.onclick = act.onClick;
    el.bannerActions.appendChild(b);
  }
  if (viewMode === 'live' && state.open && state.displayMode === 'docked') {
    requestAnimationFrame(() => scheduleSync('docked', 16));
  }
  if (autoHideMs > 0) {
    bannerAutoClearTimer = setTimeout(() => setBanner(''), autoHideMs);
  }
}

async function callTool(name, args = {}) {
  if (IS_SIDECAR) {
    const resp = await fetch('./api/call', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ tool: name, args }),
    });
    const data = await resp.json().catch(() => ({}));
    if (!resp.ok || data?.ok === false) {
      const err = new Error(data?.error || `Sidecar bridge error (${resp.status})`);
      err.code = data?.code || (data?.waiting ? 'WAITING' : 'ERROR');
      throw err;
    }
    const result = data?.result ?? data ?? {};
    absorbBridge(result);
    return result;
  }
  const res = await app.callServerTool({ name, arguments: args });
  if (res?.isError) {
    const msg = res?.structuredContent?.error || res?.content?.[0]?.text || 'Tool call failed';
    const err = new Error(msg);
    err.code = res?.structuredContent?.code;
    throw err;
  }
  const sc = res?.structuredContent ?? {};
  absorbBridge(sc);
  return sc;
}

// Geometry & Live Office Docking

function computeGeometryPayload() {
  const r = el.slot.getBoundingClientRect();
  if (r.width < 80 || r.height < 80) return { pointer: null, screenRect: null, slotSize: null };
  const dpr = window.devicePixelRatio || 1;
  const slotSize = {
    width: Math.round(r.width * dpr),
    height: Math.round(r.height * dpr),
    topInIframe: Math.round(r.top * dpr),
    bottomInIframe: Math.round(Math.max(0, window.innerHeight - r.bottom) * dpr),
    dpr: Number(dpr.toFixed(4)),
  };

  const originFresh = Boolean(
    lastPointerOrigin &&
    (Date.now() - (lastPointerOrigin.ts || 0) < 400) &&
    Math.abs(lastPointerOrigin.winW - window.innerWidth) <= 1 &&
    Math.abs(lastPointerOrigin.winH - window.innerHeight) <= 1
  );
  if (!originFresh) {
    return { pointer: null, screenRect: null, slotSize };
  }
  const offsetX = Math.round((lastPointerOrigin.clientX - r.left) * dpr);
  const offsetY = Math.round((lastPointerOrigin.clientY - r.top) * dpr);
  const pointer = {
    screenX: lastPointerOrigin.screenX,
    screenY: lastPointerOrigin.screenY,
    offsetX,
    offsetY,
    dpr,
  };
  const fbLeft = Math.round(lastPointerOrigin.screenX * dpr - offsetX);
  const fbTop = Math.round(lastPointerOrigin.screenY * dpr - offsetY);
  return {
    pointer,
    screenRect: {
      left: fbLeft,
      top: fbTop,
      right: fbLeft + slotSize.width,
      bottom: fbTop + slotSize.height,
    },
    slotSize,
  };
}

function capturePointerOrigin(e) {
  if (typeof e.screenX !== 'number' || typeof e.clientX !== 'number') return;
  const r = el.slot.getBoundingClientRect();
  const dpr = window.devicePixelRatio || 1;
  const nextOx = Math.round(e.screenX - (e.clientX - r.left) * dpr);
  const nextOy = Math.round(e.screenY - (e.clientY - r.top) * dpr);
  const changed = !lastPointerOrigin ||
    Math.abs(lastPointerOrigin.originKeyX - nextOx) > 3 ||
    Math.abs(lastPointerOrigin.originKeyY - nextOy) > 3 ||
    Math.abs(lastPointerOrigin.winW - window.innerWidth) > 1 ||
    Math.abs(lastPointerOrigin.winH - window.innerHeight) > 1 ||
    Math.abs(lastPointerOrigin.dpr - dpr) > 0.01;
  lastPointerOrigin = {
    screenX: e.screenX,
    screenY: e.screenY,
    clientX: e.clientX,
    clientY: e.clientY,
    dpr,
    ts: Date.now(),
    originKeyX: nextOx,
    originKeyY: nextOy,
    winW: window.innerWidth,
    winH: window.innerHeight,
  };
  const wantDock = viewMode === 'live' && state.open && state.displayMode !== 'popout' && !manuallyHidden && isSlotReallyVisible();
  if (wantDock && (changed || state.displayMode === 'hidden' || state.stats?.visible === false)) {
    scheduleSync('docked', 16);
  }
}

window.addEventListener('pointermove', capturePointerOrigin, { passive: true });
window.addEventListener('pointerdown', capturePointerOrigin, { passive: true });
window.addEventListener('pointerenter', capturePointerOrigin, { passive: true });

function scheduleSync(explicitMode = null, delayMs = 0) {
  clearTimeout(syncTimer);
  if (delayMs <= 0) {
    if (!syncInFlight) void syncBounds(explicitMode);
    else pendingSyncMode = explicitMode;
    return;
  }
  syncTimer = setTimeout(() => { void syncBounds(explicitMode); }, delayMs);
}

async function syncBounds(explicitMode = null) {
  if (!state.open) return;
  if (syncInFlight) {
    pendingSyncMode = explicitMode;
    return;
  }
  const slotVisible = isSlotReallyVisible();
  const wantVisible = explicitMode === 'popout'
    ? true
    : (viewMode === 'live' && slotVisible && !manuallyHidden && explicitMode !== 'hidden');

  const { pointer, screenRect, slotSize } = computeGeometryPayload();
  if (wantVisible && (!explicitMode || explicitMode === 'docked') && !pointer && !screenRect && !slotSize) {
    return;
  }

  syncInFlight = true;
  try {
    const res = await callTool('docpane_ui_sync_bounds', {
      pointer,
      screen_rect: screenRect,
      slot_size: slotSize,
      visible: wantVisible,
      mode: explicitMode,
    });
    state = { ...state, ...res };
    render();
  } catch (err) {
    setBanner(err.message, 'error');
  } finally {
    syncInFlight = false;
    if (pendingSyncMode !== undefined) {
      const next = pendingSyncMode;
      pendingSyncMode = undefined;
      requestAnimationFrame(() => scheduleSync(next, 0));
    }
  }
}

// Native DOM Preview Engine (60 FPS Chromium zoom/scroll + text layer + search)

function clearPreviewPolling() {
  if (previewPollTimer) {
    clearTimeout(previewPollTimer);
    previewPollTimer = null;
  }
}

function isPreviewViewable() {
  return Boolean(preview && (preview.status === 'ready' || preview.status === 'partial'));
}

function resetPreviewDom() {
  if (pageIo) {
    pageIo.disconnect();
    pageIo = null;
  }
  pageNodes.clear();
  visiblePages.clear();
  renderedPreviewId = '';
  renderedPreviewCount = 0;
  el.previewViewport.innerHTML = '';
}

function computePageSize(meta) {
  const vw = el.previewViewport.clientWidth || window.innerWidth || 720;
  const availW = Math.max(220, vw - 32);
  const wPt = Number(meta?.widthPt) > 50 ? Number(meta.widthPt) : 595.28;
  const hPt = Number(meta?.heightPt) > 50 ? Number(meta.heightPt) : 841.89;
  const aspect = hPt / wPt;

  let width;
  if (zoomMode === 'fit') {
    width = Math.max(220, Math.min(availW, 960));
  } else {
    const css100 = wPt * (96 / 72);
    width = Math.max(180, Math.round(css100 * zoomScale));
  }
  const height = Math.max(120, Math.round(width * aspect));
  return { width: Math.round(width), height, wPt, hPt };
}

function desiredDpiForPage(node) {
  const { width, wPt } = computePageSize(node.meta);
  const dpr = window.devicePixelRatio || 1;
  const inches = Math.max(2, wPt / 72);
  const target = (width * dpr) / inches;
  return snapDpi(Math.max(120, Math.min(240, target * 1.05)));
}

function loadPageImage(pageNum, forceDpi = null) {
  if (!isPreviewViewable()) return;
  const node = pageNodes.get(pageNum);
  if (!node) return;
  const dpi = forceDpi || desiredDpiForPage(node);
  if (node.loadedDpi >= dpi && node.img.dataset.loaded === '1') return;
  if (node.loadingDpi === dpi) return;

  const url = buildApiUrl(`/preview/${encodeURIComponent(preview.previewId)}/page/${pageNum}`, { dpi });
  if (!url) return;

  const expectedId = preview.previewId;
  node.loadingDpi = dpi;
  const preloader = new Image();
  preloader.decoding = 'async';
  preloader.onload = () => {
    if (!preview || preview.previewId !== expectedId) return;
    node.img.src = url;
    node.img.dataset.loaded = '1';
    node.loadedDpi = dpi;
    node.loadingDpi = 0;
    node.loading.classList.add('hidden');
  };
  preloader.onerror = () => {
    if (!preview || preview.previewId !== expectedId) return;
    node.loadingDpi = 0;
    if (node.img.dataset.loaded !== '1') {
      node.loading.textContent = `Page ${pageNum} failed to load`;
    }
  };
  preloader.src = url;
}

function renderTextLayerLines(node, lines) {
  node.textLayer.innerHTML = '';
  if (!Array.isArray(lines) || !lines.length) return;
  const frag = document.createDocumentFragment();
  for (const line of lines) {
    if (!line?.t) continue;
    const span = document.createElement('span');
    span.textContent = line.t;
    span.style.left = `${(line.x * 100).toFixed(4)}%`;
    span.style.top = `${(line.y * 100).toFixed(4)}%`;
    span.style.height = `${(line.h * 100).toFixed(4)}%`;
    span.style.fontSize = `calc(var(--page-h) * ${(line.h * 0.86).toFixed(5)})`;
    span.dataset.targetW = String(line.w);
    frag.appendChild(span);
  }
  node.textLayer.appendChild(frag);
  fitTextLayerScale(node);
}

function fitTextLayerScale(node) {
  const cardW = node.card.clientWidth;
  if (cardW < 60) return;
  for (const span of node.textLayer.children) {
    const targetFrac = Number(span.dataset.targetW || '0');
    if (targetFrac <= 0) continue;
    span.style.transform = '';
    const naturalW = span.getBoundingClientRect().width;
    const targetW = cardW * targetFrac;
    if (naturalW > 2 && targetW > 2) {
      const sx = Math.max(0.45, Math.min(1.6, targetW / naturalW));
      span.style.transform = `scaleX(${sx.toFixed(4)})`;
    }
  }
}

async function loadPageText(pageNum) {
  if (!isPreviewViewable() || !preview.hasTextLayer) return;
  const node = pageNodes.get(pageNum);
  if (!node || node.textLoaded || node.textLoading) return;
  const url = buildApiUrl(`/preview/${encodeURIComponent(preview.previewId)}/text/${pageNum}`);
  if (!url) return;
  const expectedId = preview.previewId;
  node.textLoading = true;
  try {
    const resp = await fetch(url);
    if (!resp.ok) return;
    const data = await resp.json();
    if (!preview || preview.previewId !== expectedId) return;
    node.textLoaded = true;
    renderTextLayerLines(node, data.lines || []);
  } catch {
    // Non-fatal: image preview still works without text layer.
  } finally {
    node.textLoading = false;
  }
}

function renderSearchHighlights() {
  for (const [pageNum, node] of pageNodes) {
    node.highlightLayer.innerHTML = '';
    if (!searchHits.length) continue;
    const frag = document.createDocumentFragment();
    for (let i = 0; i < searchHits.length; i++) {
      const h = searchHits[i];
      if (h.page !== pageNum) continue;
      const box = document.createElement('div');
      box.className = 'search-hit' + (i === currentHitIdx ? ' current' : '');
      box.style.left = `${(h.x * 100).toFixed(3)}%`;
      box.style.top = `${(h.y * 100).toFixed(3)}%`;
      box.style.width = `${(h.w * 100).toFixed(3)}%`;
      box.style.height = `${(h.h * 100).toFixed(3)}%`;
      frag.appendChild(box);
    }
    node.highlightLayer.appendChild(frag);
  }
}

function layoutPreviewPages({ refreshDpi = false } = {}) {
  for (const [, node] of pageNodes) {
    const { width, height } = computePageSize(node.meta);
    node.card.style.width = `${width}px`;
    node.card.style.height = `${height}px`;
    node.card.style.setProperty('--page-h', `${height}px`);
    if (node.textLoaded) fitTextLayerScale(node);
  }
  updateZoomLabel();
  if (refreshDpi) {
    clearTimeout(dpiRefreshTimer);
    dpiRefreshTimer = setTimeout(() => {
      for (const p of visiblePages) loadPageImage(p);
    }, 200);
  }
}

function buildPreviewPages() {
  if (!isPreviewViewable()) return;
  const pages = Array.isArray(preview.pages) && preview.pages.length
    ? preview.pages
    : Array.from({ length: preview.pageCount || 1 }, (_, i) => ({ page: i + 1, widthPt: 595.28, heightPt: 841.89 }));

  const canAppend = Boolean(
    renderedPreviewId === preview.previewId &&
    pageNodes.size > 0 &&
    pages.length >= renderedPreviewCount
  );

  if (canAppend && pages.length === renderedPreviewCount) {
    for (const [pNum, node] of pageNodes) {
      if (node.pill) node.pill.textContent = preview.status === 'partial' ? `${pNum} / ${pages.length}…` : `${pNum} / ${pages.length}`;
    }
    layoutPreviewPages();
    updatePageCounter();
    return;
  }

  if (!canAppend) {
    resetPreviewDom();
    renderedPreviewId = preview.previewId;
    pageIo = new IntersectionObserver((entries) => {
      for (const entry of entries) {
        const p = Number(entry.target.dataset.page || '0');
        if (!p) continue;
        if (entry.isIntersecting) {
          visiblePages.add(p);
          loadPageImage(p);
          void loadPageText(p);
          if (p > 1) loadPageImage(p - 1);
          if (p < pageNodes.size) loadPageImage(p + 1);
        } else {
          visiblePages.delete(p);
        }
      }
    }, { root: el.previewViewport, rootMargin: '450px 0px', threshold: 0.01 });
  }

  renderedPreviewCount = pages.length;
  const frag = document.createDocumentFragment();
  const newlyAdded = [];
  for (const meta of pages) {
    const pageNum = Number(meta.page);
    const existing = pageNodes.get(pageNum);
    if (existing) {
      existing.meta = meta;
      if (existing.pill) existing.pill.textContent = preview.status === 'partial' ? `${pageNum} / ${pages.length}…` : `${pageNum} / ${pages.length}`;
      continue;
    }
    const { width, height } = computePageSize(meta);

    const card = document.createElement('div');
    card.className = 'page-card';
    card.dataset.page = String(pageNum);
    card.style.width = `${width}px`;
    card.style.height = `${height}px`;
    card.style.setProperty('--page-h', `${height}px`);

    const img = document.createElement('img');
    img.className = 'page-img';
    img.alt = `Page ${pageNum}`;
    img.draggable = false;

    const loading = document.createElement('div');
    loading.className = 'page-loading';
    loading.textContent = `Page ${pageNum}…`;

    const highlightLayer = document.createElement('div');
    highlightLayer.className = 'highlight-layer';

    const textLayer = document.createElement('div');
    textLayer.className = 'text-layer';

    const pill = document.createElement('span');
    pill.className = 'page-num-pill';
    pill.textContent = preview.status === 'partial' ? `${pageNum} / ${pages.length}…` : `${pageNum} / ${pages.length}`;

    card.append(img, loading, highlightLayer, textLayer, pill);
    frag.appendChild(card);

    const node = {
      card, img, loading, highlightLayer, textLayer, pill, meta,
      loadedDpi: 0, loadingDpi: 0, textLoaded: false, textLoading: false,
    };
    pageNodes.set(pageNum, node);
    newlyAdded.push(node);
  }
  if (newlyAdded.length) {
    el.previewViewport.appendChild(frag);
    for (const node of newlyAdded) {
      pageIo.observe(node.card);
    }
  }
  // Eagerly kick off page 1 at 150 DPI (guaranteed cache hit from server-side pre-warm!)
  const p1 = pageNodes.get(1);
  if (p1 && p1.img.dataset.loaded !== '1') {
    loadPageImage(1, 150);
    void loadPageText(1);
  }
  if (pageNodes.has(2) && visiblePages.has(1)) {
    loadPageImage(2);
  }
  renderSearchHighlights();
  updatePageCounter();
}

function updatePageCounter() {
  const total = preview?.pageCount || 1;
  el.pageTotal.textContent = preview?.status === 'partial' ? `/ ${total}…` : `/ ${total}`;
  if (document.activeElement !== el.pageInput) {
    el.pageInput.value = String(Math.max(1, Math.min(total, currentPage)));
  }
  el.btnPrevPage.disabled = currentPage <= 1;
  el.btnNextPage.disabled = currentPage >= total;
}

function updateZoomLabel() {
  if (zoomMode === 'fit') {
    el.zoomLabel.textContent = 'Fit';
    el.btnZoomFit.classList.add('active-btn');
  } else {
    el.zoomLabel.textContent = `${Math.round(zoomScale * 100)}%`;
    el.btnZoomFit.classList.remove('active-btn');
  }
}

function scrollToPage(pageNum) {
  const total = preview?.pageCount || 1;
  const clamped = Math.max(1, Math.min(total, Math.round(pageNum)));
  currentPage = clamped;
  updatePageCounter();
  const node = pageNodes.get(clamped);
  if (node) {
    node.card.scrollIntoView({ behavior: 'smooth', block: 'start' });
    loadPageImage(clamped);
    void loadPageText(clamped);
  }
}

function detectCurrentPageOnScroll() {
  if (!pageNodes.size) return;
  const vpRect = el.previewViewport.getBoundingClientRect();
  const pivot = vpRect.top + vpRect.height * 0.25;
  let bestPage = currentPage;
  let bestDist = Infinity;
  for (const [p, node] of pageNodes) {
    const r = node.card.getBoundingClientRect();
    const dist = (r.top <= pivot && r.bottom >= pivot) ? 0 : Math.min(Math.abs(r.top - pivot), Math.abs(r.bottom - pivot));
    if (dist < bestDist) {
      bestDist = dist;
      bestPage = p;
      if (dist === 0) break;
    }
  }
  if (bestPage !== currentPage) {
    currentPage = bestPage;
    updatePageCounter();
  }
}

function setZoom(nextMode, nextScale = zoomScale) {
  zoomMode = nextMode;
  zoomScale = Math.max(0.45, Math.min(3.0, Number(nextScale) || 1.0));
  layoutPreviewPages({ refreshDpi: true });
}

function stepZoom(delta) {
  if (zoomMode === 'fit') {
    const first = pageNodes.get(currentPage) || pageNodes.get(1);
    const curCss = first ? first.card.clientWidth : 700;
    const base100 = first ? (first.meta.widthPt * (96 / 72)) : 794;
    zoomScale = Math.max(0.5, Math.min(2.5, curCss / base100));
  }
  setZoom('custom', Math.round((zoomScale + delta) * 10) / 10);
}

async function runSearch(query) {
  searchQuery = String(query || '').trim();
  const mySeq = ++searchSeq;
  searchHits = [];
  currentHitIdx = -1;
  renderSearchHighlights();
  if (!searchQuery || !preview || preview.status !== 'ready') {
    el.searchCount.textContent = '';
    return;
  }
  const url = buildApiUrl(`/preview/${encodeURIComponent(preview.previewId)}/search`, { q: searchQuery });
  if (!url) return;
  el.searchCount.textContent = '…';
  try {
    const resp = await fetch(url);
    const data = await resp.json();
    if (mySeq !== searchSeq) return;
    searchHits = Array.isArray(data.hits) ? data.hits : [];
    if (searchHits.length > 0) {
      currentHitIdx = 0;
      el.searchCount.textContent = `1 / ${searchHits.length}${data.truncated ? '+' : ''}`;
      renderSearchHighlights();
      scrollToHit(0);
    } else {
      el.searchCount.textContent = data.unsupported ? 'N/A' : '0 / 0';
    }
  } catch {
    if (mySeq === searchSeq) el.searchCount.textContent = 'Err';
  }
}

function scrollToHit(idx) {
  if (!searchHits.length) return;
  currentHitIdx = ((idx % searchHits.length) + searchHits.length) % searchHits.length;
  el.searchCount.textContent = `${currentHitIdx + 1} / ${searchHits.length}`;
  renderSearchHighlights();
  const hit = searchHits[currentHitIdx];
  const node = pageNodes.get(hit.page);
  if (!node) return;
  currentPage = hit.page;
  updatePageCounter();
  loadPageImage(hit.page);
  const topOffset = node.card.offsetTop + Math.round(node.card.clientHeight * hit.y) - 90;
  el.previewViewport.scrollTo({ top: Math.max(0, topOffset), behavior: 'smooth' });
}

function toggleSearch(open) {
  searchOpen = open;
  el.searchBar.classList.toggle('hidden', !open);
  el.btnSearchToggle.classList.toggle('active-btn', open);
  if (open) {
    el.searchInput.focus();
    el.searchInput.select();
  } else {
    searchHits = [];
    currentHitIdx = -1;
    el.searchCount.textContent = '';
    renderSearchHighlights();
  }
}

function renderPreviewStage() {
  if (!preview) return;
  const ext = String(preview.extension || 'docx').toUpperCase();
  el.pvBadge.textContent = ext;
  el.pvBadge.className = 'badge ' + (preview.kind || 'word');
  el.pvTitle.textContent = preview.name || 'Document';
  el.pvTitle.title = preview.path || preview.name || '';
  el.pvCopyTag.classList.toggle('hidden', !preview.isBlob);
  el.btnEditLive.textContent = `Edit in ${appLabelForKind(preview.kind)}`;
  el.btnEditLive.disabled = busy;
  el.btnPvPopout.disabled = busy;
  el.btnPvPdf.disabled = busy || preview.status !== 'ready';
  el.btnPvRefresh.disabled = busy || preview.isBlob;

  const isLivePopout = Boolean(
    state.open &&
    state.displayMode === 'popout' &&
    (!preview.path || !state.source || state.source.toLowerCase() === preview.path.toLowerCase())
  );
  el.popoutStrip.classList.toggle('hidden', !isLivePopout);
  if (isLivePopout) {
    el.popoutDot.className = 'popout-dot' + (state.dirty ? ' dirty' : '');
    el.popoutLabel.textContent = `Editing in ${appLabelForKind(state.kind)} window${state.dirty ? ' (unsaved changes)' : ''}`;
  }

  if (isPreviewViewable()) {
    el.pvPageNav.classList.remove('hidden');
    buildPreviewPages();
  } else if (preview.status === 'error') {
    el.pvPageNav.classList.add('hidden');
    resetPreviewDom();
    const box = document.createElement('div');
    box.className = 'preview-state';
    box.innerHTML = `<h4>Preview unavailable</h4><p></p><div style="display:flex;gap:8px;justify-content:center;flex-wrap:wrap;"></div>`;
    box.querySelector('p').textContent = preview.error || 'Could not render preview for this document.';
    const actions = box.querySelector('div');
    const bLive = document.createElement('button');
    bLive.className = 'primary';
    bLive.textContent = `Open in ${appLabelForKind(preview.kind)}`;
    bLive.onclick = (e) => { capturePointerOrigin(e); void switchToLiveEditor('docked'); };
    const bRetry = document.createElement('button');
    bRetry.textContent = 'Retry preview';
    bRetry.onclick = () => { if (preview.path) void openPreview(preview.path, { force: true }); };
    actions.append(bLive, bRetry);
    el.previewViewport.appendChild(box);
  } else {
    el.pvPageNav.classList.add('hidden');
    resetPreviewDom();
    const box = document.createElement('div');
    box.className = 'preview-state';
    box.innerHTML = `<div class="spinner"></div><h4></h4><p></p>`;
    box.querySelector('h4').textContent = preview.name || 'Preparing preview…';
    box.querySelector('p').textContent = preview.stage === 'inspecting'
      ? 'Analyzing document pages…'
      : `Rendering exact ${appLabelForKind(preview.kind)} layout…`;
    el.previewViewport.appendChild(box);
  }
}

function schedulePreviewPoll() {
  clearPreviewPolling();
  if (!preview || (preview.status !== 'rendering' && preview.status !== 'partial') || !preview.previewId) return;
  const targetId = preview.previewId;
  previewPollTimer = setTimeout(async () => {
    if (!preview || preview.previewId !== targetId || (preview.status !== 'rendering' && preview.status !== 'partial')) return;
    try {
      const next = await callTool('docpane_ui_preview_status', { preview_id: targetId });
      if (!preview || preview.previewId !== targetId) return;
      preview = { ...preview, ...next };
      render();
      if (preview.status === 'rendering' || preview.status === 'partial') schedulePreviewPoll();
    } catch (err) {
      if (preview && preview.previewId === targetId) {
        if (preview.status === 'rendering') {
          preview.status = 'error';
          preview.error = err.message;
          render();
        }
      }
    }
  }, 250);
}

async function openPreview(filePath, { force = false, live = false } = {}) {
  const cleaned = String(filePath || '').trim().replace(/^["']|["']$/g, '');
  if (!cleaned) return;
  clearPreviewPolling();
  lastFilePath = cleaned;
  viewerFallback = null;

  // Hide any docked Win32 overlay first so DOM Preview is 100% unobstructed.
  if (state.open && state.displayMode === 'docked') {
    await syncBounds('hidden').catch(() => {});
  }

  const name = cleaned.split(/[\\/]/).pop() || 'Document';
  const ext = (name.split('.').pop() || 'docx').toLowerCase();
  const kind = ext === 'xlsx' ? 'excel' : ext === 'pptx' ? 'powerpoint' : 'word';

  viewMode = 'preview';
  currentPage = 1;
  searchHits = [];
  currentHitIdx = -1;
  preview = {
    previewId: '',
    path: cleaned,
    name,
    extension: ext,
    kind,
    status: 'rendering',
    stage: 'converting',
    pageCount: 0,
    pages: [],
    hasTextLayer: false,
    isBlob: false,
    error: null,
  };
  resetPreviewDom();
  render();

  try {
    const res = await callTool('docpane_ui_preview', {
      path: cleaned,
      wait_ms: 4500,
      force: Boolean(force),
      live: Boolean(live),
    });
    if (viewMode !== 'preview') return;
    preview = { ...preview, ...res };
    if (preview.path) lastFilePath = preview.path;
    render();
    if (preview.status === 'rendering' || preview.status === 'partial') {
      schedulePreviewPoll();
    }
  } catch (err) {
    preview = { ...preview, status: 'error', error: err.message };
    render();
  }
}

async function openUploadedBlobPreview(name, base64, candidatePaths = []) {
  clearPreviewPolling();
  const cleanName = String(name || 'document.docx');
  const ext = (cleanName.split('.').pop() || 'docx').toLowerCase();
  const kind = ext === 'xlsx' ? 'excel' : ext === 'pptx' ? 'powerpoint' : 'word';

  if (state.open && state.displayMode === 'docked') {
    await syncBounds('hidden').catch(() => {});
  }

  viewMode = 'preview';
  currentPage = 1;
  searchHits = [];
  currentHitIdx = -1;
  preview = {
    previewId: '',
    path: null,
    name: cleanName,
    extension: ext,
    kind,
    status: 'rendering',
    stage: 'converting',
    pageCount: 0,
    pages: [],
    hasTextLayer: false,
    isBlob: true,
    error: null,
  };
  resetPreviewDom();
  render();

  try {
    let res;
    const directUrl = buildApiUrl('/upload-blob');
    if (directUrl && base64.length > 65536) {
      const resp = await fetch(directUrl, {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ name: cleanName, base64, candidate_paths: candidatePaths, wait_ms: 4500 }),
      });
      const data = await resp.json().catch(() => ({}));
      if (!resp.ok || data?.ok === false) throw new Error(data?.error || `Upload failed (${resp.status})`);
      res = data.result || data;
      absorbBridge(res);
    } else {
      res = await callTool('docpane_ui_preview_upload_blob', {
        name: cleanName,
        base64,
        candidate_paths: candidatePaths,
        wait_ms: 4500,
      });
    }
    preview = { ...preview, ...res };
    if (preview.path) lastFilePath = preview.path;
    render();
    if (preview.status === 'rendering' || preview.status === 'partial') {
      schedulePreviewPoll();
    }
  } catch (err) {
    preview = { ...preview, status: 'error', error: err.message };
    render();
  }
}

// File Viewer Entrypoint Handler (Antigravity type: 'file')

async function handleFileViewerPayload(viewerFile, matchedPaths = []) {
  isFileViewerSurface = true;
  const key = viewerFile?.resourceUri || viewerFile?.path || viewerFile?.uri || viewerFile?.name || '';
  if (!key || handledViewerKey === key) return;
  handledViewerKey = key;

  const matches = Array.isArray(matchedPaths) ? matchedPaths : [];
  const top = matches[0];
  const strongMatch = Boolean(
    top?.path && (
      top.source === 'host' ||
      (top.source === 'card' && top.ageMs !== null && top.ageMs < 30000) ||
      matches.length === 1
    )
  );
  if (strongMatch) {
    await openPreview(top.path);
    return;
  }

  // Try reading bytes via antigravity-file:// (up to 10 MiB) and match SHA-256 against disk candidates.
  if (app && viewerFile?.resourceUri?.startsWith('antigravity-file://')) {
    try {
      setBanner(`Loading ${viewerFile.name || 'document'}…`);
      const res = await app.readServerResource({ uri: viewerFile.resourceUri });
      const item = res?.contents?.[0];
      if (item?.blob) {
        setBanner('');
        await openUploadedBlobPreview(
          viewerFile.name || 'document.docx',
          item.blob,
          matches.map(m => m.path).filter(Boolean)
        );
        return;
      }
    } catch {
      // >10 MiB exceeds antigravity-file:// read limit; fall back to disk matches below.
    }
    setBanner('');
  }

  if (matches.length > 0) {
    viewerFallback = {
      name: viewerFile?.name || 'document',
      matches,
      reason: matches.length > 1
        ? `Multiple files named "${viewerFile?.name}" were found. Choose which one to open:`
        : 'File exceeds the 10 MB direct transfer limit. Select the matching file on disk:',
    };
    viewMode = 'picker';
    render();
    return;
  }

  viewerFallback = {
    name: viewerFile?.name || 'document',
    matches: [],
    reason: `Could not locate "${viewerFile?.name || 'file'}" automatically (files over 10 MB cannot be transferred inline). Paste its full path below:`,
  };
  viewMode = 'picker';
  render();
}

// Live Desktop Office Actions

async function switchToLiveEditor(targetMode = 'docked') {
  const targetPath = preview?.path || state.source || lastFilePath || '';
  const targetPreviewId = !targetPath ? preview?.previewId : undefined;
  if ((!targetPath && !targetPreviewId) || busy) return;
  busy = true;
  setBanner(`Launching ${appLabelForKind(preview?.kind || state.kind)}…`);
  render();
  try {
    const res = await callTool('docpane_ui_open_file', {
      path: targetPath || undefined,
      preview_id: targetPreviewId,
      display_mode: targetMode,
    });
    state = { ...state, ...res };
    if (res.id) lastKnownLiveId = res.id;
    if (res.source) lastFilePath = res.source;
    manuallyHidden = false;
    autoHiddenByPane = false;
    setBanner(res.restoredFromRecovery ? 'Restored unsaved recovery draft.' : '', res.restoredFromRecovery ? 'warn' : '', [], 3500);

    if (targetMode === 'popout') {
      // Keep crisp DOM preview visible inside the tab while editing in the standalone Office window!
      if (!preview && res.source) {
        void openPreview(res.source);
      } else {
        viewMode = 'preview';
        render();
      }
    } else {
      viewMode = 'live';
      render();
      requestAnimationFrame(() => scheduleSync('docked', 16));
    }
  } catch (err) {
    setBanner(err.message, 'error');
  } finally {
    busy = false;
    render();
  }
}

async function returnFromLiveToPreview() {
  if (busy) return;
  const targetPath = state.source || preview?.path || lastFilePath;
  const liveDirty = Boolean(state.open && state.dirty);
  if (state.open && state.displayMode === 'docked') {
    await syncBounds('hidden').catch(() => {});
  }
  if (targetPath) {
    await openPreview(targetPath, { force: true, live: liveDirty });
  } else {
    viewMode = 'picker';
    render();
    void refreshFiles();
  }
}

async function saveDocument(force = false) {
  if (!state.open || busy) return;
  busy = true;
  setBanner('Saving document…');
  render();
  try {
    const res = await callTool('docpane_ui_save', { force });
    state = { ...state, ...(res.state || {}), dirty: false };
    if (res.path) lastFilePath = res.path;
    setBanner(`Saved: ${res.path}`, 'ok', [], 2500);
    if (viewMode === 'preview' && res.path) {
      void openPreview(res.path, { force: true });
    }
  } catch (err) {
    if (err.code === 'CONFLICT') {
      setBanner(err.message, 'warn', [
        { label: 'Overwrite anyway', primary: true, onClick: () => saveDocument(true) },
        { label: 'Dismiss', onClick: () => setBanner('') },
      ]);
    } else {
      setBanner(err.message, 'error');
    }
  } finally {
    busy = false;
    render();
  }
}

async function exportCurrentPdf() {
  if (busy) return;
  busy = true;
  setBanner('Saving PDF…');
  render();
  try {
    if (preview?.status === 'ready' && preview.previewId && !(state.open && state.dirty)) {
      const res = await callTool('docpane_ui_export_preview_pdf', { preview_id: preview.previewId });
      setBanner(`PDF saved: ${res.pdfPath}`, 'ok', [], 3500);
    } else if (state.open) {
      const res = await callTool('docpane_ui_export_pdf', {});
      setBanner(`PDF exported: ${res.pdfPath}`, 'ok', [], 3500);
    }
  } catch (err) {
    setBanner(err.message, 'error');
  } finally {
    busy = false;
    render();
  }
}

async function closeLiveDocument(discard = false) {
  if (!state.open || busy) return;
  busy = true;
  render();
  try {
    const prevSource = state.source;
    const res = await callTool('docpane_ui_close', { discard });
    if (res.needsConfirmation) {
      setBanner('You have unsaved edits in this document.', 'warn', [
        { label: 'Save & Close', primary: true, onClick: async () => { await saveDocument(false); await closeLiveDocument(false); } },
        { label: 'Discard edits', onClick: () => closeLiveDocument(true) },
        { label: 'Cancel', onClick: () => setBanner('') },
      ]);
    } else {
      state = { ...state, ...(res.state || {}), open: false };
      manuallyHidden = false;
      autoHiddenByPane = false;
      setBanner('');
      if (prevSource || lastFilePath) {
        void openPreview(prevSource || lastFilePath, { force: true });
      } else {
        viewMode = 'picker';
        void refreshFiles();
      }
    }
  } catch (err) {
    setBanner(err.message, 'error');
  } finally {
    busy = false;
    render();
  }
}

async function sendPreviewSelectionToChat() {
  if (!canUpdateContext || !app || !preview) return;
  const selText = String(window.getSelection?.()?.toString() || '').trim();
  if (!selText) return;
  try {
    const header = `[Document excerpt ${preview.name} · page ${currentPage}]`;
    await app.updateModelContext({
      content: [{ type: 'text', text: `${header}\n${selText}` }],
    });
    setBanner('Selected text attached to your next chat message.', 'ok', [], 2500);
  } catch (err) {
    setBanner(err?.message || 'Failed to attach selection', 'error');
  }
}

async function refreshFiles() {
  try {
    const listing = await callTool('docpane_ui_list_files', {});
    state.workspace = listing;
    if (listing.recent) state.recent = listing.recent;
    render();
  } catch {}
}

// Rendering UI Shell

function renderFileList(container, items, isRecent = false) {
  container.innerHTML = '';
  if (!items || !items.length) {
    const empty = document.createElement('div');
    empty.style.color = 'var(--fg2)';
    empty.style.fontSize = '12px';
    empty.textContent = isRecent ? 'No recent documents yet.' : 'No .docx / .xlsx / .pptx files found in workspace.';
    container.appendChild(empty);
    return;
  }
  for (const item of items) {
    const fullPath = typeof item === 'string' ? item : item.path;
    const name = typeof item === 'string' ? fullPath.split(/[\\/]/).pop() : item.name;
    const ext = (fullPath.split('.').pop() || '').toLowerCase();
    const kind = ext === 'xlsx' ? 'excel' : ext === 'pptx' ? 'powerpoint' : 'word';

    const btn = document.createElement('button');
    btn.className = 'file-item';
    btn.disabled = busy;
    btn.innerHTML = `<span class="badge ${kind}">${ext.toUpperCase()}</span><strong></strong><span class="file-path"></span>`;
    btn.querySelector('strong').textContent = name;
    btn.querySelector('.file-path').textContent = fullPath;
    btn.onclick = () => {
      void openPreview(fullPath);
    };
    container.appendChild(btn);
  }
}

function render() {
  const isPicker = viewMode === 'picker';
  const isPreview = viewMode === 'preview';
  const isLive = viewMode === 'live';

  el.pickerHeader.classList.toggle('hidden', !isPicker);
  el.btnBackDoc.classList.toggle('hidden', !(preview || state.open));
  el.picker.classList.toggle('hidden', !isPicker);

  el.previewBar.classList.toggle('hidden', !isPreview);
  el.previewWrap.classList.toggle('hidden', !isPreview);
  if (!isPreview) {
    el.searchBar.classList.add('hidden');
    el.popoutStrip.classList.add('hidden');
  } else {
    el.searchBar.classList.toggle('hidden', !searchOpen);
  }

  el.slot.classList.toggle('hidden', !isLive);
  el.liveFooter.classList.toggle('hidden', !isLive);

  if (isPreview) {
    renderPreviewStage();
  }

  if (isLive) {
    el.slotTitle.textContent = state.name || preview?.name || 'DocPane';
    const showHintCard = !state.open || (state.displayMode === 'popout') || manuallyHidden;
    el.slotHint.classList.toggle('hidden', !showHintCard);
    if (state.displayMode === 'popout') {
      el.slotDesc.textContent = 'Editing in a standalone desktop window. Click "Dock here" to align it back over this pane.';
    } else if (manuallyHidden) {
      el.slotDesc.textContent = 'Desktop window is temporarily hidden. Click "Dock here" to resume.';
    }
    el.liveFooterTitle.textContent = `${state.name || ''}${state.dirty ? ' • unsaved' : ''}`;
    el.btnLiveSave.disabled = busy || !state.open;
    el.btnLiveClose.disabled = busy || !state.open;
  }

  if (isPicker) {
    if (viewerFallback) {
      el.viewerFallbackCard.classList.remove('hidden');
      el.viewerFallbackReason.textContent = viewerFallback.reason || '';
      renderFileList(el.viewerFallbackList, viewerFallback.matches || [], false);
    } else {
      el.viewerFallbackCard.classList.add('hidden');
    }

    const p = state.probe || {};
    el.probes.innerHTML = '';
    if (p.oxdocx?.available) {
      const oxPill = document.createElement('span');
      oxPill.className = 'pill ok';
      oxPill.textContent = p.oxdocx.version ? `OxDocx ${p.oxdocx.version} ✓` : 'OxDocx ✓';
      oxPill.title = `Native headless .docx preview & PDF engine (${p.oxdocx.binary || 'detected'})`;
      el.probes.appendChild(oxPill);
    }
    for (const [label, val] of [['DOCX / DOC', p.word], ['XLSX', p.excel], ['PPTX', p.powerpoint]]) {
      const pill = document.createElement('span');
      pill.className = 'pill ' + (val ? 'ok' : 'no');
      pill.textContent = val ? `${label} ✓` : `${label} — unavailable`;
      pill.title = val || 'Compatible desktop editor not detected on this machine';
      el.probes.appendChild(pill);
    }
    if (p.reason && !p.supported) {
      const warn = document.createElement('div');
      warn.style.color = p.oxdocx?.available ? 'var(--muted, #64748b)' : 'var(--danger)';
      warn.style.marginTop = '6px';
      warn.textContent = p.oxdocx?.available
        ? 'Instant .docx preview & PDF export are powered by OxDocx. Install Microsoft Office or LibreOffice for live editing or .doc/.xlsx/.pptx.'
        : p.reason;
      el.probes.appendChild(warn);
    }

    renderFileList(el.recentList, state.recent || [], true);
    renderFileList(el.workspaceList, state.workspace?.files || [], false);
  }
}

function hideForPaneSwitch() {
  if (viewMode !== 'live' || !state.open || state.displayMode === 'popout') return;
  autoHiddenByPane = true;
  void callTool('docpane_ui_heartbeat', { visible: false }).catch(() => {});
}

// Event wiring

el.openForm.addEventListener('submit', e => {
  e.preventDefault();
  void openPreview(el.pathInput.value);
});

el.btnBackDoc.onclick = () => {
  if (preview) {
    viewMode = 'preview';
    render();
  } else if (state.open) {
    viewMode = 'live';
    manuallyHidden = false;
    render();
    requestAnimationFrame(() => scheduleSync(state.displayMode === 'popout' ? 'popout' : 'docked', 16));
  }
};

// Preview toolbar events
el.btnPrevPage.onclick = () => scrollToPage(currentPage - 1);
el.btnNextPage.onclick = () => scrollToPage(currentPage + 1);
el.pageInput.addEventListener('keydown', e => {
  if (e.key === 'Enter') {
    const n = parseInt(el.pageInput.value, 10);
    if (Number.isFinite(n)) scrollToPage(n);
    el.pageInput.blur();
  }
});
el.btnZoomOut.onclick = () => stepZoom(-0.15);
el.btnZoomIn.onclick = () => stepZoom(0.15);
el.btnZoomFit.onclick = () => setZoom('fit', 1.0);
el.btnSearchToggle.onclick = () => toggleSearch(!searchOpen);
el.btnPvRefresh.onclick = () => {
  if (preview?.path) void openPreview(preview.path, { force: true, live: Boolean(state.open && state.dirty) });
};
el.btnPvSendSel.onclick = () => void sendPreviewSelectionToChat();
el.btnEditLive.onclick = (e) => { capturePointerOrigin(e); void switchToLiveEditor('docked'); };
el.btnPvPopout.onclick = () => void switchToLiveEditor('popout');
el.btnPvPdf.onclick = () => void exportCurrentPdf();
el.btnPvFiles.onclick = () => {
  viewMode = 'picker';
  render();
  void refreshFiles();
};

// Search bar events
let searchInputTimer = null;
el.searchInput.addEventListener('input', () => {
  clearTimeout(searchInputTimer);
  searchInputTimer = setTimeout(() => void runSearch(el.searchInput.value), 180);
});
el.searchInput.addEventListener('keydown', e => {
  if (e.key === 'Enter') {
    e.preventDefault();
    if (searchHits.length) scrollToHit(currentHitIdx + (e.shiftKey ? -1 : 1));
    else void runSearch(el.searchInput.value);
  } else if (e.key === 'Escape') {
    toggleSearch(false);
  }
});
el.btnSearchPrev.onclick = () => scrollToHit(currentHitIdx - 1);
el.btnSearchNext.onclick = () => scrollToHit(currentHitIdx + 1);
el.btnSearchClose.onclick = () => toggleSearch(false);

// Popout strip events
el.btnPopoutDock.onclick = (e) => {
  capturePointerOrigin(e);
  viewMode = 'live';
  manuallyHidden = false;
  autoHiddenByPane = false;
  render();
  requestAnimationFrame(() => scheduleSync('docked', 16));
};
el.btnPopoutSave.onclick = () => void saveDocument(false);
el.btnPopoutRefresh.onclick = () => {
  const p = preview?.path || state.source;
  if (p) void openPreview(p, { force: true, live: Boolean(state.open && state.dirty) });
};

// Live slot & footer events
el.btnRedock.onclick = (e) => {
  capturePointerOrigin(e);
  manuallyHidden = false;
  autoHiddenByPane = false;
  void syncBounds('docked');
};
el.btnSlotPreview.onclick = () => void returnFromLiveToPreview();
el.btnSlotPopout.onclick = () => {
  manuallyHidden = false;
  void syncBounds('popout').then(() => {
    if (preview || state.source) {
      if (!preview && state.source) void openPreview(state.source);
      else { viewMode = 'preview'; render(); }
    }
  });
};
el.btnSlotFiles.onclick = () => {
  viewMode = 'picker';
  render();
  void syncBounds('hidden');
  void refreshFiles();
};
el.btnLivePreview.onclick = () => void returnFromLiveToPreview();
el.btnLiveSave.onclick = () => void saveDocument(false);
el.btnLivePopout.onclick = () => {
  void syncBounds('popout').then(() => {
    if (preview) {
      viewMode = 'preview';
      render();
    } else if (state.source) {
      void openPreview(state.source, { live: Boolean(state.dirty) });
    }
  });
};
el.btnLiveClose.onclick = () => void closeLiveDocument(false);

// Preview scroll, wheel zoom & keyboard shortcuts
let scrollTickScheduled = false;
el.previewViewport.addEventListener('scroll', () => {
  if (scrollTickScheduled) return;
  scrollTickScheduled = true;
  requestAnimationFrame(() => {
    scrollTickScheduled = false;
    detectCurrentPageOnScroll();
  });
}, { passive: true });

el.previewViewport.addEventListener('wheel', e => {
  if (e.ctrlKey && viewMode === 'preview') {
    e.preventDefault();
    stepZoom(e.deltaY < 0 ? 0.1 : -0.1);
  }
}, { passive: false });

document.addEventListener('keydown', e => {
  if (viewMode !== 'preview') return;
  if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'f') {
    e.preventDefault();
    toggleSearch(true);
  } else if (e.key === 'Escape' && searchOpen) {
    toggleSearch(false);
  }
});

document.addEventListener('selectionchange', () => {
  if (viewMode !== 'preview' || !canUpdateContext) {
    el.btnPvSendSel.classList.add('hidden');
    return;
  }
  const text = String(window.getSelection?.()?.toString() || '').trim();
  el.btnPvSendSel.classList.toggle('hidden', text.length < 2);
});

const previewResizeObs = new ResizeObserver(() => {
  if (viewMode === 'preview' && isPreviewViewable()) {
    layoutPreviewPages({ refreshDpi: true });
  }
});
previewResizeObs.observe(el.previewViewport);

// Visibility & resize observers for Live Office overlay
document.addEventListener('visibilitychange', () => {
  if (viewMode !== 'live' || !state.open || state.displayMode === 'popout') return;
  if (document.hidden) {
    hideForPaneSwitch();
  } else if (!manuallyHidden) {
    autoHiddenByPane = false;
    requestAnimationFrame(() => scheduleSync('docked', 16));
  }
});

window.addEventListener('pagehide', hideForPaneSwitch);
window.addEventListener('beforeunload', hideForPaneSwitch);

const interObs = new IntersectionObserver((entries) => {
  const entry = entries[entries.length - 1];
  isSlotIntersecting = Boolean(entry && entry.isIntersecting && entry.intersectionRatio > 0.05);
  if (viewMode !== 'live' || !state.open || state.displayMode === 'popout') return;
  if (!isSlotIntersecting) {
    hideForPaneSwitch();
  } else if (autoHiddenByPane && !manuallyHidden) {
    autoHiddenByPane = false;
    requestAnimationFrame(() => scheduleSync('docked', 16));
  }
}, { threshold: [0, 0.05, 0.25] });
interObs.observe(el.slot);

let lastKnownDpr = window.devicePixelRatio || 1;
let zoomSettlingUntil = 0;

function onZoomChanged(nextDpr) {
  lastKnownDpr = nextDpr;
  lastPointerOrigin = null;
  zoomSettlingUntil = Date.now() + 130;
  if (viewMode === 'preview' && isPreviewViewable()) {
    layoutPreviewPages({ refreshDpi: true });
    return;
  }
  if (viewMode === 'live' && state.open && state.displayMode !== 'popout' && !manuallyHidden && isSlotReallyVisible()) {
    scheduleSync('docked', 70);
  }
}

function watchDevicePixelRatio() {
  const cur = window.devicePixelRatio || 1;
  if (Math.abs(cur - lastKnownDpr) > 0.005) onZoomChanged(cur);
  try {
    const mq = window.matchMedia(`(resolution: ${cur}dppx)`);
    mq.addEventListener('change', watchDevicePixelRatio, { once: true });
  } catch {}
}
watchDevicePixelRatio();
window.addEventListener('resize', () => {
  const cur = window.devicePixelRatio || 1;
  if (Math.abs(cur - lastKnownDpr) > 0.005) onZoomChanged(cur);
});

const slotResizeObs = new ResizeObserver(() => {
  if (viewMode !== 'live' || !state.open || state.displayMode === 'popout') return;
  const r = el.slot.getBoundingClientRect();
  if (r.width < 80 || r.height < 80) {
    hideForPaneSwitch();
    return;
  }
  const cur = window.devicePixelRatio || 1;
  if (Math.abs(cur - lastKnownDpr) > 0.005) {
    onZoomChanged(cur);
    return;
  }
  if (!manuallyHidden && isSlotReallyVisible()) {
    autoHiddenByPane = false;
    const delay = (Date.now() < zoomSettlingUntil) ? 55 : 0;
    scheduleSync('docked', delay);
  }
});
slotResizeObs.observe(el.slot);

// MCP App lifecycle

function applyThemeContext(ctx) {
  if (!ctx) return;
  if (ctx.theme) {
    applyDocumentTheme(ctx.theme);
    document.documentElement.setAttribute('data-theme', ctx.theme);
  }
  if (ctx.styles?.variables) applyHostStyleVariables(ctx.styles.variables);
  if (ctx.styles?.css?.fonts) applyHostFonts(ctx.styles.css.fonts);
}

if (app) {
  app.ontoolinput = ({ arguments: args }) => {
    if (args?.file?.name) {
      isFileViewerSurface = true;
      setBanner(`Opening ${args.file.name}…`);
    } else if (args?.path) {
      setBanner(`Opening ${args.path}…`);
    }
  };

  app.ontoolresult = async (result) => {
    const sc = result?.structuredContent;
    if (!sc || typeof sc !== 'object') return;
    absorbBridge(sc);

    // 1. Host Custom File Viewer (`docpane_view_file`): open immediately in smooth DOM Preview!
    if (sc.viewerFile) {
      setBanner('');
      state = { ...state, ...sc };
      await handleFileViewerPayload(sc.viewerFile, sc.matchedPaths || []);
      return;
    }

    // 2. Agent-driven `docpane_open`: switch to live Office co-editing view!
    state = { ...state, ...sc };
    if (sc.open) {
      if (sc.id) lastKnownLiveId = sc.id;
      if (sc.source) lastFilePath = sc.source;
      manuallyHidden = false;
      autoHiddenByPane = false;
      setBanner('');
      if (sc.displayMode === 'popout') {
        if (sc.source && (!preview || preview.path?.toLowerCase() !== sc.source.toLowerCase())) {
          void openPreview(sc.source);
        } else {
          viewMode = 'preview';
          render();
        }
      } else {
        viewMode = 'live';
        render();
        requestAnimationFrame(() => scheduleSync('docked', 16));
      }
    } else {
      if (sc.error) setBanner(sc.error, 'error');
      render();
    }
  };

  app.onhostcontextchanged = (ctx) => applyThemeContext(ctx);

  app.onteardown = async () => {
    if (viewMode === 'live' && state.open && state.displayMode !== 'popout') {
      await callTool('docpane_ui_heartbeat', { visible: false }).catch(() => {});
    }
    return {};
  };
}

async function boot() {
  if (app) {
    await app.connect();
    applyThemeContext(app.getHostContext());
    const caps = app.getHostCapabilities();
    canUpdateContext = Boolean(caps?.updateModelContext);
  } else {
    canUpdateContext = false;
  }
  render();

  const urlParams = new URLSearchParams(window.location.search || '');
  const initialFile = (urlParams.get('file') || '').trim();
  const forceDock = urlParams.get('dock') === '1';

  if (!state.workspace) void refreshFiles();

  if (IS_SIDECAR && initialFile) {
    if (forceDock) {
      lastFilePath = initialFile;
      void switchToLiveEditor('docked');
    } else {
      void openPreview(initialFile);
    }
  } else if (!isFileViewerSurface) {
    // Hydrate current server status on regular aux_pane / Sidecar startup.
    void callTool('docpane_ui_heartbeat', { visible: false })
      .then(res => {
        if (!res || typeof res !== 'object') return;
        absorbBridge(res);
        state = { ...state, ...res };
        if (res.id) lastKnownLiveId = res.id;
        if (res.source) lastFilePath = res.source;
        if (isFileViewerSurface) return; // docpane_view_file arrived in the meantime
        if (res.open) {
          if (forceDock || res.displayMode === 'docked') {
            viewMode = 'live';
            render();
            requestAnimationFrame(() => scheduleSync('docked', 16));
          } else if (res.source) {
            void openPreview(res.source);
          } else {
            render();
          }
        } else {
          render();
        }
      })
      .catch(() => {});
  }

  // Heartbeat loop:
  // - In `live` mode: 200ms keep-alive & auto-hide tracking for the docked Win32 window.
  // - In `preview` / `picker` mode: lightweight 800ms status poll (always visible: false so
  //   Win32 overlay NEVER pops over DOM preview unless the user or AI agent activates live editing!).
  let idleTick = 0;
  let waitingForBridge = false;
  setInterval(() => {
    if (heartbeatInFlight || syncInFlight) return;
    if (document.hidden && viewMode !== 'live') return;

    if (viewMode !== 'live') {
      idleTick = (idleTick + 1) % 4;
      if (idleTick !== 0) return;
      heartbeatInFlight = true;
      void callTool('docpane_ui_heartbeat', { visible: false })
        .then(res => {
          if (waitingForBridge) {
            waitingForBridge = false;
            setBanner('');
            if (!state.workspace) void refreshFiles();
          }
          if (!res || typeof res !== 'object') return;
          const prevOpen = Boolean(state.open);
          const prevDirty = Boolean(state.dirty);
          const prevMode = state.displayMode;
          state = { ...state, ...res };

          if (res.open && res.id && res.id !== lastKnownLiveId) {
            lastKnownLiveId = res.id;
            if (res.source) lastFilePath = res.source;
            // If an AI agent opened a live editing session for this file (or on a regular aux_pane),
            // hand over to live docked view automatically.
            const sameAsPreview = !preview?.path || !res.source || preview.path.toLowerCase() === res.source.toLowerCase();
            if ((!isFileViewerSurface || sameAsPreview) && res.displayMode !== 'popout' && (res.agent?.active || !preview)) {
              viewMode = 'live';
              manuallyHidden = false;
              autoHiddenByPane = false;
              render();
              requestAnimationFrame(() => scheduleSync('docked', 16));
              return;
            }
          }
          // If the user closed a live popout window after saving, auto-refresh DOM preview!
          if (prevOpen && !res.open && viewMode === 'preview' && preview?.path) {
            void openPreview(preview.path, { force: true });
            return;
          }
          if (prevOpen !== Boolean(res.open) || prevDirty !== Boolean(res.dirty) || prevMode !== res.displayMode) {
            render();
          }
        })
        .catch(err => {
          if (IS_SIDECAR && err?.code === 'WAITING') waitingForBridge = true;
        })
        .finally(() => { heartbeatInFlight = false; });
      return;
    }

    // Live docked mode heartbeat (200ms)
    const slotVis = isSlotReallyVisible();
    heartbeatInFlight = true;
    const vis = state.displayMode === 'popout' ? true : (slotVis && !manuallyHidden);
    if (!vis && state.displayMode === 'docked') {
      autoHiddenByPane = true;
    }
    void callTool('docpane_ui_heartbeat', { visible: vis })
      .then(res => {
        if (waitingForBridge) {
          waitingForBridge = false;
          setBanner('');
        }
        if (!res || typeof res !== 'object') return;
        const prevOpen = Boolean(state.open);
        const prevId = state.id || '';
        const prevSource = state.source || lastFilePath;
        state = { ...state, ...res };

        if (res.error && res.error !== lastShownError) {
          lastShownError = res.error;
          setBanner(res.error, 'error');
        } else if (!res.error) {
          lastShownError = '';
        }

        // User closed Word via × in live mode -> return cleanly to updated DOM Preview!
        if (prevOpen && !res.open) {
          if (prevSource) {
            void openPreview(prevSource, { force: true });
          } else {
            viewMode = 'picker';
            render();
            void refreshFiles();
          }
          return;
        }

        render();
        const needAutoDock = Boolean(
          res.open &&
          slotVis &&
          !manuallyHidden &&
          res.displayMode !== 'popout' &&
          (res.displayMode === 'hidden' || res.stats?.visible === false || !prevOpen || (res.id && res.id !== prevId))
        );
        if (needAutoDock) {
          autoHiddenByPane = false;
          requestAnimationFrame(() => scheduleSync('docked', 0));
        }
      })
      .catch(err => {
        if (IS_SIDECAR && err?.code === 'WAITING') waitingForBridge = true;
      })
      .finally(() => { heartbeatInFlight = false; });
  }, 200);
}

boot().catch(err => {
  setBanner(`${IS_SIDECAR ? 'DocPane sidecar' : 'MCP App'} startup error: ${err?.message || err}`, 'error');
});
