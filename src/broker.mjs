import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import cp from 'node:child_process';
import { getFormat, SUPPORTED_EXTENSIONS } from './formats.mjs';
import { NativeOfficeClient, encodeUtf16Hex, probeInstalledOffice } from './native-client.mjs';
import {
  convertDocxWithOxDocx,
  hasOxDocxSpecificOptions,
  probeOxDocx,
  resolveActiveDocxEngine,
  resolveDocxEngine,
} from './oxdocx-backend.mjs';
import { PreviewManager } from './preview.mjs';

const MAX_FILE_BYTES = 100 * 1024 * 1024; // 100 MB
const HEARTBEAT_HIDE_TIMEOUT_MS = 1000;
const WINDOWS_RESERVED_NAME = /^(con|prn|aux|nul|com[1-9]|lpt[1-9])$/i;

export function sha256(buf) {
  return crypto.createHash('sha256').update(buf).digest('hex');
}

export function sanitizeSessionFilename(fileName, ext, parentDirLen = 0) {
  const cleanExt = String(ext || '').replace(/^\./, '').toLowerCase();
  const base = path.basename(String(fileName || ''));
  const rawStem = cleanExt && base.toLowerCase().endsWith('.' + cleanExt)
    ? base.slice(0, -(cleanExt.length + 1))
    : path.basename(base, path.extname(base));
  let stem = rawStem
    .replace(/[<>:"/\\|?*\x00-\x1f]/g, '_')
    .replace(/[. ]+$/g, '')
    .trim();
  if (!stem || WINDOWS_RESERVED_NAME.test(stem)) stem = 'document';

  // Keep total working path comfortably below Windows MAX_PATH (260) including \r99\ and ~$ lock files.
  const maxFullPath = 225;
  const suffixLen = cleanExt ? cleanExt.length + 1 : 0;
  const budget = parentDirLen > 0 ? Math.max(8, maxFullPath - parentDirLen - 1 - suffixLen) : 120;
  if (stem.length > budget) {
    stem = stem.slice(0, budget).replace(/[. ]+$/g, '').trim() || 'document';
  }
  return cleanExt ? `${stem}.${cleanExt}` : stem;
}

function makeError(code, message) {
  return Object.assign(new Error(message), { code });
}

export class OfficeBroker {
  constructor({ dataDir, clientFactory = null, watchdogMs = 120 } = {}) {
    this.dataDir = path.resolve(dataDir);
    this.sessionsRoot = path.join(this.dataDir, 'sessions');
    this.recentFile = path.join(this.dataDir, 'recent.json');
    fs.mkdirSync(this.sessionsRoot, { recursive: true });

    this.clientFactory = clientFactory || ((opts) => new NativeOfficeClient(opts));
    this.native = null;
    this.active = null;
    this.tail = Promise.resolve();
    this._busyCommands = 0;
    this.lastSlotToken = '';
    this.lastPointer = null;
    this.lastScreenRect = null;
    this.lastSlotSize = null;
    this.displayMode = 'docked'; // 'docked' | 'popout' | 'hidden'
    this.clientSupportsUi = true;
    this.lastHeartbeatAt = 0;
    this.agentStopped = false;
    this._handlingClose = false;
    this._handlingSave = false;
    this.agentActivity = { active: false, label: '', step: 0, updatedAt: 0 };
    this._agentIdleTimer = null;
    this.recent = this._loadRecent();
    this.knownPaths = new Map();
    for (const p of this.recent) this._rememberPath(p, 'recent', 0);
    this.bridgeInfo = null;
    this.preview = new PreviewManager({ dataDir: this.dataDir, broker: this });
    this.probe = probeInstalledOffice();
    this._pruneOldSessions();

    if (watchdogMs > 0) {
      this._watchdog = setInterval(() => this._checkWatchdog(), watchdogMs);
      this._watchdog.unref();
    }
  }

  setClientSupportsUi(supported) {
    this.clientSupportsUi = Boolean(supported);
  }

  setBridgeInfo(info) {
    if (info && Number.isInteger(info.port) && info.port > 0 && info.token) {
      this.bridgeInfo = { port: info.port, token: String(info.token) };
    } else {
      this.bridgeInfo = null;
    }
  }

  publicBridgeInfo() {
    if (!this.bridgeInfo) return null;
    return { port: this.bridgeInfo.port, token: this.bridgeInfo.token };
  }

  _rememberPath(filePath, source = 'recent', ts = Date.now()) {
    if (!filePath || typeof filePath !== 'string') return;
    const resolved = path.resolve(filePath);
    const key = path.basename(resolved).toLowerCase();
    if (!key) return;
    const list = this.knownPaths.get(key) || [];
    const filtered = list.filter(x => x.path.toLowerCase() !== resolved.toLowerCase());
    filtered.unshift({ path: resolved, source, ts });
    this.knownPaths.set(key, filtered.slice(0, 12));
  }

  registerPath(filePath, source = 'card') {
    const resolved = path.resolve(filePath);
    const fmt = getFormat(resolved);
    if (!fmt) {
      throw makeError('FORMAT', `Unsupported file format. Supported: ${SUPPORTED_EXTENSIONS.join(', ')}`);
    }
    let stat = null;
    try { stat = fs.statSync(resolved); } catch {}
    if (!stat || !stat.isFile()) {
      throw makeError('NOT_FOUND', `File not found: ${resolved}`);
    }
    this._rememberPath(resolved, source, Date.now());
    return {
      registered: true,
      path: resolved,
      name: path.basename(resolved),
      extension: fmt.extension,
      kind: fmt.kind,
      size: stat.size,
      mtime: stat.mtime.toISOString(),
    };
  }

  findByName(name, rootDir = process.cwd()) {
    const targetName = path.basename(String(name || '')).trim();
    if (!targetName) return [];
    const targetLower = targetName.toLowerCase();
    const now = Date.now();
    const seen = new Set();
    const out = [];

    const pushCandidate = (filePath, source, ts = 0) => {
      if (!filePath) return;
      const resolved = path.resolve(filePath);
      const lower = resolved.toLowerCase();
      if (seen.has(lower)) return;
      try {
        const st = fs.statSync(resolved);
        if (!st.isFile()) return;
        const fmt = getFormat(resolved);
        if (!fmt) return;
        seen.add(lower);
        out.push({
          path: resolved,
          name: path.basename(resolved),
          extension: fmt.extension,
          kind: fmt.kind,
          size: st.size,
          mtime: st.mtime.toISOString(),
          source,
          ageMs: ts > 0 ? Math.max(0, now - ts) : null,
        });
      } catch {}
    };

    const remembered = this.knownPaths.get(targetLower) || [];
    for (const item of remembered) {
      pushCandidate(item.path, item.source || 'known', item.ts || 0);
    }
    if (this.active && path.basename(this.active.source).toLowerCase() === targetLower) {
      pushCandidate(this.active.source, 'active', now);
    }
    for (const p of this.recent) {
      if (path.basename(p).toLowerCase() === targetLower) {
        pushCandidate(p, 'recent', 0);
      }
    }

    const root = path.resolve(rootDir || process.cwd());
    const skip = new Set(['node_modules', '.git', 'dist', 'bin', 'target', '__pycache__', '.venv', '.next', 'build']);
    const walk = (dir, depth) => {
      if (depth > 6 || out.length >= 20) return;
      let entries;
      try { entries = fs.readdirSync(dir, { withFileTypes: true }); }
      catch { return; }
      for (const e of entries) {
        if (out.length >= 20) break;
        if (e.name.startsWith('~$')) continue;
        const full = path.join(dir, e.name);
        if (e.isDirectory()) {
          if (!skip.has(e.name) && !e.name.startsWith('.')) walk(full, depth + 1);
        } else if (e.isFile() && e.name.toLowerCase() === targetLower) {
          pushCandidate(full, 'workspace', 0);
        }
      }
    };
    walk(root, 0);
    return out;
  }

  async resolveUploadedBlob(fileName, buffer, { candidatePaths = [], waitReadyMs = 4500 } = {}) {
    const bufHash = sha256(buffer);
    const seen = new Set();
    const candidates = [];
    for (const c of candidatePaths) {
      const p = typeof c === 'string' ? c : c?.path;
      if (p) candidates.push(p);
    }
    const targetLower = path.basename(String(fileName || '')).trim().toLowerCase();
    if (targetLower) {
      for (const item of (this.knownPaths.get(targetLower) || [])) {
        if (item?.path) candidates.push(item.path);
      }
      if (this.active && path.basename(this.active.source).toLowerCase() === targetLower) {
        candidates.push(this.active.source);
      }
      for (const p of this.recent) {
        if (path.basename(p).toLowerCase() === targetLower) candidates.push(p);
      }
    }
    for (const cand of candidates) {
      const resolved = path.resolve(cand);
      const lower = resolved.toLowerCase();
      if (seen.has(lower)) continue;
      seen.add(lower);
      try {
        const st = await fsp.stat(resolved);
        if (!st.isFile() || st.size !== buffer.length) continue;
        const diskBuf = await fsp.readFile(resolved);
        if (sha256(diskBuf) === bufHash) {
          this._rememberPath(resolved, 'matched', Date.now());
          const preview = await this.preview.preparePreview(resolved, { waitReadyMs });
          return { ...preview, matchedFromDisk: true, bridge: this.publicBridgeInfo() };
        }
      } catch {}
    }
    const preview = await this.preview.prepareUploadedBlob(fileName, buffer, { waitReadyMs });
    return { ...preview, matchedFromDisk: false, bridge: this.publicBridgeInfo() };
  }

  warmup() {
    this.preview?.warmup();
  }

  async previewFile(filePath, { waitReadyMs = 4500, force = false, live = false } = {}) {
    const resolved = path.resolve(filePath);
    this._rememberPath(resolved, 'preview', Date.now());
    this._recordRecent(resolved);
    const res = await this.preview.preparePreview(resolved, { waitReadyMs, force, live });
    return { ...res, bridge: this.publicBridgeInfo() };
  }

  _pruneOldSessions() {
    const now = Date.now();
    const closedTtlMs = 7 * 24 * 60 * 60 * 1000;
    const hostLogTtlMs = 2 * 24 * 60 * 60 * 1000;
    try {
      for (const entry of fs.readdirSync(this.sessionsRoot, { withFileTypes: true })) {
        if (!entry.isDirectory()) continue;
        const dir = path.join(this.sessionsRoot, entry.name);
        try {
          const st = fs.statSync(dir);
          const age = now - st.mtimeMs;
          if (entry.name.startsWith('host-')) {
            if (age > hostLogTtlMs) fs.rmSync(dir, { recursive: true, force: true });
            continue;
          }
          const recPath = path.join(dir, 'recovery.json');
          if (!fs.existsSync(recPath)) {
            if (age > hostLogTtlMs) fs.rmSync(dir, { recursive: true, force: true });
            continue;
          }
          const meta = JSON.parse(fs.readFileSync(recPath, 'utf8'));
          if ((meta.closed || !meta.dirty) && age > closedTtlMs) {
            fs.rmSync(dir, { recursive: true, force: true });
          }
        } catch {}
      }
    } catch {}
  }

  serial(fn) {
    this._busyCommands++;
    const next = this.tail.then(async () => {
      try {
        return await fn();
      } finally {
        this._busyCommands = Math.max(0, this._busyCommands - 1);
        if (this.displayMode === 'docked' && this.lastHeartbeatAt > 0) {
          this.lastHeartbeatAt = Date.now();
        }
      }
    });
    this.tail = next.catch(() => {});
    return next;
  }

  _loadRecent() {
    try {
      const parsed = JSON.parse(fs.readFileSync(this.recentFile, 'utf8'));
      return Array.isArray(parsed) ? parsed.filter(p => typeof p === 'string').slice(0, 15) : [];
    } catch {
      return [];
    }
  }

  _recordRecent(filePath) {
    const norm = path.resolve(filePath);
    this._rememberPath(norm, 'recent', Date.now());
    this.recent = [norm, ...this.recent.filter(p => p.toLowerCase() !== norm.toLowerCase())].slice(0, 15);
    try {
      fs.writeFileSync(this.recentFile, JSON.stringify(this.recent, null, 2));
    } catch {}
  }

  _persistSession(s) {
    const meta = {
      schema: 1,
      id: s.id,
      source: s.source,
      name: s.name,
      extension: s.extension,
      kind: s.kind,
      input: s.input,
      recovery: s.recovery,
      baseSha256: s.baseSha256,
      dirty: s.dirty,
      revision: s.revision,
      lastSaved: s.lastSaved,
      closed: Boolean(s.closed),
    };
    const file = path.join(s.dir, 'recovery.json');
    const tmp = file + '.tmp';
    fs.writeFileSync(tmp, JSON.stringify(meta, null, 2));
    fs.renameSync(tmp, file);
  }

  _findRecoveryForSource(sourcePath) {
    const targetLower = sourcePath.toLowerCase();
    for (const entry of fs.readdirSync(this.sessionsRoot, { withFileTypes: true })) {
      if (!entry.isDirectory()) continue;
      const dir = path.join(this.sessionsRoot, entry.name);
      try {
        const meta = JSON.parse(fs.readFileSync(path.join(dir, 'recovery.json'), 'utf8'));
        const nativeIdxPath = path.join(dir, 'native-recovery.json');
        if (fs.existsSync(nativeIdxPath)) {
          try {
            const ni = JSON.parse(fs.readFileSync(nativeIdxPath, 'utf8'));
            if (ni.dirty && ni.recovery && fs.existsSync(ni.recovery)) {
              meta.recovery = ni.recovery;
              meta.dirty = true;
            }
          } catch {}
        }
        if (meta.schema === 1 && meta.dirty && !meta.closed &&
            typeof meta.source === 'string' && meta.source.toLowerCase() === targetLower &&
            meta.recovery && fs.existsSync(meta.recovery)) {
          return { ...meta, dir };
        }
      } catch {}
    }
    return null;
  }

  _docxEngineStatus() {
    return resolveActiveDocxEngine({
      officeProbe: this.probe,
      hasSoffice: Boolean(this.preview?.hasSoffice?.()),
      hasNativeOfficeHost: Boolean(this.preview?.hasNativeOfficeHost?.()),
    });
  }

  _publicProbe(engineStatus = null) {
    const { _launch, ...safe } = this.probe || {};
    const status = engineStatus || this._docxEngineStatus();
    const ox = status.oxdocx;
    return {
      ...safe,
      oxdocx: {
        available: Boolean(ox.available),
        version: ox.version || null,
        binary: ox.binary || null,
        source: ox.source || null,
        ...(ox.reason ? { reason: ox.reason } : {}),
      },
      docxEngine: {
        configured: status.configured,
        active: status.active,
      },
    };
  }

  _publicState(stats = null) {
    const s = this.active;
    const uiAlive = this.lastHeartbeatAt > 0 && (Date.now() - this.lastHeartbeatAt < HEARTBEAT_HIDE_TIMEOUT_MS);
    const engineStatus = this._docxEngineStatus();
    const publicProbe = this._publicProbe(engineStatus);
    if (!s) {
      return {
        open: false,
        displayMode: this.displayMode,
        uiAlive,
        bridge: this.publicBridgeInfo(),
        docxEngine: engineStatus.active,
        oxdocx: publicProbe.oxdocx,
        probe: publicProbe,
        recent: this.recent.filter(p => fs.existsSync(p)),
      };
    }
    return {
      open: true,
      id: s.id,
      name: s.name,
      source: s.source,
      extension: s.extension,
      kind: s.kind,
      application: s.application,
      dirty: Boolean(stats?.dirty ?? s.dirty),
      lastSaved: s.lastSaved || null,
      restoredFromRecovery: Boolean(s.restoredFromRecovery),
      error: s.error || null,
      displayMode: this.displayMode,
      uiAlive,
      bridge: this.publicBridgeInfo(),
      docxEngine: engineStatus.active,
      oxdocx: publicProbe.oxdocx,
      agent: {
        active: Boolean(this.agentActivity.active),
        stopped: Boolean(this.agentStopped),
        label: this.agentActivity.label || '',
        step: this.agentActivity.step || 0,
      },
      stats: stats || s.lastStats || null,
      probe: publicProbe,
      recent: this.recent.filter(p => fs.existsSync(p)),
    };
  }

  inspectFile(filePath, { title = null, note = null } = {}) {
    const resolved = path.resolve(filePath);
    const fmt = getFormat(resolved);
    if (!fmt) {
      throw makeError('FORMAT', `Unsupported file format. Supported: ${SUPPORTED_EXTENSIONS.join(', ')}`);
    }
    let stat = null;
    try { stat = fs.statSync(resolved); } catch {}
    if (!stat || !stat.isFile()) {
      throw makeError('NOT_FOUND', `File not found: ${resolved}`);
    }
    this._rememberPath(resolved, 'card', Date.now());
    const uiAlive = this.lastHeartbeatAt > 0 && (Date.now() - this.lastHeartbeatAt < HEARTBEAT_HIDE_TIMEOUT_MS);
    const isCurrentlyOpen = Boolean(this.active && this.active.source.toLowerCase() === resolved.toLowerCase());
    return {
      path: resolved,
      name: title || path.basename(resolved),
      fileName: path.basename(resolved),
      extension: fmt.extension,
      kind: fmt.kind,
      application: fmt.application,
      size: stat.size,
      mtime: stat.mtime.toISOString(),
      note: note || '',
      isCurrentlyOpen,
      displayMode: isCurrentlyOpen ? this.displayMode : 'closed',
      uiAlive,
      probe: this._publicProbe(),
    };
  }

  openInSystem(filePath, { reveal = false } = {}) {
    const meta = this.inspectFile(filePath);
    const target = meta.path;
    if (process.platform === 'win32') {
      if (reveal) {
        const child = cp.spawn('explorer.exe', [`/select,${target}`], {
          detached: true,
          stdio: 'ignore',
          windowsHide: true,
        });
        child.unref();
      } else {
        const child = cp.spawn(
          'powershell.exe',
          ['-NoProfile', '-NonInteractive', '-WindowStyle', 'Hidden', '-Command', 'Start-Process -LiteralPath $env:DOCPANE_OPEN_TARGET'],
          {
            env: { ...process.env, DOCPANE_OPEN_TARGET: target },
            detached: true,
            stdio: 'ignore',
            windowsHide: true,
          }
        );
        child.unref();
      }
    } else if (process.platform === 'darwin') {
      const args = reveal ? ['-R', target] : [target];
      cp.spawn('open', args, { detached: true, stdio: 'ignore' }).unref();
    } else {
      const arg = reveal ? path.dirname(target) : target;
      cp.spawn('xdg-open', [arg], { detached: true, stdio: 'ignore' }).unref();
    }
    return { opened: true, reveal: Boolean(reveal), ...meta };
  }

  _newShortSessionId() {
    for (let i = 0; i < 16; i++) {
      const id = crypto.randomBytes(4).toString('hex');
      if (!fs.existsSync(path.join(this.sessionsRoot, id))) return id;
    }
    return crypto.randomUUID().slice(0, 12);
  }

  async _showNativeError(title, message) {
    if (!this.native || this.native.exited || typeof this.native.showMessage !== 'function') return;
    await this.serial(async () => {
      if (this.native && !this.native.exited) {
        await this.native.showMessage(title, message, 'error').catch(() => {});
      }
    }).catch(() => {});
  }

  _formatSaveError(err) {
    const docName = this.active?.name || 'document';
    if (err?.code === 'CONFLICT') {
      return `Не удалось сохранить «${docName}»: исходный файл на диске был изменён другим приложением.\n\nИспользуйте «Файл → Сохранить как» (F12), чтобы сохранить копию.\n\nДетали: ${err.message}`;
    }
    return `Не удалось сохранить «${docName}»:\n${err?.message || String(err)}`;
  }

  async _handleNativeSaveRequest(saveAs = false) {
    if (this._handlingSave || !this.active || !this.native || this.native.exited) return;
    this._handlingSave = true;
    try {
      let saveAsPath = null;
      let force = false;
      if (saveAs) {
        if (typeof this.native.promptSaveAs !== 'function') {
          await this._showNativeError('DocPane — Сохранить как', 'Диалог «Сохранить как» недоступен в текущем бэкенде.');
          return;
        }
        const pick = await this.serial(async () => {
          if (!this.active || !this.native || this.native.exited) return { cancelled: true, path: '' };
          return this.native.promptSaveAs(this.active.source, this.active.extension);
        });
        if (!pick || pick.cancelled || !pick.path || !this.active) return;
        let chosen = String(pick.path).trim();
        if (!path.extname(chosen)) {
          chosen += `.${this.active.extension}`;
        }
        saveAsPath = chosen;
        force = true; // User confirmed overwrite via OS GetSaveFileNameW OFN_OVERWRITEPROMPT.
      }
      await this.save({ saveAsPath, force });
    } catch (err) {
      if (this.active) {
        this.active.error = err?.message || String(err);
        this._persistSession(this.active);
      }
      await this._showNativeError('DocPane — Ошибка сохранения', this._formatSaveError(err));
    } finally {
      this._handlingSave = false;
    }
  }

  async _handleNativeCloseRequest() {
    if (this._handlingClose || !this.active || !this.native || this.native.exited) return;
    this._handlingClose = true;
    try {
      const st = await this.serial(async () => {
        if (!this.active || !this.native || this.native.exited) return null;
        return this.native.command('state').catch(() => null);
      });
      if (!this.active) return;
      const dirty = Boolean(st?.dirty ?? this.active.dirty);
      this.active.dirty = dirty;
      if (!dirty) {
        await this.close({ discard: true });
        return;
      }
      if (typeof this.native?.promptClose !== 'function') {
        return;
      }
      const res = await this.serial(async () => {
        if (!this.active || !this.native || this.native.exited) return { choice: 'cancel' };
        return this.native.promptClose(this.active.name);
      });
      if (!this.active || !res || res.choice === 'cancel') return;
      if (res.choice === 'discard') {
        await this.close({ discard: true });
        return;
      }
      if (res.choice === 'save') {
        try {
          await this.save({ saveAsPath: null });
        } catch (err) {
          if (this.active) {
            this.active.error = err?.message || String(err);
            this._persistSession(this.active);
          }
          await this._showNativeError('DocPane — Ошибка сохранения', this._formatSaveError(err));
          return; // Keep document open so unsaved edits are never lost.
        }
        await this.close({ discard: true });
      }
    } finally {
      this._handlingClose = false;
    }
  }

  async _ensureClient(kind) {
    if (this.native && !this.native.exited) {
      if (this.native.kind === kind) return this.native.ready;
      await this.native.stop();
    }
    const client = this.clientFactory({
      sessionRoot: path.join(this.sessionsRoot, `host-${crypto.randomUUID()}`),
      filesRoot: this.sessionsRoot,
      kind,
    });
    this.native = client;

    client.on('event', ev => {
      if (ev.event === 'dirty_changed' && this.active) {
        this.active.dirty = Boolean(ev.dirty);
        this._persistSession(this.active);
      } else if (ev.event === 'save_requested' && this.active) {
        // User pressed Ctrl+S / Save / F12 Save As inside Microsoft Office.
        this._handleNativeSaveRequest(Boolean(ev.saveAs)).catch(() => {});
      } else if (ev.event === 'close_requested' && this.active) {
        // User clicked × / Ctrl+W / File -> Close inside Microsoft Office.
        this._handleNativeCloseRequest().catch(() => {});
      } else if (ev.event === 'office_exited') {
        if (this.active) {
          this.active.closed = true;
          this.active.dirty = false;
          this._persistSession(this.active);
          this.active = null;
        }
        this.displayMode = 'hidden';
      } else if (ev.event === 'popout_hidden') {
        this.displayMode = 'hidden';
      } else if (ev.event === 'agent_stop_requested') {
        this.stopAgent();
      }
    });

    client.on('exit', () => {
      if (this.native !== client) return;
      if (this.active) {
        this.active.error = 'Microsoft Office process closed unexpectedly. Reopen the file to restore.';
        this._persistSession(this.active);
        this.active = null;
      }
      this.native = null;
    });

    try {
      return await client.ready;
    } catch (err) {
      client.recoverAndStop();
      await client.closed;
      throw err;
    }
  }

  _checkWatchdog() {
    if (!this.active || !this.native || this.native.exited) return;
    if (this.displayMode !== 'docked') return;
    if (!this.lastHeartbeatAt) return;
    // Never fire a spurious hide while a long command (e.g. click-ui / COM edit) is occupying the serial queue!
    if (this._busyCommands > 0) return;
    if (Date.now() - this.lastHeartbeatAt > HEARTBEAT_HIDE_TIMEOUT_MS) {
      // MCP App view closed or navigated away without sending teardown - hide native window immediately.
      this.displayMode = 'hidden';
      this.serial(async () => {
        if (this.native && !this.native.exited && this.displayMode === 'hidden') {
          await this.native.hide().catch(() => {});
        }
      }).catch(() => {});
    }
  }

  async _applyAttachment(visible = true, { preferResize = false } = {}) {
    if (!this.native || this.native.exited || !this.active) return { attached: false };
    if (this.displayMode === 'popout') {
      return this.native.popout(true);
    }
    if (!visible || this.displayMode === 'hidden') {
      return this.native.hide();
    }
    if (preferResize && this.lastSlotSize && typeof this.native.resizeDocked === 'function') {
      try {
        const res = await this.native.resizeDocked(this.lastSlotSize, true);
        if (res?.attached) return res;
      } catch {}
    }
    if (this.lastPointer && this.lastSlotSize && typeof this.native.attachPointer === 'function') {
      try {
        const res = await this.native.attachPointer(this.lastPointer, this.lastSlotSize, true);
        if (res?.attached) return res;
      } catch {}
    }
    if (this.lastScreenRect) {
      try {
        return await this.native.attachScreen(this.lastScreenRect, true, this.lastSlotSize);
      } catch {}
    }
    return { attached: false, awaitingBounds: true };
  }

  listWorkspaceFiles(dirPath) {
    const root = path.resolve(dirPath || process.cwd());
    const results = [];
    const skip = new Set(['node_modules', '.git', 'dist', 'bin', 'target', '__pycache__', '.venv']);
    const walk = (dir, depth) => {
      if (depth > 3 || results.length >= 60) return;
      let entries;
      try { entries = fs.readdirSync(dir, { withFileTypes: true }); }
      catch { return; }
      for (const e of entries) {
        if (results.length >= 60) break;
        if (e.name.startsWith('~$') || e.name.startsWith('.')) continue;
        const full = path.join(dir, e.name);
        if (e.isDirectory()) {
          if (!skip.has(e.name)) walk(full, depth + 1);
        } else if (e.isFile()) {
          const fmt = getFormat(full);
          if (fmt) {
            try {
              const st = fs.statSync(full);
              results.push({
                path: full,
                name: e.name,
                extension: fmt.extension,
                kind: fmt.kind,
                size: st.size,
                mtime: st.mtime.toISOString(),
              });
            } catch {}
          }
        }
      }
    };
    walk(root, 0);
    results.sort((a, b) => b.mtime.localeCompare(a.mtime));
    return { root, files: results, recent: this.recent.filter(p => fs.existsSync(p)) };
  }

  open(filePath, { restoreRecovery = true, displayMode = null, fromUi = false, fallbackPopout = false } = {}) {
    return this.serial(async () => {
      if (fromUi) this.lastHeartbeatAt = Date.now();
      const resolved = path.resolve(filePath);
      const fmt = getFormat(resolved);
      if (!fmt) {
        throw makeError('FORMAT', `Unsupported file format. Supported: ${SUPPORTED_EXTENSIONS.join(', ')}`);
      }
      const stat = await fsp.stat(resolved).catch(() => null);
      if (!stat || !stat.isFile()) {
        throw makeError('NOT_FOUND', `File not found: ${resolved}`);
      }
      if (stat.size === 0 || stat.size > MAX_FILE_BYTES) {
        throw makeError('SIZE', 'Document must be non-empty and up to 100 MB.');
      }
      const bytes = await fsp.readFile(resolved);
      if (fmt.ooxml && (bytes.length < 4 || bytes.readUInt32LE(0) !== 0x04034b50)) {
        throw makeError('CORRUPT', 'OOXML file appears corrupted or encrypted (missing ZIP header).');
      }

      if (this.active && this.active.source.toLowerCase() === resolved.toLowerCase()) {
        this.agentStopped = false;
        const uiAlive = fromUi || (this.lastHeartbeatAt > 0 && (Date.now() - this.lastHeartbeatAt < HEARTBEAT_HIDE_TIMEOUT_MS));
        if (displayMode === 'popout' || displayMode === 'hidden') this.displayMode = displayMode;
        else if (displayMode === 'docked' && uiAlive) this.displayMode = 'docked';
        else if (displayMode === 'docked' && fallbackPopout) this.displayMode = 'popout';
        else if (!this.clientSupportsUi) this.displayMode = 'popout';
        else if (uiAlive) this.displayMode = this.displayMode === 'hidden' ? 'docked' : this.displayMode;
        else this.displayMode = fallbackPopout ? 'popout' : 'hidden';
        if (this.displayMode !== 'hidden') {
          await this._applyAttachment(true);
        }
        const stats = await this.native.command('state').catch(() => null);
        this.active.lastStats = stats;
        return this._publicState(stats);
      }

      // If another document is currently open, snapshot & close it cleanly first.
      if (this.active) {
        await this._snapshotActive();
        await this.native.command('close', 'discard').catch(() => {});
        this.active = null;
      }

      let session;
      const recovered = restoreRecovery ? this._findRecoveryForSource(resolved) : null;
      if (recovered) {
        session = {
          ...recovered,
          application: fmt.application,
          saveFormat: fmt.saveFormat,
          restoredFromRecovery: true,
          closed: false,
          error: null,
        };
      } else {
        const id = this._newShortSessionId();
        const dir = path.join(this.sessionsRoot, id);
        await fsp.mkdir(dir, { recursive: true });
        const workingName = sanitizeSessionFilename(path.basename(resolved), fmt.extension, dir.length);
        const input = path.join(dir, workingName);
        await fsp.writeFile(input, bytes, { flag: 'wx' });
        session = {
          id,
          dir,
          source: resolved,
          name: path.basename(resolved),
          extension: fmt.extension,
          kind: fmt.kind,
          application: fmt.application,
          saveFormat: fmt.saveFormat,
          input,
          recovery: input,
          baseSha256: sha256(bytes),
          dirty: false,
          revision: 0,
          lastSaved: null,
          restoredFromRecovery: false,
          closed: false,
          error: null,
        };
      }
      this._persistSession(session);
      this._recordRecent(resolved);

      // Display mode routing across GUI MCP Apps hosts and headless CLI clients:
      // - Explicit displayMode ('popout' | 'hidden') is always respected.
      // - GUI host with active DocPane UI heartbeat -> 'docked' in the side pane.
      // - GUI host without active UI -> 'hidden'.
      // - CLI client without MCP Apps UI -> 'popout' standalone desktop window.
      const uiAlive = fromUi || (this.lastHeartbeatAt > 0 && (Date.now() - this.lastHeartbeatAt < HEARTBEAT_HIDE_TIMEOUT_MS));
      let targetMode;
      if (displayMode === 'popout' || displayMode === 'hidden') {
        targetMode = displayMode;
      } else if (!this.clientSupportsUi) {
        targetMode = 'popout';
      } else if (uiAlive) {
        targetMode = displayMode || (this.displayMode === 'popout' ? 'popout' : 'docked');
      } else if (fallbackPopout) {
        targetMode = 'popout';
      } else {
        targetMode = 'hidden';
      }

      await this._ensureClient(fmt.kind);
      let stats = await this.native.open(session.recovery, fmt.saveFormat, targetMode);
      session.lastStats = stats;
      this.active = session;
      this.agentStopped = false;
      if (session.dirty) {
        await this.native.command('save-ack', '0').catch(() => {});
      }
      this.displayMode = targetMode;
      if (this.displayMode !== 'hidden') {
        if (!(this.displayMode === 'popout' && stats?.mode === 'popout' && stats?.visible)) {
          const attachRes = await this._applyAttachment(true);
          if (attachRes && typeof attachRes === 'object' && typeof attachRes.open === 'boolean') {
            stats = attachRes;
            session.lastStats = stats;
          }
        }
      }
      return this._publicState(stats);
    });
  }

  async _nextRevisionSnapshotPath(s, displayFileName) {
    const revDir = path.join(s.dir, `r${++s.revision}`);
    await fsp.mkdir(revDir, { recursive: true });
    const safeName = sanitizeSessionFilename(displayFileName || s.name, s.extension, revDir.length);
    return path.join(revDir, safeName);
  }

  async _snapshotActive() {
    const s = this.active;
    if (!s || !this.native || this.native.exited) return;
    const state = await this.native.command('state').catch(() => ({ dirty: s.dirty }));
    s.dirty = Boolean(state.dirty || s.dirty);
    const draftPath = await this._nextRevisionSnapshotPath(s, s.name);
    await this.native.command('snapshot', encodeUtf16Hex(draftPath), s.dirty ? '1' : '0');
    s.recovery = draftPath;
    await this.native.command('save-ack', s.dirty ? '0' : '1');
    this._persistSession(s);
  }

  status() {
    return this.serial(async () => {
      if (!this.active || !this.native || this.native.exited) {
        return this._publicState(null);
      }
      const stats = await this.native.command('state').catch(() => null);
      if (stats) {
        this.active.dirty = Boolean(stats.dirty);
        this.active.lastStats = stats;
      }
      return this._publicState(stats);
    });
  }

  syncBounds({ slotToken = '', pointer = null, screenRect = null, slotSize = null, visible = true, mode = null } = {}) {
    if (visible) this.lastHeartbeatAt = Date.now();
    return this.serial(async () => {
      if (visible) this.lastHeartbeatAt = Date.now();
      if (slotToken) this.lastSlotToken = slotToken;
      let preferResize = false;
      if (slotSize && Number.isFinite(slotSize.width) && Number.isFinite(slotSize.height)) {
        this.lastSlotSize = slotSize;
      }
      if (pointer && Number.isFinite(pointer.screenX) && Number.isFinite(pointer.offsetX)) {
        this.lastPointer = pointer;
      } else if (!screenRect) {
        this.lastPointer = null;
      }
      if (screenRect && Number.isFinite(screenRect.left) && Number.isFinite(screenRect.right)) {
        this.lastScreenRect = screenRect;
      } else if (!pointer && slotSize) {
        // Splitter dragged outside iframe: resize anchored to the right/bottom edges of the IDE window!
        preferResize = true;
      }
      if (mode === 'docked' || mode === 'popout' || mode === 'hidden') {
        this.displayMode = mode;
      } else if (visible && this.displayMode === 'hidden') {
        this.displayMode = 'docked';
      } else if (!visible && this.displayMode === 'docked') {
        this.displayMode = 'hidden';
      }

      if (!this.active || !this.native || this.native.exited) {
        return { ...this._publicState(null), attached: false };
      }
      const attachResult = await this._applyAttachment(visible && this.displayMode !== 'hidden', { preferResize });
      if (visible) this.lastHeartbeatAt = Date.now();
      // NEVER call slow COM `state` (Word ComputeStatistics repagination) on every resize tick!
      // Keeping syncBounds pure-Win32 makes splitter drag ~130x faster (~3ms vs ~400ms).
      return { ...this._publicState(this.active.lastStats), attachResult };
    });
  }

  heartbeat({ slotToken = '', visible = true } = {}) {
    // Refresh heartbeat timestamp immediately BEFORE awaiting the serial queue so long COM/UIA
    // operations (e.g. click-ui) never trigger a false watchdog hide right after the click!
    if (visible) this.lastHeartbeatAt = Date.now();
    return this.serial(async () => {
      if (visible) this.lastHeartbeatAt = Date.now();
      if (slotToken) this.lastSlotToken = slotToken;
      if (!this.active || !this.native || this.native.exited) {
        return this._publicState(null);
      }
      if (!visible && this.displayMode === 'docked') {
        this.displayMode = 'hidden';
      }
      const keepVisible = visible && this.displayMode === 'docked';
      const fast = (typeof this.native.heartbeat === 'function')
        ? await this.native.heartbeat(keepVisible).catch(() => null)
        : (!keepVisible ? (await this.native.hide().catch(() => {}), null) : null);
      if (fast && typeof fast === 'object') {
        this.active.dirty = Boolean(fast.dirty);
        this.active.lastStats = { ...(this.active.lastStats || {}), ...fast };
      }
      return this._publicState(this.active.lastStats);
    });
  }

  readSelection() {
    return this.serial(async () => {
      if (!this.active || !this.native || this.native.exited) {
        throw makeError('NO_DOCUMENT', 'No Office document is currently open.');
      }
      const sel = await this.native.command('read-selection');
      return { source: this.active.source, name: this.active.name, ...sel };
    });
  }

  readContent(maxChars = 40000) {
    return this.serial(async () => {
      if (!this.active || !this.native || this.native.exited) {
        throw makeError('NO_DOCUMENT', 'No Office document is currently open.');
      }
      const content = await this.native.command('read-content', String(maxChars));
      const selection = await this.native.command('read-selection').catch(() => null);
      return { source: this.active.source, name: this.active.name, content, selection };
    });
  }

  async _beginAgentAction(label) {
    if (this.agentStopped) {
      throw makeError(
        'USER_STOPPED',
        'User clicked Stop in DocPane. Stop immediately and wait for the user. When the user later asks you to continue, call docpane_open on the current file to resume.'
      );
    }
    if (this._agentIdleTimer) {
      clearTimeout(this._agentIdleTimer);
      this._agentIdleTimer = null;
    }
    this.agentActivity = {
      active: true,
      label: String(label || 'Working…'),
      step: (this.agentActivity.step || 0) + 1,
      updatedAt: Date.now(),
    };
    if (this.native && !this.native.exited) {
      await this.native.command('agent-overlay', '1', encodeUtf16Hex(this.agentActivity.label), '-1', '-1', '0').catch(() => {});
    }
  }

  _touchAgentIdle() {
    if (this._agentIdleTimer) clearTimeout(this._agentIdleTimer);
    this._agentIdleTimer = setTimeout(() => {
      this._agentIdleTimer = null;
      if (!this.agentActivity.active) return;
      this.agentActivity = { ...this.agentActivity, active: false, label: '', updatedAt: Date.now() };
      if (this.native && !this.native.exited) {
        this.serial(async () => {
          if (this.native && !this.native.exited && !this.agentActivity.active) {
            await this.native.command('agent-overlay', '0', '', '-1', '-1', '0').catch(() => {});
          }
        }).catch(() => {});
      }
    }, 12000);
    this._agentIdleTimer.unref();
  }

  stopAgent() {
    this.agentStopped = true;
    if (this._agentIdleTimer) { clearTimeout(this._agentIdleTimer); this._agentIdleTimer = null; }
    this.agentActivity = { active: false, label: '', step: this.agentActivity.step || 0, updatedAt: Date.now() };
    if (this.native && !this.native.exited) {
      this.serial(async () => {
        if (this.native && !this.native.exited) {
          await this.native.command('agent-overlay', '0', '', '-1', '-1', '0').catch(() => {});
        }
      }).catch(() => {});
    }
    return this._publicState(this.active?.lastStats || null);
  }

  resumeAgent() {
    this.agentStopped = false;
    return this._publicState(this.active?.lastStats || null);
  }

  inspectUi({ filter = '' } = {}) {
    return this.serial(async () => {
      if (!this.active || !this.native || this.native.exited) {
        throw makeError('NO_DOCUMENT', 'No Office document is currently open.');
      }
      await this._beginAgentAction(filter ? `Inspect UI "${filter}"` : 'Inspecting Ribbon & UI');
      try {
        const res = await this.native.command('inspect-ui', encodeUtf16Hex(filter || ''));
        return { source: this.active.source, name: this.active.name, ...res };
      } finally {
        this._touchAgentIdle();
      }
    });
  }

  clickUi({ name = '', x = -1, y = -1, controlType = '' } = {}) {
    return this.serial(async () => {
      if (!this.active || !this.native || this.native.exited) {
        throw makeError('NO_DOCUMENT', 'No Office document is currently open.');
      }
      const label = name ? `Click "${name}"` : `Click (${x}, ${y})`;
      await this._beginAgentAction(label);
      try {
        const res = await this.native.command(
          'click-ui',
          encodeUtf16Hex(name || ''),
          String(Math.round(x)),
          String(Math.round(y)),
          String(controlType || '')
        );
        return { source: this.active.source, name: this.active.name, ...res };
      } finally {
        this._touchAgentIdle();
      }
    });
  }

  applyEdit(params) {
    return this.serial(async () => {
      if (!this.active || !this.native || this.native.exited) {
        throw makeError('NO_DOCUMENT', 'No Office document is currently open.');
      }
      const { action } = params;
      const actionLabels = {
        replace_selection: 'Replacing selection',
        insert_after: 'Typing text',
        type_text: 'Typing live',
        copy: 'Copying selection',
        paste: 'Pasting from clipboard',
        cut: 'Cutting selection',
        undo: 'Undoing last change',
        redo: 'Redoing change',
        accept_all_revisions: 'Accepting Track Changes',
        reject_all_revisions: 'Rejecting Track Changes',
        insert_hyperlink: 'Inserting hyperlink',
        table_edit: `Editing table (${params.tableOp || 'update'})`,
        find_replace: `Replacing "${String(params.find || '').slice(0, 24)}"`,
        format_selection: 'Formatting selection',
        add_comment: 'Adding review comment',
        set_track_changes: params.enabled === false ? 'Disabling Track Changes' : 'Enabling Track Changes',
        insert_table: 'Inserting table',
        set_cell: `Editing cell ${params.cell || ''}`,
        set_range: `Writing range at ${params.cell || ''}`,
        format_range: `Styling range ${params.range || params.cell || ''}`,
        replace_slide_text: `Editing slide ${params.slide || 1}`,
        add_textbox: `Adding textbox on slide ${params.slide || 1}`,
        add_slide: 'Adding new slide',
        set_notes: `Updating notes on slide ${params.slide || 1}`,
      };
      await this._beginAgentAction(actionLabels[action] || `Editing (${action})`);
      try {
      const encodeGrid = (grid) => {
        if (!Array.isArray(grid)) return '';
        return grid.map(row => (Array.isArray(row) ? row : [row]).map(v => String(v ?? '')).join('\x1f')).join('\x1e');
      };
      const triFlag = (v) => (v === true ? '1' : v === false ? '0' : '-1');
      const numArg = (v) => (typeof v === 'number' && Number.isFinite(v) ? String(v) : '-1');
      const csvNums = (arr) => (Array.isArray(arr) ? arr.filter(n => Number.isFinite(Number(n)) && Number(n) > 0).join(',') : '');
      let res;
      if (this.active.kind === 'word') {
        if (action === 'replace_selection') {
          res = await this.native.command('edit-word-replace-selection', encodeUtf16Hex(params.text ?? ''));
        } else if (action === 'insert_after') {
          res = await this.native.command('edit-word-insert-after', encodeUtf16Hex(params.text ?? ''));
        } else if (action === 'type_text') {
          const delay = typeof params.typingDelayMs === 'number' ? Math.round(params.typingDelayMs) : 22;
          res = await this.native.command('edit-word-type-text', encodeUtf16Hex(params.text ?? ''), String(delay));
        } else if (action === 'copy' || action === 'paste' || action === 'cut' || action === 'undo' || action === 'redo') {
          res = await this.native.command('edit-word-clipboard', action);
        } else if (action === 'accept_all_revisions' || action === 'reject_all_revisions') {
          res = await this.native.command('edit-word-revisions', action === 'accept_all_revisions' ? 'accept_all' : 'reject_all');
        } else if (action === 'insert_hyperlink') {
          if (!params.url) throw makeError('INPUT', 'insert_hyperlink requires non-empty "url".');
          res = await this.native.command(
            'edit-word-insert-hyperlink',
            encodeUtf16Hex(params.url),
            encodeUtf16Hex(params.text ?? ''),
            encodeUtf16Hex(params.find ?? '')
          );
        } else if (action === 'find_replace') {
          if (!params.find) throw makeError('INPUT', 'find_replace requires non-empty "find" text.');
          res = await this.native.command(
            'edit-word-find-replace',
            encodeUtf16Hex(params.find),
            encodeUtf16Hex(params.replace ?? ''),
            params.replaceAll ? '1' : '0'
          );
        } else if (action === 'format_selection') {
          res = await this.native.command(
            'edit-word-format-selection',
            triFlag(params.bold),
            triFlag(params.italic),
            triFlag(params.underline),
            encodeUtf16Hex(params.fontName ?? ''),
            numArg(params.fontSize),
            String(params.color ?? '').replace(/^#/, ''),
            String(params.align ?? ''),
            encodeUtf16Hex(params.style ?? ''),
            triFlag(params.keepWithNext),
            numArg(params.lineSpacing),
            numArg(params.spaceBefore),
            numArg(params.spaceAfter),
            numArg(params.firstLineIndentCm),
            String(params.listType ?? '')
          );
        } else if (action === 'add_comment') {
          if (!params.comment) throw makeError('INPUT', 'add_comment requires non-empty "comment".');
          res = await this.native.command(
            'edit-word-add-comment',
            encodeUtf16Hex(params.find ?? ''),
            encodeUtf16Hex(params.comment)
          );
        } else if (action === 'set_track_changes') {
          res = await this.native.command('edit-word-track-changes', params.enabled === false ? '0' : '1');
        } else if (action === 'insert_table') {
          const data = Array.isArray(params.data) ? params.data : [];
          const rows = Number(params.rows || data.length || 2);
          const cols = Number(params.cols || (Array.isArray(data[0]) ? data[0].length : 2) || 2);
          res = await this.native.command(
            'edit-word-insert-table',
            String(rows),
            String(cols),
            encodeUtf16Hex(encodeGrid(data)),
            csvNums(params.colWidths),
            String(params.tableAutoFit ?? ''),
            triFlag(params.headerBold),
            String(params.headerBg ?? '').replace(/^#/, '')
          );
        } else if (action === 'table_edit') {
          if (!params.tableOp) throw makeError('INPUT', 'table_edit requires "table_op" (add_row, delete_row, set_cell, set_col_widths, auto_fit, style_row).');
          const tableIdx = Number(params.tableIndex || 1);
          const vals = Array.isArray(params.rowValues) ? params.rowValues.map(v => String(v ?? '')).join('\x1f') : '';
          res = await this.native.command(
            'edit-word-table-edit',
            String(tableIdx),
            String(params.tableOp),
            String(Number.isInteger(params.row) ? params.row : -1),
            String(Number.isInteger(params.col) ? params.col : -1),
            encodeUtf16Hex(params.text ?? ''),
            encodeUtf16Hex(vals),
            csvNums(params.colWidths),
            String(params.tableAutoFit ?? ''),
            triFlag(params.bold),
            String(params.bgColor ?? '').replace(/^#/, ''),
            String(params.color ?? '').replace(/^#/, '')
          );
        } else {
          throw makeError('INPUT', `Unsupported Word edit action: ${action}`);
        }
      } else if (this.active.kind === 'excel') {
        if (action === 'set_cell') {
          if (!params.cell) throw makeError('INPUT', 'set_cell requires "cell" (e.g. "B2").');
          res = await this.native.command(
            'edit-excel-set-cell',
            encodeUtf16Hex(params.sheet ?? ''),
            encodeUtf16Hex(params.cell),
            encodeUtf16Hex(params.value ?? '')
          );
        } else if (action === 'set_range') {
          if (!params.cell) throw makeError('INPUT', 'set_range requires top-left "cell" (e.g. "A1").');
          if (!Array.isArray(params.data) || !params.data.length) throw makeError('INPUT', 'set_range requires 2D array "data".');
          res = await this.native.command(
            'edit-excel-set-range',
            encodeUtf16Hex(params.sheet ?? ''),
            encodeUtf16Hex(params.cell),
            encodeUtf16Hex(encodeGrid(params.data))
          );
        } else if (action === 'format_range') {
          const rangeRef = params.range || params.cell;
          if (!rangeRef) throw makeError('INPUT', 'format_range requires "range" (e.g. "A1:D1") or "cell".');
          res = await this.native.command(
            'edit-excel-format-range',
            encodeUtf16Hex(params.sheet ?? ''),
            encodeUtf16Hex(rangeRef),
            triFlag(params.bold),
            triFlag(params.italic),
            String(params.color ?? '').replace(/^#/, ''),
            String(params.bgColor ?? '').replace(/^#/, ''),
            encodeUtf16Hex(params.numberFormat ?? ''),
            params.autoFit ? '1' : '0'
          );
        } else {
          throw makeError('INPUT', `Unsupported Excel edit action: ${action}`);
        }
      } else if (this.active.kind === 'powerpoint') {
        if (action === 'add_slide') {
          res = await this.native.command(
            'edit-ppt-add-slide',
            encodeUtf16Hex(params.title ?? ''),
            encodeUtf16Hex(params.body ?? params.text ?? '')
          );
        } else {
          const slideIndex = Number(params.slide ?? 1);
          if (!Number.isInteger(slideIndex) || slideIndex < 1) {
            throw makeError('INPUT', 'PowerPoint edit requires positive integer "slide".');
          }
          if (action === 'replace_slide_text') {
            if (!params.find) throw makeError('INPUT', 'replace_slide_text requires non-empty "find".');
            res = await this.native.command(
              'edit-ppt-replace-text',
              String(slideIndex),
              encodeUtf16Hex(params.find),
              encodeUtf16Hex(params.replace ?? '')
            );
          } else if (action === 'add_textbox') {
            res = await this.native.command(
              'edit-ppt-add-textbox',
              String(slideIndex),
              encodeUtf16Hex(params.text ?? '')
            );
          } else if (action === 'set_notes') {
            res = await this.native.command(
              'edit-ppt-set-notes',
              String(slideIndex),
              encodeUtf16Hex(params.notes ?? params.text ?? '')
            );
          } else {
            throw makeError('INPUT', `Unsupported PowerPoint edit action: ${action}`);
          }
        }
      }
      if (action !== 'set_track_changes' && action !== 'copy') {
        this.active.dirty = true;
        this._persistSession(this.active);
      }
      return { ok: true, result: res, state: this._publicState(res?.open ? res : null) };
      } finally {
        this._touchAgentIdle();
      }
    });
  }

  navigate({ target, page, paragraph, find, sheet, cell, slide } = {}) {
    return this.serial(async () => {
      if (!this.active || !this.native || this.native.exited) {
        throw makeError('NO_DOCUMENT', 'No Office document is currently open.');
      }
      const navLabel = target === 'start' ? 'Jumping to start'
        : target === 'end' ? 'Jumping to end'
        : find ? `Finding "${String(find).slice(0, 24)}"`
        : cell ? `Jumping to ${cell}`
        : sheet ? `Switching to sheet "${sheet}"`
        : slide ? `Jumping to slide ${slide}`
        : paragraph ? `Scrolling to paragraph ${paragraph}`
        : `Scrolling to page ${page || 1}`;
      await this._beginAgentAction(navLabel);
      try {
        let t = target;
        let a1 = '';
        let a2 = '';
        if (this.active.kind === 'word') {
          if (!t) t = find ? 'find' : paragraph ? 'paragraph' : 'page';
          if (t === 'page') a1 = String(page || 1);
          else if (t === 'paragraph') a1 = String(paragraph || 1);
          else if (t === 'find') a1 = String(find || '');
          // start / end require no extra args
        } else if (this.active.kind === 'excel') {
          if (!t) t = cell ? 'cell' : 'sheet';
          if (t === 'sheet') a1 = String(sheet || '');
          else if (t === 'cell') { a1 = String(sheet || ''); a2 = String(cell || 'A1'); }
        } else {
          t = 'slide';
          a1 = String(slide || 1);
        }
        const res = await this.native.command('navigate', t, encodeUtf16Hex(a1), encodeUtf16Hex(a2));
        return { source: this.active.source, name: this.active.name, ...res };
      } finally {
        this._touchAgentIdle();
      }
    });
  }

  async runBatch({ steps = [], stopOnError = true } = {}) {
    if (!Array.isArray(steps) || steps.length === 0) {
      throw makeError('INPUT', 'docpane_batch requires a non-empty "steps" array.');
    }
    if (steps.length > 30) {
      throw makeError('INPUT', 'docpane_batch supports at most 30 steps per call.');
    }
    const results = [];
    let stopped = false;
    for (let i = 0; i < steps.length; i++) {
      if (this.agentStopped) {
        stopped = true;
        results.push({ index: i, tool: steps[i]?.tool || 'unknown', ok: false, code: 'USER_STOPPED', error: 'User clicked Stop in DocPane.' });
        break;
      }
      const step = steps[i] || {};
      const tool = String(step.tool || '');
      try {
        let out;
        if (tool === 'navigate') {
          out = await this.navigate({
            target: step.target,
            page: step.page,
            paragraph: step.paragraph,
            find: step.find,
            sheet: step.sheet,
            cell: step.cell,
            slide: step.slide,
          });
        } else if (tool === 'click_ui') {
          out = await this.clickUi({
            name: step.name || '',
            controlType: step.control_type || step.controlType || '',
            x: step.x ?? -1,
            y: step.y ?? -1,
          });
        } else if (tool === 'edit') {
          out = await this.applyEdit({
            action: step.action,
            text: step.text,
            typingDelayMs: step.typing_delay_ms ?? step.typingDelayMs,
            url: step.url,
            find: step.find,
            replace: step.replace,
            replaceAll: Boolean(step.replace_all ?? step.replaceAll),
            bold: step.bold,
            italic: step.italic,
            underline: step.underline,
            fontName: step.font_name ?? step.fontName,
            fontSize: step.font_size ?? step.fontSize,
            color: step.color,
            bgColor: step.bg_color ?? step.bgColor,
            align: step.align,
            style: step.style,
            keepWithNext: step.keep_with_next ?? step.keepWithNext,
            lineSpacing: step.line_spacing ?? step.lineSpacing,
            spaceBefore: step.space_before ?? step.spaceBefore,
            spaceAfter: step.space_after ?? step.spaceAfter,
            firstLineIndentCm: step.first_line_indent_cm ?? step.firstLineIndentCm,
            listType: step.list_type ?? step.listType,
            comment: step.comment,
            enabled: step.enabled,
            rows: step.rows,
            cols: step.cols,
            data: step.data,
            colWidths: step.col_widths ?? step.colWidths,
            tableAutoFit: step.table_auto_fit ?? step.tableAutoFit,
            headerBold: step.header_bold ?? step.headerBold,
            headerBg: step.header_bg ?? step.headerBg,
            tableIndex: step.table_index ?? step.tableIndex,
            tableOp: step.table_op ?? step.tableOp,
            row: step.row,
            col: step.col,
            rowValues: step.row_values ?? step.rowValues,
            sheet: step.sheet,
            cell: step.cell,
            range: step.range,
            value: step.value,
            numberFormat: step.number_format ?? step.numberFormat,
            autoFit: Boolean(step.auto_fit ?? step.autoFit),
            slide: step.slide,
            title: step.title,
            body: step.body,
            notes: step.notes,
          });
          out = out.result;
        } else if (tool === 'sleep_ms') {
          const totalMs = Math.max(0, Math.min(2000, Number(step.ms) || 0));
          const endAt = Date.now() + totalMs;
          while (Date.now() < endAt) {
            if (this.agentStopped) {
              throw makeError('USER_STOPPED', 'User clicked Stop in DocPane.');
            }
            await new Promise(r => setTimeout(r, Math.min(50, Math.max(1, endAt - Date.now()))));
          }
          out = { sleptMs: totalMs };
        } else {
          throw makeError('INPUT', `Unsupported batch step tool "${tool}" at index ${i}. Use "navigate", "edit", "click_ui", or "sleep_ms".`);
        }
        results.push({ index: i, tool, action: step.action || step.target || step.name || undefined, ok: true, result: out });
      } catch (err) {
        const code = err?.code || 'ERROR';
        results.push({ index: i, tool, action: step.action || step.target || step.name || undefined, ok: false, code, error: err?.message || String(err) });
        if (code === 'USER_STOPPED' || String(err?.message || '').includes('USER_STOPPED')) {
          stopped = true;
          break;
        }
        if (stopOnError) break;
      }
    }
    const completed = results.filter(r => r.ok).length;
    return {
      ok: !stopped && completed === steps.length,
      stopped,
      completed,
      total: steps.length,
      results,
      state: this._publicState(this.active?.lastStats || null),
    };
  }

  screenshot({ area = 'window', outputPath = null } = {}) {
    return this.serial(async () => {
      const s = this.active;
      if (!s || !this.native || this.native.exited) {
        throw makeError('NO_DOCUMENT', 'No Office document is currently open.');
      }
      await this._beginAgentAction('Inspecting visual layout');
      try {
        const cleanArea = area === 'document' ? 'document' : 'window';
        const tempPng = path.join(s.dir, `shot-${Date.now()}.png`);
        const res = await this.native.command('screenshot', encodeUtf16Hex(tempPng), cleanArea);
        const buf = await fsp.readFile(tempPng);
        let savedPath = null;
        if (outputPath) {
          savedPath = path.resolve(outputPath);
          await fsp.mkdir(path.dirname(savedPath), { recursive: true });
          await fsp.writeFile(savedPath, buf);
        }
        await fsp.unlink(tempPng).catch(() => {});
        return {
          captured: true,
          source: s.source,
          name: s.name,
          kind: s.kind,
          area: res.area || cleanArea,
          width: res.width || 0,
          height: res.height || 0,
          bytes: buf.length,
          mimeType: 'image/png',
          base64: buf.toString('base64'),
          savedPath,
        };
      } finally {
        this._touchAgentIdle();
      }
    });
  }

  async _atomicCommit(s, snapshotPath, targetPath, expectedSha, force = false) {
    const data = await fsp.readFile(snapshotPath);
    if (!data.length || data.length > MAX_FILE_BYTES) {
      throw makeError('SIZE', 'Invalid snapshot size.');
    }
    let before = null;
    try { before = await fsp.readFile(targetPath); }
    catch (err) { if (err.code !== 'ENOENT') throw err; }

    if (!force && expectedSha !== null && (before ? sha256(before) : null) !== expectedSha) {
      throw makeError(
        'CONFLICT',
        'Target file was modified externally since it was opened. Use saveAsPath or force=true to avoid overwriting external edits.'
      );
    }

    let backup = null;
    if (before) {
      backup = path.join(s.dir, `before-save-${s.revision}.${s.extension}`);
      await fsp.writeFile(backup, before);
    }

    const tmp = path.join(path.dirname(targetPath), `.docpane-${crypto.randomUUID()}.tmp`);
    let handle = null;
    try {
      handle = await fsp.open(tmp, 'wx');
      await handle.writeFile(data);
      await handle.sync();
      await handle.close();
      handle = null;
      // Retry rename briefly on Windows in case Defender/OneDrive briefly locks the newly written temp file.
      let renamed = false;
      for (let attempt = 0; attempt < 3; attempt++) {
        try {
          await fsp.rename(tmp, targetPath);
          renamed = true;
          break;
        } catch (err) {
          if ((err.code === 'EPERM' || err.code === 'EBUSY') && attempt < 2) {
            await new Promise(r => setTimeout(r, 100 * (attempt + 1)));
            continue;
          }
          throw err;
        }
      }
      if (!renamed) throw makeError('SAVE', 'Unable to atomically commit file');
      const readback = await fsp.readFile(targetPath);
      if (sha256(readback) !== sha256(data)) {
        throw makeError('READBACK', 'Post-save SHA-256 verification mismatch; backup preserved.');
      }
      return { sha256: sha256(data), backup };
    } finally {
      if (handle) await handle.close().catch(() => {});
      await fsp.unlink(tmp).catch(() => {});
    }
  }

  save({ saveAsPath = null, force = false } = {}) {
    return this.serial(async () => {
      const s = this.active;
      if (!s || !this.native || this.native.exited) {
        throw makeError('NO_DOCUMENT', 'No Office document is currently open.');
      }
      let target = s.source;
      let expected = s.baseSha256;
      if (saveAsPath) {
        const resolved = path.resolve(saveAsPath);
        const ext = path.extname(resolved).replace(/^\./, '').toLowerCase();
        if (ext !== s.extension) {
          throw makeError('FORMAT', `saveAsPath must keep the same extension (.${s.extension}).`);
        }
        target = resolved;
        expected = null;
      }

      const snapPath = await this._nextRevisionSnapshotPath(s, path.basename(target));
      await this.native.command('snapshot', encodeUtf16Hex(snapPath), '1');
      s.recovery = snapPath;
      s.dirty = true;
      this._persistSession(s);

      try {
        const committed = await this._atomicCommit(s, snapPath, target, expected, force);
        s.source = target;
        s.name = path.basename(target);
        s.baseSha256 = committed.sha256;
        s.dirty = false;
        s.error = null;
        s.lastSaved = new Date().toISOString();
        await this.native.command('save-ack', '1');
        this._persistSession(s);
        this._recordRecent(target);
        return { saved: true, path: target, sha256: committed.sha256, backup: committed.backup, state: this._publicState() };
      } catch (err) {
        s.error = err.message;
        await this.native.command('save-ack', '0').catch(() => {});
        this._persistSession(s);
        throw err;
      }
    });
  }

  async _exportActiveNativePdf(target) {
    const s = this.active;
    if (!s || !this.native || this.native.exited) {
      throw makeError('NO_DOCUMENT', 'No Office document is currently open.');
    }
    const tempPdf = path.join(s.dir, `export-${Date.now()}.pdf`);
    try {
      await this.native.command('export-pdf', encodeUtf16Hex(tempPdf));
      await fsp.mkdir(path.dirname(target), { recursive: true });
      await fsp.copyFile(tempPdf, target);
      const st = await fsp.stat(target);
      return { exported: true, pdfPath: target, bytes: st.size, engine: 'live-office' };
    } finally {
      await fsp.unlink(tempPdf).catch(() => {});
    }
  }

  async exportPdf(outputPathOrOptions = null, extraOptions = {}) {
    const rawOpts = (outputPathOrOptions && typeof outputPathOrOptions === 'object')
      ? { ...outputPathOrOptions }
      : { ...(extraOptions || {}), outputPath: outputPathOrOptions ?? extraOptions?.outputPath ?? extraOptions?.output_path ?? null };

    const filePath = rawOpts.filePath ?? rawOpts.path ?? null;
    const outputPath = rawOpts.outputPath ?? rawOpts.output_path ?? null;
    const engine = rawOpts.engine ?? null;
    const oxdocxOptions = {
      pdfA: rawOpts.pdfA ?? rawOpts.pdf_a,
      revisions: rawOpts.revisions,
      comments: rawOpts.comments,
      evalFields: rawOpts.evalFields ?? rawOpts.eval_fields,
      pureRust: rawOpts.pureRust ?? rawOpts.pure_rust,
      fontDir: rawOpts.fontDir,
      fontDirs: rawOpts.fontDirs,
      timeoutMs: rawOpts.timeoutMs,
    };
    const hasOxOpts = hasOxDocxSpecificOptions(oxdocxOptions);

    // Direct headless export of a specific file path (works even with no desktop editor open or installed).
    if (filePath && String(filePath).trim()) {
      const resolved = path.resolve(String(filePath));
      const fmt = getFormat(resolved);
      if (!fmt) {
        throw makeError('FORMAT', `Unsupported file format. Supported: ${SUPPORTED_EXTENSIONS.join(', ')}`);
      }
      const stat = await fsp.stat(resolved).catch(() => null);
      if (!stat || !stat.isFile()) {
        throw makeError('NOT_FOUND', `File not found: ${resolved}`);
      }
      const target = outputPath
        ? path.resolve(outputPath)
        : path.join(path.dirname(resolved), `${path.basename(resolved, path.extname(resolved))}.pdf`);

      const effectiveEngine = fmt.extension === 'docx'
        ? resolveDocxEngine(engine)
        : (engine ? resolveDocxEngine(engine) : 'auto');

      const isSameLiveDirty = Boolean(
        this.active &&
        this.native &&
        !this.native.exited &&
        this.active.dirty &&
        this.active.source.toLowerCase() === resolved.toLowerCase()
      );
      if (isSameLiveDirty && !hasOxOpts && (effectiveEngine === 'auto' || effectiveEngine === 'office')) {
        return this.serial(() => this._exportActiveNativePdf(target));
      }

      return this.preview.convertFileToPdf(resolved, target, {
        engine: effectiveEngine,
        oxdocxOptions,
      });
    }

    // Export the currently open interactive document session.
    return this.serial(async () => {
      const s = this.active;
      if (!s || !this.native || this.native.exited) {
        throw makeError(
          'NO_DOCUMENT',
          'No Office document is currently open. Pass "path" to export a document directly (e.g. via OxDocx), or open a document first.'
        );
      }
      const target = outputPath
        ? path.resolve(outputPath)
        : path.join(path.dirname(s.source), `${path.basename(s.source, path.extname(s.source))}.pdf`);

      const isDocx = s.extension === 'docx';
      const effectiveEngine = isDocx
        ? resolveDocxEngine(engine)
        : (engine ? resolveDocxEngine(engine) : 'auto');

      if (!isDocx && effectiveEngine === 'oxdocx') {
        throw makeError('UNSUPPORTED_ENGINE', `OxDocx only supports .docx files; active document is .${s.extension}.`);
      }
      if (!isDocx && hasOxOpts) {
        throw makeError('INVALID_OPTION', 'OxDocx options (pdfA, revisions, comments, evalFields) are only supported for .docx documents.');
      }
      if (hasOxOpts && (effectiveEngine === 'office' || effectiveEngine === 'libreoffice')) {
        throw makeError('INVALID_OPTION', `OxDocx options cannot be combined with engine="${effectiveEngine}".`);
      }

      if (!isDocx || effectiveEngine === 'office') {
        return this._exportActiveNativePdf(target);
      }

      if (effectiveEngine === 'libreoffice') {
        if (this.native.backend === 'libreoffice') {
          return this._exportActiveNativePdf(target);
        }
        if (s.dirty) await this._snapshotActive();
        return this.preview.convertFileToPdf(s.dirty ? s.recovery : s.source, target, { engine: 'libreoffice' });
      }

      if (effectiveEngine === 'oxdocx') {
        if (s.dirty) await this._snapshotActive();
        return convertDocxWithOxDocx(s.dirty ? s.recovery : s.source, target, oxdocxOptions);
      }

      // effectiveEngine === 'auto' for .docx
      if (s.dirty && !hasOxOpts) {
        // Preserve unsaved live co-editing changes via the open desktop editor.
        return this._exportActiveNativePdf(target);
      }

      const ox = probeOxDocx();
      if (ox.available) {
        if (s.dirty) {
          await this._snapshotActive();
          return convertDocxWithOxDocx(s.recovery, target, { ...oxdocxOptions, probe: ox });
        }
        try {
          return await convertDocxWithOxDocx(s.source, target, { ...oxdocxOptions, probe: ox });
        } catch (err) {
          if (hasOxOpts) throw err;
          return this._exportActiveNativePdf(target);
        }
      }

      if (hasOxOpts) {
        throw makeError(
          'OXDOCX_UNAVAILABLE',
          ox.reason || 'Requested OxDocx options require the oxdocx binary, which was not found.'
        );
      }
      return this._exportActiveNativePdf(target);
    });
  }

  close({ discard = false } = {}) {
    return this.serial(async () => {
      const s = this.active;
      if (!s) return { closed: true, state: this._publicState(null) };
      if (this.native && !this.native.exited) {
        const state = await this.native.command('state').catch(() => ({ dirty: s.dirty }));
        s.dirty = Boolean(state.dirty || s.dirty);
        if (s.dirty && !discard) {
          return { closed: false, needsConfirmation: true, state: this._publicState(state) };
        }
        await this.native.command('close', 'discard').catch(() => {});
        // Terminate the idle native host helper cleanly so zero editor processes or session file locks linger.
        const nativeToStop = this.native;
        this.native = null;
        await nativeToStop.stop().catch(() => {});
      }
      s.closed = true;
      s.dirty = false;
      this._persistSession(s);
      this.active = null;
      this.displayMode = 'hidden';

      // Clean temporary working copies & revision snapshots (preserving before-save backups if any).
      try {
        const entries = await fsp.readdir(s.dir, { withFileTypes: true });
        let hasBackups = false;
        for (const e of entries) {
          if (e.name.startsWith('before-save-')) { hasBackups = true; continue; }
          if (e.name === 'recovery.json') continue;
          await fsp.rm(path.join(s.dir, e.name), { recursive: true, force: true }).catch(() => {});
        }
        if (!hasBackups) {
          await fsp.rm(s.dir, { recursive: true, force: true }).catch(() => {});
        }
      } catch {}

      return { closed: true, state: this._publicState(null) };
    });
  }

  async dispose() {
    if (this._watchdog) clearInterval(this._watchdog);
    await this.preview?.dispose().catch(() => {});
    if ((this._handlingClose || this._handlingSave) && this.native && !this.native.exited) {
      // Do not deadlock process shutdown waiting for an open native modal dialog.
      this.native.recoverAndStop();
      await this.native.closed.catch(() => {});
      this.active = null;
      this.native = null;
      return;
    }
    await this.serial(async () => {
      if (this.active && this.native && !this.native.exited) {
        await this._snapshotActive().catch(() => {});
        await this.native.command('close', 'discard').catch(() => {});
        this.active = null;
      }
      if (this.native && !this.native.exited) {
        await this.native.stop().catch(() => {});
      }
    });
  }
}
