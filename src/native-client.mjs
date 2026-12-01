import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import cp from 'node:child_process';
import readline from 'node:readline';
import { EventEmitter } from 'node:events';
import { fileURLToPath } from 'node:url';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(__dirname, '..');

export function encodeUtf16Hex(value) {
  return Buffer.from(String(value ?? ''), 'utf16le').toString('hex');
}

const BOOTSTRAPS = {
  word: 'bootstrap.docx',
  excel: 'bootstrap.xlsx',
  powerpoint: 'bootstrap.pptx',
};

export function defaultHostBinary() {
  return process.env.DOCPANE_HOST_BIN || path.join(repoRoot, 'bin', 'office-host.exe');
}

export function defaultLibreOfficeScript() {
  return path.join(repoRoot, 'native', 'libreoffice-host.py');
}

export function defaultMacOfficeScript() {
  return path.join(repoRoot, 'native', 'macos-office-host.mjs');
}

export function defaultFixturesDir() {
  return path.join(repoRoot, 'native', 'fixtures');
}

function findLibreOfficePython() {
  const override = (process.env.DOCPANE_UNO_PYTHON || '').trim();
  if (override && fs.existsSync(override)) return override;

  if (process.platform === 'win32') {
    const candidates = [
      'C:\\Program Files\\LibreOffice\\program\\python.exe',
      'C:\\Program Files (x86)\\LibreOffice\\program\\python.exe',
    ];
    for (const c of candidates) {
      if (fs.existsSync(c)) return c;
    }
    return '';
  }
  if (process.platform === 'darwin') {
    const candidates = [
      '/Applications/LibreOffice.app/Contents/Resources/python',
      path.join(os.homedir(), 'Applications/LibreOffice.app/Contents/Resources/python'),
    ];
    for (const c of candidates) {
      if (fs.existsSync(c)) return c;
    }
  }
  // Linux (and macOS fallback): system python3 with python3-uno installed.
  for (const bin of ['/usr/bin/python3', 'python3']) {
    try {
      const check = cp.spawnSync(bin, ['-c', 'import uno'], { encoding: 'utf8', timeout: 3000, windowsHide: true });
      if (check.status === 0) return bin;
    } catch {}
  }
  return '';
}

function runProbe(command, args, timeoutMs = 8000) {
  try {
    const out = cp.execFileSync(command, args, { encoding: 'utf8', windowsHide: true, timeout: timeoutMs }).trim();
    const last = out.split(/\r?\n/).pop() || '{}';
    return JSON.parse(last);
  } catch {
    return null;
  }
}

export function probeInstalledOffice(hostBin = defaultHostBinary()) {
  const preferred = (process.env.DOCPANE_BACKEND || 'auto').trim().toLowerCase();
  const backends = {};

  // 1. Windows Microsoft Office COM native host
  if (process.platform === 'win32' && fs.existsSync(hostBin)) {
    const p = runProbe(hostBin, ['--probe']);
    if (p && (p.word || p.excel || p.powerpoint)) {
      backends.msoffice = {
        supported: true,
        backend: 'msoffice',
        word: p.word || '',
        excel: p.excel || '',
        powerpoint: p.powerpoint || '',
        command: hostBin,
        args: [],
      };
    }
  }

  // 2. macOS Microsoft Office JXA host
  if (process.platform === 'darwin' && fs.existsSync(defaultMacOfficeScript())) {
    const p = runProbe(process.execPath, [defaultMacOfficeScript(), '--probe']);
    if (p && (p.word || p.excel || p.powerpoint)) {
      backends['macos-office'] = {
        supported: true,
        backend: 'macos-office',
        word: p.word || '',
        excel: p.excel || '',
        powerpoint: p.powerpoint || '',
        command: process.execPath,
        args: [defaultMacOfficeScript()],
      };
    }
  }

  // 3. Cross-platform LibreOffice UNO host (Linux primary; Windows & macOS fallback)
  const loPy = findLibreOfficePython();
  const loScript = defaultLibreOfficeScript();
  if (loPy && fs.existsSync(loScript)) {
    const p = runProbe(loPy, [loScript, '--probe']);
    if (p && p.uno && p.soffice) {
      backends.libreoffice = {
        supported: true,
        backend: 'libreoffice',
        word: p.word || p.soffice,
        excel: p.excel || p.soffice,
        powerpoint: p.powerpoint || p.soffice,
        command: loPy,
        args: [loScript],
      };
    }
  }

  // Pick active backend by preference & OS priority
  const order = preferred !== 'auto'
    ? [preferred]
    : process.platform === 'win32'
      ? ['msoffice', 'libreoffice']
      : process.platform === 'darwin'
        ? ['macos-office', 'libreoffice']
        : ['libreoffice'];

  let chosen = null;
  for (const key of order) {
    if (backends[key]?.supported) {
      chosen = backends[key];
      break;
    }
  }

  if (chosen) {
    return {
      supported: true,
      platform: process.platform,
      backend: chosen.backend,
      word: chosen.word,
      excel: chosen.excel,
      powerpoint: chosen.powerpoint,
      availableBackends: Object.keys(backends),
      _launch: { command: chosen.command, args: chosen.args },
    };
  }

  const hint = process.platform === 'win32'
    ? 'Install Microsoft Office (or LibreOffice) on Windows and run "npm run build:native".'
    : process.platform === 'darwin'
      ? 'Install Microsoft Office for Mac or LibreOffice (/Applications/LibreOffice.app).'
      : 'Install LibreOffice + python3-uno (e.g. sudo apt install libreoffice python3-uno).';

  return {
    supported: false,
    platform: process.platform,
    backend: 'none',
    reason: `No supported local desktop editor found. ${hint}`,
    word: '',
    excel: '',
    powerpoint: '',
    availableBackends: [],
  };
}

export class NativeOfficeClient extends EventEmitter {
  constructor({
    sessionRoot,
    filesRoot,
    kind = 'word',
    hostBin = defaultHostBinary(),
    fixturesDir = defaultFixturesDir(),
    hostExe = process.env.DOCPANE_HOST_EXE,
    backend = process.env.DOCPANE_BACKEND || 'auto',
  }) {
    super();
    if (!Object.hasOwn(BOOTSTRAPS, kind)) {
      throw new Error(`Unknown editor kind: ${kind}`);
    }

    const prevBackend = process.env.DOCPANE_BACKEND;
    let probe;
    try {
      if (backend && backend !== prevBackend) process.env.DOCPANE_BACKEND = backend;
      probe = probeInstalledOffice(hostBin);
    } finally {
      if (prevBackend === undefined) delete process.env.DOCPANE_BACKEND;
      else process.env.DOCPANE_BACKEND = prevBackend;
    }

    if (!probe.supported || !probe._launch) {
      throw new Error(probe.reason || 'No supported local desktop editor backend found');
    }

    this.backend = probe.backend;
    this.sessionRoot = path.resolve(sessionRoot);
    this.filesRoot = path.resolve(filesRoot);
    this.kind = kind;
    this.pending = new Map();
    this.nextId = 0;
    this.exited = false;
    this.stopping = false;

    fs.mkdirSync(this.sessionRoot, { recursive: true });
    const bootstrapName = BOOTSTRAPS[kind];
    const bootstrapTarget = path.join(this.sessionRoot, bootstrapName);
    if (!fs.existsSync(bootstrapTarget) && fs.existsSync(path.join(fixturesDir, bootstrapName))) {
      fs.copyFileSync(path.join(fixturesDir, bootstrapName), bootstrapTarget);
    }

    this.ready = new Promise((resolve, reject) => {
      this._resolveReady = resolve;
      this._rejectReady = reject;
    });
    this._readyTimer = setTimeout(() => {
      this._rejectReady(new Error(`Timed out waiting for desktop editor host startup (${this.backend}, 35s)`));
      this.recoverAndStop();
    }, 35000);

    const env = {
      ...process.env,
      DOCPANE_EDITOR_KIND: kind,
      DOCPANE_SESSION_ROOT: this.sessionRoot,
      DOCPANE_FILES_ROOT: this.filesRoot,
    };
    if (hostExe) env.DOCPANE_HOST_EXE = hostExe;

    this.child = cp.spawn(probe._launch.command, probe._launch.args, {
      cwd: this.sessionRoot,
      shell: false,
      windowsHide: true,
      stdio: ['pipe', 'pipe', 'pipe'],
      env,
    });

    this.child.stdin.on('error', err => this.emit('protocolError', err));
    this.stderr = '';
    this.child.stderr.on('data', chunk => {
      this.stderr = (this.stderr + chunk.toString('utf8')).slice(-4000);
    });

    const rl = readline.createInterface({ input: this.child.stdout, crlfDelay: Infinity });
    rl.on('line', line => {
      if (!line.trim()) return;
      try {
        const msg = JSON.parse(line);
        if (msg.event) {
          if (msg.event === 'ready') {
            clearTimeout(this._readyTimer);
            this._resolveReady(msg);
          } else if (msg.event === 'fatal') {
            clearTimeout(this._readyTimer);
            this._rejectReady(new Error(msg.error || `Native editor host fatal error (${this.backend})`));
          }
          this.emit('event', msg);
        } else {
          const req = this.pending.get(msg.id);
          if (!req) return;
          this.pending.delete(msg.id);
          if (req.timer) clearTimeout(req.timer);
          if (msg.ok) req.resolve(msg.result);
          else req.reject(new Error(msg.error || 'Native editor command failed'));
        }
      } catch (err) {
        this.emit('protocolError', err);
      }
    });

    this.closed = new Promise(resolve => {
      const finish = (code, signal, err) => {
        if (this.exited) return;
        this.exited = true;
        clearTimeout(this._readyTimer);
        const failure = err || new Error(`Native editor host exited (backend=${this.backend}, code=${code}, signal=${signal})`);
        this._rejectReady(failure);
        for (const item of this.pending.values()) {
          if (item.timer) clearTimeout(item.timer);
          item.reject(failure);
        }
        this.pending.clear();
        this.emit('exit', { code, signal });
        resolve({ code, signal });
      };
      this.child.once('exit', (code, signal) => finish(code, signal, null));
      this.child.once('error', err => finish(null, null, err));
    });
  }

  command(op, ...args) {
    if (this.exited) return Promise.reject(new Error('Native editor host is closed'));
    for (const v of [op, ...args]) {
      if (/[\t\r\n]/.test(String(v))) {
        return Promise.reject(new Error(`Invalid control character in command "${op}"`));
      }
    }
    const id = ++this.nextId;
    const isInteractiveDialog = op === 'prompt-close' || op === 'prompt-save-as' || op === 'show-message';
    const timeoutMs = isInteractiveDialog
      ? 0
      : (op === 'open' || op === 'export-pdf' || op === 'snapshot' || op === 'screenshot')
        ? 45000
        : 20000;
    return new Promise((resolve, reject) => {
      const timer = timeoutMs > 0
        ? setTimeout(() => {
            this.pending.delete(id);
            reject(new Error(`Native editor command timed out: ${op}`));
            this.recoverAndStop();
          }, timeoutMs)
        : null;
      this.pending.set(id, { resolve, reject, timer });
      this.child.stdin.write([id, op, ...args].join('\t') + '\n');
    });
  }

  recoverAndStop() {
    if (this.exited || this.stopping) return;
    this.stopping = true;
    try { this.child.stdin.end(); } catch {}
    const timer = setTimeout(() => {
      if (!this.exited) {
        try { this.child.kill(); } catch {}
      }
    }, 10000);
    timer.unref();
    this.closed.then(() => clearTimeout(timer));
  }

  attachPointer(pointer, slotSize, visible = true) {
    const dpr = Number(pointer.dpr || slotSize.dpr || 0);
    const args = [
      Math.round(pointer.screenX),
      Math.round(pointer.screenY),
      Math.round(pointer.offsetX),
      Math.round(pointer.offsetY),
      Math.round(slotSize.width),
      Math.round(slotSize.height),
      Math.round(slotSize.topInIframe || 0),
      Math.round(slotSize.bottomInIframe || 0),
      visible ? '1' : '0',
    ];
    if (Number.isFinite(dpr) && dpr > 0) args.push(dpr.toFixed(4));
    return this.command('attach-pointer', ...args);
  }

  attachScreen(rect, visible = true, slotSize = null) {
    const args = [
      Math.round(rect.left),
      Math.round(rect.top),
      Math.round(rect.right),
      Math.round(rect.bottom),
      visible ? '1' : '0',
    ];
    if (slotSize && Number.isFinite(slotSize.topInIframe) && Number.isFinite(slotSize.bottomInIframe)) {
      args.push(Math.round(slotSize.topInIframe), Math.round(slotSize.bottomInIframe));
    }
    return this.command('attach-screen', ...args);
  }

  resizeDocked(slotSize, visible = true) {
    const dpr = Number(slotSize.dpr || 0);
    const args = [
      Math.round(slotSize.width),
      Math.round(slotSize.height),
      Math.round(slotSize.topInIframe || 0),
      Math.round(slotSize.bottomInIframe || 0),
      visible ? '1' : '0',
    ];
    if (Number.isFinite(dpr) && dpr > 0) args.push(dpr.toFixed(4));
    return this.command('resize-docked', ...args);
  }

  heartbeat(visible = true) {
    return this.command('heartbeat', visible ? '1' : '0');
  }

  popout(visible = true) {
    return this.command('popout', visible ? '1' : '0');
  }

  hide() {
    return this.command('hide');
  }

  open(filePath, saveFormat, initialMode = '') {
    const args = [encodeUtf16Hex(filePath), String(saveFormat)];
    if (initialMode === 'popout') args.push('popout');
    return this.command('open', ...args);
  }

  promptClose(docName) {
    return this.command('prompt-close', encodeUtf16Hex(docName || ''));
  }

  promptSaveAs(defaultPath, ext) {
    return this.command('prompt-save-as', encodeUtf16Hex(defaultPath || ''), encodeUtf16Hex(ext || ''));
  }

  showMessage(title, body, icon = 'error') {
    return this.command('show-message', encodeUtf16Hex(title || ''), encodeUtf16Hex(body || ''), String(icon || 'error'));
  }

  async stop() {
    if (this.exited) return this.closed;
    try {
      await this.command('quit');
    } catch {
      this.recoverAndStop();
    }
    return this.closed;
  }
}
