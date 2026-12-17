import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import cp from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { getFormat, SUPPORTED_EXTENSIONS } from './formats.mjs';
import { encodeUtf16Hex } from './native-client.mjs';
import { convertDocxWithOxDocx, hasOxDocxSpecificOptions, probeOxDocx, resolveDocxEngine } from './oxdocx-backend.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(__dirname, '..');
const PDF_RENDERER_SCRIPT = path.join(__dirname, 'pdf-renderer.py');

const MAX_PREVIEW_FILE_BYTES = 100 * 1024 * 1024;
const PREVIEW_TTL_MS = 7 * 24 * 60 * 60 * 1000;
const WORKER_IDLE_MS = 5 * 60 * 1000;
const EXPORT_DAEMON_IDLE_MS = 3 * 60 * 1000;
const PARTIAL_MIN_FILE_BYTES = 50 * 1024;
const ALLOWED_DPIS = [96, 120, 150, 200, 240];

function sha256(input) {
  return crypto.createHash('sha256').update(input).digest('hex');
}

function makeError(code, message, statusCode = 400) {
  return Object.assign(new Error(message), { code, statusCode });
}

function snapDpi(raw) {
  const n = Number(raw);
  if (!Number.isFinite(n) || n <= 0) return 150;
  let best = ALLOWED_DPIS[0];
  let bestDiff = Math.abs(n - best);
  for (const cand of ALLOWED_DPIS) {
    const diff = Math.abs(n - cand);
    if (diff < bestDiff) {
      best = cand;
      bestDiff = diff;
    }
  }
  return best;
}

function findExecutableOnPath(names) {
  const pathEnv = process.env.PATH || '';
  const dirs = pathEnv.split(path.delimiter).filter(Boolean);
  const exts = process.platform === 'win32' ? ['', '.exe', '.cmd', '.bat'] : [''];
  for (const name of names) {
    if (path.isAbsolute(name) && fs.existsSync(name)) return name;
    for (const dir of dirs) {
      for (const ext of exts) {
        const full = path.join(dir, name.endsWith(ext) ? name : name + ext);
        try {
          if (fs.existsSync(full) && fs.statSync(full).isFile()) return full;
        } catch {}
      }
    }
  }
  return null;
}

function findSofficeBinary() {
  const candidates = [];
  if (process.env.DOCPANE_SOFFICE_BIN) candidates.push(process.env.DOCPANE_SOFFICE_BIN);
  if (process.env.DOCPANE_SOFFICE) candidates.push(process.env.DOCPANE_SOFFICE);
  if (process.platform === 'win32') {
    candidates.push(
      'C:\\Program Files\\LibreOffice\\program\\soffice.exe',
      'C:\\Program Files (x86)\\LibreOffice\\program\\soffice.exe',
      'soffice.exe',
      'soffice'
    );
  } else if (process.platform === 'darwin') {
    candidates.push('/Applications/LibreOffice.app/Contents/MacOS/soffice', 'soffice', 'libreoffice');
  } else {
    candidates.push('soffice', 'libreoffice');
  }
  return findExecutableOnPath(candidates);
}

function findNativeOfficeHostExe() {
  if (process.platform !== 'win32') return null;
  const custom = process.env.DOCPANE_NATIVE_HOST;
  if (custom && fs.existsSync(custom)) return custom;
  const binPath = path.join(repoRoot, 'bin', 'office-host.exe');
  return fs.existsSync(binPath) ? binPath : null;
}

function pythonCandidates() {
  return process.platform === 'win32'
    ? [
        { cmd: 'python', prefixArgs: [] },
        { cmd: 'py', prefixArgs: ['-3'] },
        { cmd: 'python3', prefixArgs: [] },
      ]
    : [
        { cmd: 'python3', prefixArgs: [] },
        { cmd: 'python', prefixArgs: [] },
      ];
}

// Persistent warm Windows Office COM PDF-export daemon (zero cold start across previews).
class OfficeExportDaemon {
  constructor(kind) {
    this.kind = kind;
    this.proc = null;
    this.readyPromise = null;
    this.buf = '';
    this.nextId = 1;
    this.pending = new Map();
    this.idleTimer = null;
    this.disposed = false;
  }

  _touchIdle() {
    if (this.idleTimer) clearTimeout(this.idleTimer);
    this.idleTimer = setTimeout(() => {
      this.stop().catch(() => {});
    }, EXPORT_DAEMON_IDLE_MS);
    this.idleTimer.unref();
  }

  _start() {
    if (this.disposed) return Promise.reject(new Error('Export daemon disposed'));
    if (this.proc && !this.proc.killed && this.readyPromise) {
      return this.readyPromise;
    }
    const exe = findNativeOfficeHostExe();
    if (!exe) return Promise.reject(new Error('office-host.exe not found'));

    this.buf = '';
    this.readyPromise = new Promise((resolve, reject) => {
      const proc = cp.spawn(exe, ['--export-daemon'], {
        env: { ...process.env, DOCPANE_EXPORT_KIND: this.kind },
        stdio: ['pipe', 'pipe', 'pipe'],
        windowsHide: true,
      });
      this.proc = proc;
      let settled = false;
      const startTimer = setTimeout(() => {
        if (!settled) {
          settled = true;
          try { proc.kill(); } catch {}
          reject(new Error(`Office export daemon (${this.kind}) startup timed out`));
        }
      }, 25000);
      startTimer.unref();

      let stderrTail = '';
      proc.stderr.on('data', chunk => {
        stderrTail = (stderrTail + chunk.toString('utf8')).slice(-600);
      });

      proc.stdout.on('data', chunk => {
        this.buf += chunk.toString('utf8');
        let nl;
        while ((nl = this.buf.indexOf('\n')) >= 0) {
          const line = this.buf.slice(0, nl).trim();
          this.buf = this.buf.slice(nl + 1);
          if (!line) continue;
          let msg;
          try { msg = JSON.parse(line); } catch { continue; }
          if (!settled && typeof msg.ready === 'boolean') {
            clearTimeout(startTimer);
            settled = true;
            if (msg.ready) {
              this._touchIdle();
              resolve(true);
            } else {
              reject(new Error(msg.error || `Export daemon (${this.kind}) failed to initialize`));
            }
            continue;
          }
          const reqId = String(msg.id || '');
          if (reqId && this.pending.has(reqId)) {
            const p = this.pending.get(reqId);
            if (msg.partial) {
              if (typeof p.onPartial === 'function') {
                Promise.resolve(p.onPartial(msg.pdf, msg.ms)).catch(() => {});
              }
              continue;
            }
            this.pending.delete(reqId);
            clearTimeout(p.timer);
            if (msg.ok) p.resolve(msg);
            else p.reject(Object.assign(new Error(msg.error || 'Export daemon error'), { fatal: Boolean(msg.fatal) }));
          }
        }
      });

      proc.on('error', err => {
        clearTimeout(startTimer);
        if (!settled) { settled = true; reject(err); }
        this._rejectAll(err);
      });

      proc.on('exit', code => {
        clearTimeout(startTimer);
        const err = Object.assign(
          new Error(`Office export daemon (${this.kind}) exited (code ${code})${stderrTail ? `: ${stderrTail.trim()}` : ''}`),
          { fatal: true }
        );
        if (!settled) { settled = true; reject(err); }
        this._rejectAll(err);
        if (this.proc === proc) {
          this.proc = null;
          this.readyPromise = null;
        }
      });
    });
    return this.readyPromise;
  }

  _rejectAll(err) {
    for (const [, p] of this.pending) {
      clearTimeout(p.timer);
      p.reject(err);
    }
    this.pending.clear();
  }

  warmup() {
    if (this.disposed) return Promise.resolve(false);
    return this._start().then(() => true).catch(() => false);
  }

  async exportPdf(inputPath, outputPath, { partialPath = null, partialTo = 0, onPartial = null, timeoutMs = 60000 } = {}) {
    await this._start();
    this._touchIdle();
    const id = String(this.nextId++);
    const line = (partialPath && partialTo > 0)
      ? `export ${id} ${encodeUtf16Hex(inputPath)} ${encodeUtf16Hex(outputPath)} ${encodeUtf16Hex(partialPath)} ${partialTo}\n`
      : `export ${id} ${encodeUtf16Hex(inputPath)} ${encodeUtf16Hex(outputPath)}\n`;

    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(id);
        // Kill hung COM server so the next request gets a fresh instance.
        this.stop().catch(() => {});
        reject(new Error(`Office export daemon (${this.kind}) timed out (${Math.round(timeoutMs / 1000)}s)`));
      }, timeoutMs);
      timer.unref();
      this.pending.set(id, { resolve, reject, timer, onPartial });
      try {
        this.proc.stdin.write(line);
      } catch (err) {
        clearTimeout(timer);
        this.pending.delete(id);
        reject(Object.assign(err, { fatal: true }));
      }
    });
  }

  async stop() {
    if (this.idleTimer) {
      clearTimeout(this.idleTimer);
      this.idleTimer = null;
    }
    const proc = this.proc;
    this.proc = null;
    this.readyPromise = null;
    if (!proc || proc.killed) return;
    try {
      proc.stdin.write('quit 0\n');
      proc.stdin.end();
    } catch {}
    await new Promise(resolve => {
      const t = setTimeout(() => {
        try { proc.kill(); } catch {}
        resolve();
      }, 2500);
      t.unref();
      proc.once('exit', () => { clearTimeout(t); resolve(); });
    });
  }

  async dispose() {
    this.disposed = true;
    await this.stop();
  }
}

class PythonPdfWorker {
  constructor() {
    this.pythonSpec = null;
    this.unavailable = false;
    this.proc = null;
    this.engine = null;
    this.readyPromise = null;
    this.buf = '';
    this.nextId = 1;
    this.pending = new Map();
    this.idleTimer = null;
    this.disposed = false;
  }

  _touchIdle() {
    if (this.idleTimer) clearTimeout(this.idleTimer);
    this.idleTimer = setTimeout(() => {
      this.stop().catch(() => {});
    }, WORKER_IDLE_MS);
    this.idleTimer.unref();
  }

  _spawnWithSpec(spec) {
    return new Promise((resolve, reject) => {
      const proc = cp.spawn(
        spec.cmd,
        [...spec.prefixArgs, '-u', PDF_RENDERER_SCRIPT],
        {
          stdio: ['pipe', 'pipe', 'pipe'],
          windowsHide: true,
          env: { ...process.env, PYTHONIOENCODING: 'utf-8', PYTHONUTF8: '1' },
        }
      );
      let buf = '';
      let settled = false;
      let stderrTail = '';
      const startTimer = setTimeout(() => {
        if (!settled) {
          settled = true;
          try { proc.kill(); } catch {}
          reject(new Error('PDF renderer worker timed out during startup'));
        }
      }, 10000);
      startTimer.unref();

      proc.stderr.on('data', chunk => {
        stderrTail = (stderrTail + chunk.toString('utf8')).slice(-800);
      });

      const onData = chunk => {
        buf += chunk.toString('utf8');
        let nl;
        while ((nl = buf.indexOf('\n')) >= 0) {
          const line = buf.slice(0, nl).trim();
          buf = buf.slice(nl + 1);
          if (!line) continue;
          let msg;
          try { msg = JSON.parse(line); } catch { continue; }
          if (!settled && typeof msg.ready === 'boolean') {
            clearTimeout(startTimer);
            settled = true;
            if (msg.ready) {
              proc.stdout.removeListener('data', onData);
              resolve({ proc, engine: msg.engine || 'pymupdf', remainingBuf: buf });
            } else {
              try { proc.kill(); } catch {}
              reject(new Error(msg.error || 'PDF renderer worker failed to initialize'));
            }
            return;
          }
        }
      };
      proc.stdout.on('data', onData);

      proc.once('error', err => {
        clearTimeout(startTimer);
        if (!settled) { settled = true; reject(err); }
      });

      proc.once('exit', code => {
        clearTimeout(startTimer);
        if (!settled) {
          settled = true;
          reject(new Error(`PDF worker exited (${code})${stderrTail ? `: ${stderrTail.trim()}` : ''}`));
        }
      });
    });
  }

  _start() {
    if (this.disposed || this.unavailable) {
      return Promise.reject(new Error('Python PDF engine unavailable'));
    }
    if (this.proc && !this.proc.killed && this.readyPromise) {
      return this.readyPromise;
    }
    if (!fs.existsSync(PDF_RENDERER_SCRIPT)) {
      this.unavailable = true;
      return Promise.reject(new Error('pdf-renderer.py missing'));
    }

    this.readyPromise = (async () => {
      const specs = this.pythonSpec ? [this.pythonSpec] : pythonCandidates();
      let lastErr = null;
      for (const spec of specs) {
        try {
          const { proc, engine, remainingBuf } = await this._spawnWithSpec(spec);
          this.pythonSpec = spec;
          this.proc = proc;
          this.engine = engine;
          this.buf = remainingBuf || '';
          this._attachLiveListeners(proc);
          this._touchIdle();
          return engine;
        } catch (err) {
          lastErr = err;
        }
      }
      if (!this.pythonSpec) this.unavailable = true;
      this.readyPromise = null;
      throw lastErr || new Error('No Python PDF engine available');
    })();
    return this.readyPromise;
  }

  _attachLiveListeners(proc) {
    proc.stdout.on('data', chunk => {
      this.buf += chunk.toString('utf8');
      let nl;
      while ((nl = this.buf.indexOf('\n')) >= 0) {
        const line = this.buf.slice(0, nl).trim();
        this.buf = this.buf.slice(nl + 1);
        if (!line) continue;
        let msg;
        try { msg = JSON.parse(line); } catch { continue; }
        if (msg.id && this.pending.has(msg.id)) {
          const p = this.pending.get(msg.id);
          this.pending.delete(msg.id);
          clearTimeout(p.timer);
          if (msg.ok) p.resolve(msg);
          else p.reject(new Error(msg.error || 'PDF renderer error'));
        }
      }
    });
    proc.on('exit', code => {
      const err = new Error(`PDF renderer worker exited (code ${code})`);
      this._rejectAll(err);
      if (this.proc === proc) {
        this.proc = null;
        this.readyPromise = null;
      }
    });
  }

  _rejectAll(err) {
    for (const [, p] of this.pending) {
      clearTimeout(p.timer);
      p.reject(err);
    }
    this.pending.clear();
  }

  warmup() {
    if (this.disposed || this.unavailable) return Promise.resolve(false);
    return this._start().then(() => true).catch(() => false);
  }

  async request(payload, timeoutMs = 20000) {
    await this._start();
    this._touchIdle();
    const id = this.nextId++;
    return new Promise((resolve, reject) => {
      const timer = setTimeout(() => {
        this.pending.delete(id);
        reject(new Error(`PDF renderer command "${payload.cmd}" timed out`));
      }, timeoutMs);
      timer.unref();
      this.pending.set(id, { resolve, reject, timer });
      try {
        this.proc.stdin.write(JSON.stringify({ id, ...payload }) + '\n');
      } catch (err) {
        clearTimeout(timer);
        this.pending.delete(id);
        reject(err);
      }
    });
  }

  async stop() {
    if (this.idleTimer) {
      clearTimeout(this.idleTimer);
      this.idleTimer = null;
    }
    const proc = this.proc;
    this.proc = null;
    this.readyPromise = null;
    if (!proc || proc.killed) return;
    try {
      proc.stdin.write(JSON.stringify({ id: 0, cmd: 'quit' }) + '\n');
      proc.stdin.end();
    } catch {}
    await new Promise(resolve => {
      const t = setTimeout(() => {
        try { proc.kill(); } catch {}
        resolve();
      }, 1500);
      t.unref();
      proc.once('exit', () => { clearTimeout(t); resolve(); });
    });
  }

  async dispose() {
    this.disposed = true;
    await this.stop();
  }
}

export class PreviewManager {
  constructor({ dataDir, broker = null } = {}) {
    this.dataDir = path.resolve(dataDir);
    this.previewsRoot = path.join(this.dataDir, 'previews');
    this.broker = broker;
    fs.mkdirSync(this.previewsRoot, { recursive: true });

    this.jobs = new Map(); // previewId -> job
    this.inFlightPages = new Map(); // `${previewId}:${page}:${dpi}` -> Promise<string>
    this._exportTail = Promise.resolve();

    this._pyWorker = new PythonPdfWorker();
    this._daemons = new Map(); // 'word' | 'excel' -> OfficeExportDaemon
    this._warmupTimers = [];
    this._popplerBin = undefined;
    this._pdfinfoBin = undefined;

    this._pruneOldPreviews();
  }

  _getExportDaemon(kind) {
    if (process.platform !== 'win32' || (kind !== 'word' && kind !== 'excel')) return null;
    if (!findNativeOfficeHostExe()) return null;
    let d = this._daemons.get(kind);
    if (!d) {
      d = new OfficeExportDaemon(kind);
      this._daemons.set(kind, d);
    }
    return d;
  }

  hasSoffice() {
    return Boolean(findSofficeBinary());
  }

  hasNativeOfficeHost() {
    return Boolean(findNativeOfficeHostExe());
  }

  // Background non-blocking warmup of Python PDF rasterizer + Word COM export daemon so
  // clicking any .docx renders page 1 in ~0.8s instead of waiting for cold Office/Python startup.
  warmup() {
    if (process.env.DOCPANE_NO_WARMUP === '1') return;
    const tPy = setTimeout(() => {
      this._pyWorker.warmup().catch(() => {});
    }, 250);
    tPy.unref();
    this._warmupTimers.push(tPy);

    const docxEngine = resolveDocxEngine();
    const oxdocxHandlesDocx = docxEngine === 'oxdocx' || (docxEngine === 'auto' && probeOxDocx().available);
    if (!oxdocxHandlesDocx && process.platform === 'win32' && findNativeOfficeHostExe() && this.broker?.probe?.word) {
      const tWord = setTimeout(() => {
        const d = this._getExportDaemon('word');
        if (d) d.warmup().catch(() => {});
      }, 1000);
      tWord.unref();
      this._warmupTimers.push(tWord);
    }
  }

  _pruneOldPreviews() {
    const now = Date.now();
    try {
      for (const entry of fs.readdirSync(this.previewsRoot, { withFileTypes: true })) {
        if (!entry.isDirectory()) continue;
        const dir = path.join(this.previewsRoot, entry.name);
        try {
          const st = fs.statSync(dir);
          if (now - st.mtimeMs > PREVIEW_TTL_MS) {
            fs.rmSync(dir, { recursive: true, force: true });
          }
        } catch {}
      }
    } catch {}
  }

  async _tryPythonRequest(payload, timeoutMs = 20000) {
    if (this._pyWorker.unavailable || this._pyWorker.disposed) return null;
    try {
      return await this._pyWorker.request(payload, timeoutMs);
    } catch {
      return null;
    }
  }

  _getPoppler() {
    if (this._popplerBin === undefined) {
      this._popplerBin = findExecutableOnPath(['pdftoppm', 'pdftocairo']) || null;
      this._pdfinfoBin = findExecutableOnPath(['pdfinfo']) || null;
    }
    return { renderBin: this._popplerBin, infoBin: this._pdfinfoBin };
  }

  _serialExport(fn) {
    const next = this._exportTail.then(fn, fn);
    this._exportTail = next.catch(() => {});
    return next;
  }

  _publicJob(job) {
    if (!job) return null;
    return {
      previewId: job.previewId,
      path: job.path || null,
      name: job.name,
      extension: job.extension,
      kind: job.kind,
      size: job.size || 0,
      mtime: job.mtime || null,
      isBlob: Boolean(job.isBlob),
      status: job.status, // 'rendering' | 'partial' | 'ready' | 'error'
      stage: job.stage || job.status,
      pageCount: job.pageCount || 0,
      pages: job.pages || [],
      hasTextLayer: Boolean(job.hasTextLayer),
      engine: job.engine || null,
      converter: job.converter || null,
      error: job.error || null,
      pdfAvailable: Boolean(job.pdfPath && fs.existsSync(job.pdfPath)),
      updatedAt: job.updatedAt || Date.now(),
    };
  }

  getJob(previewId) {
    const id = String(previewId || '');
    if (!/^[a-z0-9_-]{8,48}$/i.test(id)) return null;
    let job = this.jobs.get(id);
    if (job) return job;
    const dir = path.join(this.previewsRoot, id);
    const metaPath = path.join(dir, 'meta.json');
    const pdfPath = path.join(dir, 'document.pdf');
    if (fs.existsSync(metaPath) && fs.existsSync(pdfPath)) {
      try {
        const meta = JSON.parse(fs.readFileSync(metaPath, 'utf8'));
        job = {
          ...meta,
          dir,
          pdfPath,
          activePdfPath: pdfPath,
          status: 'ready',
          stage: 'ready',
          error: null,
          promise: Promise.resolve(),
          firstReadyPromise: Promise.resolve(),
          updatedAt: Date.now(),
        };
        this.jobs.set(id, job);
        return job;
      } catch {}
    }
    return null;
  }

  getStatus(previewId) {
    const job = this.getJob(previewId);
    if (!job) throw makeError('NOT_FOUND', `Preview session not found: ${previewId}`, 404);
    return this._publicJob(job);
  }

  async _convertViaOfficeHostOnce(kind, inputCopyPath, outputPdfPath) {
    const exe = findNativeOfficeHostExe();
    if (!exe) return false;
    return new Promise((resolve, reject) => {
      const child = cp.spawn(exe, ['--export-pdf'], {
        env: {
          ...process.env,
          DOCPANE_EXPORT_KIND: kind,
          DOCPANE_EXPORT_INPUT: inputCopyPath,
          DOCPANE_EXPORT_OUTPUT: outputPdfPath,
        },
        stdio: ['ignore', 'pipe', 'pipe'],
        windowsHide: true,
      });
      let stdout = '';
      let stderr = '';
      child.stdout.on('data', d => { stdout += d.toString('utf8'); });
      child.stderr.on('data', d => { stderr += d.toString('utf8'); });
      const timer = setTimeout(() => {
        try { child.kill(); } catch {}
        reject(new Error('Headless Office PDF export timed out (60s)'));
      }, 60000);
      timer.unref();
      child.on('error', err => {
        clearTimeout(timer);
        reject(err);
      });
      child.on('exit', code => {
        clearTimeout(timer);
        let parsed = null;
        const lines = stdout.trim().split(/\r?\n/).filter(Boolean);
        for (let i = lines.length - 1; i >= 0; i--) {
          try { parsed = JSON.parse(lines[i]); break; } catch {}
        }
        if (code === 0 && parsed?.ok && fs.existsSync(outputPdfPath) && fs.statSync(outputPdfPath).size > 0) {
          resolve(true);
        } else {
          const msg = parsed?.error || stderr.trim() || stdout.trim() || `office-host --export-pdf exited with code ${code}`;
          reject(new Error(msg));
        }
      });
    });
  }

  async _convertViaSoffice(inputCopyPath, outputPdfPath) {
    const soffice = findSofficeBinary();
    if (!soffice) return false;
    const outDir = path.dirname(outputPdfPath);
    const stem = path.basename(inputCopyPath, path.extname(inputCopyPath));
    const expected = path.join(outDir, `${stem}.pdf`);
    await fsp.unlink(expected).catch(() => {});

    await new Promise((resolve, reject) => {
      const child = cp.spawn(
        soffice,
        ['--headless', '--nologo', '--nodefault', '--norestore', '--convert-to', 'pdf', '--outdir', outDir, inputCopyPath],
        { stdio: ['ignore', 'pipe', 'pipe'], windowsHide: true }
      );
      let stderr = '';
      child.stderr.on('data', d => { stderr += d.toString('utf8'); });
      const timer = setTimeout(() => {
        try { child.kill(); } catch {}
        reject(new Error('LibreOffice headless PDF conversion timed out'));
      }, 60000);
      timer.unref();
      child.on('error', err => { clearTimeout(timer); reject(err); });
      child.on('exit', code => {
        clearTimeout(timer);
        if (code === 0 && fs.existsSync(expected) && fs.statSync(expected).size > 0) resolve();
        else reject(new Error(stderr.trim() || `LibreOffice exited with code ${code}`));
      });
    });

    if (path.resolve(expected) !== path.resolve(outputPdfPath)) {
      await fsp.rename(expected, outputPdfPath);
    }
    return true;
  }

  async _convertSourceToPdf(
    kind,
    sourceCopyPath,
    pdfPath,
    { extension = null, engine = null, liveBroker = false, partialPath = null, partialTo = 0, onPartial = null, oxdocxOptions = null, skipOxDocx = false } = {}
  ) {
    const ext = String(extension || path.extname(sourceCopyPath).replace(/^\./, '')).toLowerCase();
    const isDocx = ext === 'docx';
    const effectiveEngine = isDocx ? resolveDocxEngine(engine) : (engine ? resolveDocxEngine(engine) : 'auto');

    if (!isDocx && effectiveEngine === 'oxdocx') {
      throw makeError(
        'UNSUPPORTED_ENGINE',
        `OxDocx only supports .docx files; cannot convert .${ext || kind} with engine="oxdocx".`,
        400
      );
    }

    const tmpPdf = `${pdfPath}.${process.pid}.${Date.now()}.tmp.pdf`;
    try {
      if (
        liveBroker &&
        this.broker?.active &&
        this.broker?.native &&
        !this.broker.native.exited &&
        effectiveEngine !== 'oxdocx' &&
        effectiveEngine !== 'libreoffice'
      ) {
        const res = typeof this.broker._exportActiveNativePdf === 'function'
          ? await this.broker.serial(() => this.broker._exportActiveNativePdf(tmpPdf))
          : await this.broker.exportPdf(tmpPdf);
        if (res?.exported && fs.existsSync(tmpPdf) && fs.statSync(tmpPdf).size > 0) {
          await fsp.rename(tmpPdf, pdfPath);
          return 'live-office';
        }
      }

      if (isDocx && effectiveEngine === 'oxdocx') {
        await convertDocxWithOxDocx(sourceCopyPath, pdfPath, oxdocxOptions || {});
        return 'oxdocx';
      }

      let primaryErr = null;
      if (isDocx && effectiveEngine === 'auto' && !liveBroker && !skipOxDocx) {
        const ox = probeOxDocx();
        if (ox.available) {
          try {
            await convertDocxWithOxDocx(sourceCopyPath, pdfPath, { ...(oxdocxOptions || {}), probe: ox });
            return 'oxdocx';
          } catch (err) {
            primaryErr = err;
            if (hasOxDocxSpecificOptions(oxdocxOptions)) {
              throw err;
            }
          }
        }
      }

      if (effectiveEngine !== 'libreoffice') {
        const daemon = this._getExportDaemon(kind);
        if (daemon) {
          for (let attempt = 0; attempt < 2; attempt++) {
            try {
              await daemon.exportPdf(sourceCopyPath, pdfPath, { partialPath, partialTo, onPartial });
              if (fs.existsSync(pdfPath) && fs.statSync(pdfPath).size > 0) {
                return 'ms-office-daemon';
              }
            } catch (err) {
              primaryErr = err;
              if (err?.fatal && attempt === 0) {
                await daemon.stop().catch(() => {});
                continue;
              }
              break;
            }
          }
        }

        if (process.platform === 'win32' && findNativeOfficeHostExe()) {
          try {
            const ok = await this._convertViaOfficeHostOnce(kind, sourceCopyPath, tmpPdf);
            if (ok) {
              await fsp.rename(tmpPdf, pdfPath);
              return 'ms-office-com';
            }
          } catch (err) {
            primaryErr = err;
          }
        }
      }

      if (effectiveEngine !== 'office' && findSofficeBinary()) {
        const ok = await this._convertViaSoffice(sourceCopyPath, tmpPdf);
        if (ok) {
          await fsp.rename(tmpPdf, pdfPath);
          return 'libreoffice';
        }
      }

      if (primaryErr) throw primaryErr;
      const hint = effectiveEngine === 'office'
        ? 'Microsoft Office native converter is not available.'
        : effectiveEngine === 'libreoffice'
          ? 'LibreOffice (soffice) binary was not found.'
          : 'No local Office PDF converter found (OxDocx for .docx, Microsoft Office, or LibreOffice is required).';
      throw makeError('NO_CONVERTER', hint, 503);
    } finally {
      await fsp.unlink(tmpPdf).catch(() => {});
    }
  }

  async convertFileToPdf(filePath, outputPath, { engine = null, oxdocxOptions = null } = {}) {
    const resolved = path.resolve(filePath);
    const fmt = getFormat(resolved);
    if (!fmt) {
      throw makeError('FORMAT', `Unsupported file format. Supported: ${SUPPORTED_EXTENSIONS.join(', ')}`);
    }
    const stat = await fsp.stat(resolved).catch(() => null);
    if (!stat || !stat.isFile()) {
      throw makeError('NOT_FOUND', `File not found: ${resolved}`, 404);
    }
    if (stat.size === 0 || stat.size > MAX_PREVIEW_FILE_BYTES) {
      throw makeError('SIZE', 'Document must be non-empty and up to 100 MB.');
    }

    const target = path.resolve(outputPath);
    const isDocx = fmt.extension === 'docx';
    const effectiveEngine = isDocx ? resolveDocxEngine(engine) : (engine ? resolveDocxEngine(engine) : 'auto');
    const hasOxOpts = hasOxDocxSpecificOptions(oxdocxOptions);

    if (!isDocx && effectiveEngine === 'oxdocx') {
      throw makeError(
        'UNSUPPORTED_ENGINE',
        `OxDocx only supports .docx files; cannot export .${fmt.extension} with engine="oxdocx".`,
        400
      );
    }
    if (!isDocx && hasOxOpts) {
      throw makeError(
        'INVALID_OPTION',
        `OxDocx options (pdfA, revisions, comments, evalFields) are only supported for .docx files.`,
        400
      );
    }
    if (hasOxOpts && (effectiveEngine === 'office' || effectiveEngine === 'libreoffice')) {
      throw makeError(
        'INVALID_OPTION',
        `OxDocx options (pdfA, revisions, comments, evalFields) cannot be combined with engine="${effectiveEngine}".`,
        400
      );
    }

    // Fast path: stateless OxDocx conversion runs immediately without waiting on Office COM queue.
    if (isDocx && effectiveEngine === 'oxdocx') {
      return convertDocxWithOxDocx(resolved, target, oxdocxOptions || {});
    }
    if (isDocx && effectiveEngine === 'auto') {
      const ox = probeOxDocx();
      if (ox.available) {
        try {
          return await convertDocxWithOxDocx(resolved, target, { ...(oxdocxOptions || {}), probe: ox });
        } catch (err) {
          if (hasOxOpts) throw err;
          // Graceful fallback to Office / LibreOffice below.
          return this._serialExport(async () => {
            await fsp.mkdir(path.dirname(target), { recursive: true });
            const converter = await this._convertSourceToPdf(fmt.kind, resolved, target, {
              extension: fmt.extension,
              engine: 'auto',
              liveBroker: false,
              oxdocxOptions: null,
              skipOxDocx: true,
            }).catch(() => {
              throw err;
            });
            const st = await fsp.stat(target);
            return { exported: true, pdfPath: target, bytes: st.size, engine: converter };
          });
        }
      } else if (hasOxOpts) {
        throw makeError(
          'OXDOCX_UNAVAILABLE',
          ox.reason || 'Requested OxDocx options require the oxdocx binary, which was not found.',
          503
        );
      }
    }

    return this._serialExport(async () => {
      await fsp.mkdir(path.dirname(target), { recursive: true });
      const converter = await this._convertSourceToPdf(fmt.kind, resolved, target, {
        extension: fmt.extension,
        engine: effectiveEngine,
        liveBroker: false,
      });
      const st = await fsp.stat(target);
      return { exported: true, pdfPath: target, bytes: st.size, engine: converter };
    });
  }

  async _inspectPdf(pdfPath) {
    const pyRes = await this._tryPythonRequest({ cmd: 'info', pdf: pdfPath }, 20000);
    if (pyRes) {
      return {
        pageCount: pyRes.pageCount || 0,
        pages: Array.isArray(pyRes.pages) ? pyRes.pages : [],
        hasTextLayer: Boolean(pyRes.hasTextLayer),
        engine: pyRes.engine || 'pymupdf',
      };
    }

    const { infoBin } = this._getPoppler();
    if (infoBin) {
      const out = cp.execFileSync(infoBin, [pdfPath], { encoding: 'utf8', timeout: 10000, windowsHide: true });
      const mPages = /Pages:\s+(\d+)/i.exec(out);
      const pageCount = mPages ? Number(mPages[1]) : 1;
      const mSize = /Page size:\s+([\d.]+)\s*x\s*([\d.]+)\s*pts/i.exec(out);
      const wPt = mSize ? Number(mSize[1]) : 595.28;
      const hPt = mSize ? Number(mSize[2]) : 841.89;
      const pages = Array.from({ length: pageCount }, (_, i) => ({
        page: i + 1,
        widthPt: wPt,
        heightPt: hPt,
      }));
      return { pageCount, pages, hasTextLayer: false, engine: 'poppler' };
    }

    if (process.platform === 'win32') {
      const psScript = [
        'Add-Type -AssemblyName System.Runtime.WindowsRuntime',
        '$asTask = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq "AsTask" -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq "IAsyncOperation`1" })[0]',
        'function Await($op, $t) { $m = $asTask.MakeGenericMethod($t); $task = $m.Invoke($null, @($op)); $task.Wait(); return $task.Result }',
        '[void][Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime]',
        '[void][Windows.Data.Pdf.PdfDocument,Windows.Data.Pdf,ContentType=WindowsRuntime]',
        '$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync($env:DOCPANE_PDF_PATH)) ([Windows.Storage.StorageFile])',
        '$pdf = Await ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])',
        '$pages = @()',
        'for ($i = 0; $i -lt $pdf.PageCount; $i++) { $p = $pdf.GetPage($i); $s = $p.Size; $pages += @{ page = $i + 1; widthPt = [math]::Round($s.Width * 0.75, 2); heightPt = [math]::Round($s.Height * 0.75, 2) }; $p.Dispose() }',
        '@{ pageCount = [int]$pdf.PageCount; pages = $pages } | ConvertTo-Json -Compress',
      ].join('; ');
      const out = cp.execFileSync(
        'powershell.exe',
        ['-NoProfile', '-NonInteractive', '-Command', psScript],
        {
          env: { ...process.env, DOCPANE_PDF_PATH: pdfPath },
          encoding: 'utf8',
          timeout: 20000,
          windowsHide: true,
        }
      );
      const parsed = JSON.parse(out.trim());
      const pages = Array.isArray(parsed.pages) ? parsed.pages : (parsed.pages ? [parsed.pages] : []);
      return { pageCount: parsed.pageCount || pages.length, pages, hasTextLayer: false, engine: 'winrt-pdf' };
    }

    throw makeError('NO_PDF_ENGINE', 'No PDF rasterizer found (install PyMuPDF, pypdfium2, or poppler pdftoppm).', 503);
  }

  async _renderPageToPng(pdfPath, pageNum, dpi, outPath) {
    const pyRes = await this._tryPythonRequest({ cmd: 'render', pdf: pdfPath, page: pageNum, dpi, outPath }, 25000);
    if (pyRes) {
      return outPath;
    }

    const { renderBin } = this._getPoppler();
    if (renderBin) {
      await fsp.mkdir(path.dirname(outPath), { recursive: true });
      const prefix = `${outPath}.poppler`;
      cp.execFileSync(
        renderBin,
        ['-png', '-r', String(dpi), '-f', String(pageNum), '-l', String(pageNum), '-singlefile', pdfPath, prefix],
        { timeout: 25000, windowsHide: true }
      );
      await fsp.rename(`${prefix}.png`, outPath);
      return outPath;
    }

    if (process.platform === 'win32') {
      await fsp.mkdir(path.dirname(outPath), { recursive: true });
      const tmpOut = `${outPath}.${process.pid}.tmp.png`;
      const psScript = [
        'Add-Type -AssemblyName System.Runtime.WindowsRuntime',
        '$asTaskOp = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq "AsTask" -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq "IAsyncOperation`1" })[0]',
        '$asTaskAct = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object { $_.Name -eq "AsTask" -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq "IAsyncAction" })[0]',
        'function AwaitOp($op, $t) { $m = $asTaskOp.MakeGenericMethod($t); $task = $m.Invoke($null, @($op)); $task.Wait(); return $task.Result }',
        'function AwaitAct($act) { $task = $asTaskAct.Invoke($null, @($act)); $task.Wait() }',
        '[void][Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime]',
        '[void][Windows.Data.Pdf.PdfDocument,Windows.Data.Pdf,ContentType=WindowsRuntime]',
        '[void][Windows.Data.Pdf.PdfPageRenderOptions,Windows.Data.Pdf,ContentType=WindowsRuntime]',
        '[void][Windows.Storage.Streams.InMemoryRandomAccessStream,Windows.Storage.Streams,ContentType=WindowsRuntime]',
        '$file = AwaitOp ([Windows.Storage.StorageFile]::GetFileFromPathAsync($env:DOCPANE_PDF_PATH)) ([Windows.Storage.StorageFile])',
        '$pdf = AwaitOp ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($file)) ([Windows.Data.Pdf.PdfDocument])',
        '$page = $pdf.GetPage([uint32]([int]$env:DOCPANE_PDF_PAGE - 1))',
        '$opts = [Windows.Data.Pdf.PdfPageRenderOptions]::new()',
        '$scale = [double]$env:DOCPANE_PDF_DPI / 96.0',
        '$opts.DestinationWidth = [uint32][math]::Max(100, [math]::Round($page.Size.Width * $scale))',
        '$opts.DestinationHeight = [uint32][math]::Max(100, [math]::Round($page.Size.Height * $scale))',
        '$stream = [Windows.Storage.Streams.InMemoryRandomAccessStream]::new()',
        'AwaitAct ($page.RenderToStreamAsync($stream, $opts))',
        '$stream.Seek(0)',
        '$netStream = [System.IO.WindowsRuntimeStreamExtensions]::AsStreamForRead($stream)',
        '$fs = [System.IO.File]::Open($env:DOCPANE_OUT_PNG, [System.IO.FileMode]::Create)',
        '$netStream.CopyTo($fs)',
        '$fs.Dispose(); $netStream.Dispose(); $stream.Dispose(); $page.Dispose()',
      ].join('; ');
      cp.execFileSync(
        'powershell.exe',
        ['-NoProfile', '-NonInteractive', '-Command', psScript],
        {
          env: {
            ...process.env,
            DOCPANE_PDF_PATH: pdfPath,
            DOCPANE_PDF_PAGE: String(pageNum),
            DOCPANE_PDF_DPI: String(dpi),
            DOCPANE_OUT_PNG: tmpOut,
          },
          timeout: 25000,
          windowsHide: true,
        }
      );
      await fsp.rename(tmpOut, outPath);
      return outPath;
    }

    throw makeError('NO_PDF_ENGINE', 'No PDF rasterizer found.', 503);
  }

  async _prewarmFirstPage(job, pdfPath) {
    if (!job || !pdfPath || !fs.existsSync(pdfPath) || job.pageCount < 1) return;
    const pagesDir = path.join(job.dir, 'pages');
    const outPng = path.join(pagesDir, 'p1_150.png');
    if (!fs.existsSync(outPng)) {
      await this._renderPageToPng(pdfPath, 1, 150, outPng).catch(() => {});
    }
    if (job.hasTextLayer) {
      const textPath = path.join(pagesDir, 't1.json');
      if (!fs.existsSync(textPath)) {
        const res = await this._tryPythonRequest({ cmd: 'text', pdf: pdfPath, page: 1 }, 10000);
        if (res) {
          await fsp.mkdir(pagesDir, { recursive: true }).catch(() => {});
          await fsp.writeFile(textPath, JSON.stringify({ page: 1, lines: Array.isArray(res.lines) ? res.lines : [] })).catch(() => {});
        }
      }
    }
  }

  async preparePreview(filePath, { waitReadyMs = 4500, force = false, live = false } = {}) {
    const resolved = path.resolve(filePath);
    const fmt = getFormat(resolved);
    if (!fmt) {
      throw makeError('FORMAT', `Unsupported file format. Supported: ${SUPPORTED_EXTENSIONS.join(', ')}`);
    }
    const stat = await fsp.stat(resolved).catch(() => null);
    if (!stat || !stat.isFile()) {
      throw makeError('NOT_FOUND', `File not found: ${resolved}`, 404);
    }
    if (stat.size === 0 || stat.size > MAX_PREVIEW_FILE_BYTES) {
      throw makeError('SIZE', 'Document must be non-empty and up to 100 MB.');
    }

    const isLiveDirty = Boolean(
      live &&
      this.broker?.active &&
      this.broker.active.source.toLowerCase() === resolved.toLowerCase() &&
      this.broker.active.dirty
    );
    const effectiveEngine = fmt.extension === 'docx' ? resolveDocxEngine() : 'auto';
    const engineSuffix = effectiveEngine === 'auto' ? '' : `|eng:${effectiveEngine}`;
    const cacheSeed = isLiveDirty
      ? `live|${resolved.toLowerCase()}|${this.broker.active.revision}|${Date.now()}`
      : `${resolved.toLowerCase()}|${stat.size}|${Math.round(stat.mtimeMs)}${engineSuffix}`;
    const previewId = sha256(cacheSeed).slice(0, 16);

    return this._startOrReuseJob({
      previewId,
      sourcePath: resolved,
      name: path.basename(resolved),
      extension: fmt.extension,
      kind: fmt.kind,
      size: stat.size,
      mtime: stat.mtime.toISOString(),
      isBlob: false,
      liveBroker: isLiveDirty,
      waitReadyMs,
      force,
    });
  }

  async prepareUploadedBlob(fileName, buffer, { waitReadyMs = 4500 } = {}) {
    if (!Buffer.isBuffer(buffer) || buffer.length === 0) {
      throw makeError('EMPTY', 'Uploaded document buffer is empty.');
    }
    if (buffer.length > MAX_PREVIEW_FILE_BYTES) {
      throw makeError('SIZE', 'Uploaded document exceeds size limit.');
    }
    const cleanName = path.basename(String(fileName || 'document.docx'));
    const fmt = getFormat(cleanName);
    if (!fmt) {
      throw makeError('FORMAT', `Unsupported file format. Supported: ${SUPPORTED_EXTENSIONS.join(', ')}`);
    }
    const hash = sha256(buffer);
    const previewId = `blob-${hash.slice(0, 16)}`;
    const dir = path.join(this.previewsRoot, previewId);
    await fsp.mkdir(dir, { recursive: true });
    const blobFile = path.join(dir, `uploaded.${fmt.extension}`);
    if (!fs.existsSync(blobFile)) {
      await fsp.writeFile(blobFile, buffer);
    }

    return this._startOrReuseJob({
      previewId,
      sourcePath: blobFile,
      publicPath: null,
      name: cleanName,
      extension: fmt.extension,
      kind: fmt.kind,
      size: buffer.length,
      mtime: new Date().toISOString(),
      isBlob: true,
      liveBroker: false,
      waitReadyMs,
      force: false,
    });
  }

  async _startOrReuseJob({
    previewId,
    sourcePath,
    publicPath = sourcePath,
    name,
    extension,
    kind,
    size,
    mtime,
    isBlob,
    liveBroker,
    waitReadyMs,
    force,
  }) {
    const dir = path.join(this.previewsRoot, previewId);
    const pdfPath = path.join(dir, 'document.pdf');
    const partialPath = path.join(dir, 'partial.pdf');
    const metaPath = path.join(dir, 'meta.json');

    if (!force) {
      const existing = this.jobs.get(previewId);
      if (existing && (existing.status === 'ready' || existing.status === 'partial' || existing.status === 'rendering')) {
        if (existing.status === 'rendering' && waitReadyMs > 0) {
          await Promise.race([
            existing.firstReadyPromise.catch(() => {}),
            new Promise(r => setTimeout(r, waitReadyMs)),
          ]);
        }
        return this._publicJob(existing);
      }

      if (fs.existsSync(metaPath) && fs.existsSync(pdfPath)) {
        try {
          const meta = JSON.parse(fs.readFileSync(metaPath, 'utf8'));
          if (meta.pageCount > 0) {
            const hydrated = {
              ...meta,
              path: publicPath,
              dir,
              pdfPath,
              activePdfPath: pdfPath,
              status: 'ready',
              stage: 'ready',
              error: null,
              promise: Promise.resolve(),
              firstReadyPromise: Promise.resolve(),
              updatedAt: Date.now(),
            };
            this.jobs.set(previewId, hydrated);
            return this._publicJob(hydrated);
          }
        } catch {}
      }
    }

    await fsp.mkdir(dir, { recursive: true });
    let resolveFirstReady;
    const firstReadyPromise = new Promise(resolve => { resolveFirstReady = resolve; });

    const job = {
      previewId,
      path: publicPath,
      sourceFile: sourcePath,
      name,
      extension,
      kind,
      size,
      mtime,
      isBlob: Boolean(isBlob),
      dir,
      pdfPath,
      activePdfPath: null,
      status: 'rendering',
      stage: 'converting',
      pageCount: 0,
      pages: [],
      hasTextLayer: false,
      engine: null,
      converter: null,
      error: null,
      updatedAt: Date.now(),
      firstReadyPromise,
      promise: null,
    };
    this.jobs.set(previewId, job);

    // Kick off Python PDF worker warmup in parallel with conversion so zero time is wasted sequentially.
    this._pyWorker.warmup().catch(() => {});

    const effectiveEngine = extension === 'docx' ? resolveDocxEngine() : 'auto';
    const oxdocxHandlesJob = Boolean(
      extension === 'docx' &&
      !liveBroker &&
      (effectiveEngine === 'oxdocx' || (effectiveEngine === 'auto' && probeOxDocx().available))
    );
    const usePartial = Boolean(
      kind === 'word' &&
      !liveBroker &&
      !oxdocxHandlesJob &&
      size >= PARTIAL_MIN_FILE_BYTES &&
      process.platform === 'win32' &&
      findNativeOfficeHostExe()
    );

    job.promise = this._serialExport(async () => {
      const srcCopy = isBlob ? sourcePath : path.join(dir, `src.${extension}`);
      try {
        if (force) {
          await fsp.rm(path.join(dir, 'pages'), { recursive: true, force: true }).catch(() => {});
          await this._tryPythonRequest({ cmd: 'close', pdf: pdfPath }, 3000);
          await this._tryPythonRequest({ cmd: 'close', pdf: partialPath }, 3000);
        }
        if (!liveBroker && !isBlob) {
          await fsp.copyFile(sourcePath, srcCopy);
        }
        job.stage = 'converting';
        job.updatedAt = Date.now();

        let partialHandled = false;
        const onPartial = usePartial
          ? async (pPdf) => {
              if (partialHandled || !pPdf || !fs.existsSync(pPdf)) return;
              partialHandled = true;
              try {
                const info = await this._inspectPdf(pPdf);
                if (info.pageCount > 0 && job.status === 'rendering') {
                  job.activePdfPath = pPdf;
                  job.pageCount = info.pageCount;
                  job.pages = info.pages;
                  job.hasTextLayer = info.hasTextLayer;
                  job.engine = info.engine;
                  job.status = 'partial';
                  job.stage = 'partial';
                  job.updatedAt = Date.now();
                  await this._prewarmFirstPage(job, pPdf);
                  resolveFirstReady();
                }
              } catch {}
            }
          : null;

        const converter = await this._convertSourceToPdf(kind, liveBroker ? sourcePath : srcCopy, pdfPath, {
          extension,
          engine: effectiveEngine,
          liveBroker,
          partialPath: usePartial ? partialPath : null,
          partialTo: usePartial ? 1 : 0,
          onPartial,
        });
        job.converter = converter;

        job.stage = 'inspecting';
        job.updatedAt = Date.now();
        const info = await this._inspectPdf(pdfPath);
        job.activePdfPath = pdfPath;
        job.pageCount = info.pageCount;
        job.pages = info.pages;
        job.hasTextLayer = info.hasTextLayer;
        job.engine = info.engine;
        job.status = 'ready';
        job.stage = 'ready';
        job.error = null;
        job.updatedAt = Date.now();

        if (!partialHandled) {
          await this._prewarmFirstPage(job, pdfPath);
        }

        const persist = {
          previewId: job.previewId,
          path: job.path,
          name: job.name,
          extension: job.extension,
          kind: job.kind,
          size: job.size,
          mtime: job.mtime,
          isBlob: job.isBlob,
          pageCount: job.pageCount,
          pages: job.pages,
          hasTextLayer: job.hasTextLayer,
          engine: job.engine,
          converter: job.converter,
          createdAt: new Date().toISOString(),
        };
        const tmpMeta = `${metaPath}.tmp`;
        await fsp.writeFile(tmpMeta, JSON.stringify(persist, null, 2));
        await fsp.rename(tmpMeta, metaPath);

        if (fs.existsSync(partialPath)) {
          await this._tryPythonRequest({ cmd: 'close', pdf: partialPath }, 3000);
          await fsp.unlink(partialPath).catch(() => {});
        }
      } catch (err) {
        job.status = 'error';
        job.stage = 'error';
        job.error = err?.message || String(err);
        job.updatedAt = Date.now();
      } finally {
        resolveFirstReady();
        if (!isBlob && !liveBroker) {
          await fsp.unlink(srcCopy).catch(() => {});
        }
      }
    });

    if (waitReadyMs > 0) {
      await Promise.race([
        job.firstReadyPromise.catch(() => {}),
        new Promise(r => setTimeout(r, waitReadyMs)),
      ]);
    }
    return this._publicJob(job);
  }

  async getPagePngPath(previewId, pageNum, rawDpi = 150) {
    const job = this.getJob(previewId);
    if (!job) throw makeError('NOT_FOUND', 'Preview not found', 404);
    const page = Number(pageNum);
    if (!Number.isInteger(page) || page < 1) {
      throw makeError('RANGE', `Invalid page number: ${pageNum}`, 400);
    }

    if (job.status === 'rendering') {
      await job.firstReadyPromise;
    }
    if (job.status === 'partial' && page > job.pageCount) {
      await job.promise;
    }
    if ((job.status !== 'ready' && job.status !== 'partial') || !job.activePdfPath || !fs.existsSync(job.activePdfPath)) {
      throw makeError('NOT_READY', job.error || 'Preview PDF is not ready', 409);
    }
    if (page > job.pageCount) {
      throw makeError('RANGE', `Page ${pageNum} out of range (1..${job.pageCount})`, 400);
    }

    const dpi = snapDpi(rawDpi);
    const pagesDir = path.join(job.dir, 'pages');
    const outPath = path.join(pagesDir, `p${page}_${dpi}.png`);
    if (fs.existsSync(outPath)) return outPath;

    const pdfForRender = (job.status === 'ready' && fs.existsSync(job.pdfPath)) ? job.pdfPath : job.activePdfPath;
    const key = `${previewId}:${page}:${dpi}`;
    if (!this.inFlightPages.has(key)) {
      const p = this._renderPageToPng(pdfForRender, page, dpi, outPath)
        .finally(() => this.inFlightPages.delete(key));
      this.inFlightPages.set(key, p);
    }
    return this.inFlightPages.get(key);
  }

  async getPageText(previewId, pageNum) {
    const job = this.getJob(previewId);
    if (!job) throw makeError('NOT_FOUND', 'Preview not found', 404);
    const page = Number(pageNum);
    if (!Number.isInteger(page) || page < 1) {
      throw makeError('RANGE', `Invalid page number: ${pageNum}`, 400);
    }
    if (job.status === 'rendering') await job.firstReadyPromise;
    if (job.status === 'partial' && page > job.pageCount) await job.promise;
    if ((job.status !== 'ready' && job.status !== 'partial') || !job.activePdfPath || !fs.existsSync(job.activePdfPath)) {
      throw makeError('NOT_READY', job.error || 'Preview not ready', 409);
    }
    if (page > job.pageCount) {
      throw makeError('RANGE', `Page ${pageNum} out of range`, 400);
    }
    const pagesDir = path.join(job.dir, 'pages');
    const textPath = path.join(pagesDir, `t${page}.json`);
    if (fs.existsSync(textPath)) {
      return JSON.parse(await fsp.readFile(textPath, 'utf8'));
    }
    const pdfForText = (job.status === 'ready' && fs.existsSync(job.pdfPath)) ? job.pdfPath : job.activePdfPath;
    const res = await this._tryPythonRequest({ cmd: 'text', pdf: pdfForText, page }, 15000);
    if (!res) return { page, lines: [] };
    const payload = { page, lines: Array.isArray(res.lines) ? res.lines : [] };
    await fsp.mkdir(pagesDir, { recursive: true });
    await fsp.writeFile(textPath, JSON.stringify(payload)).catch(() => {});
    return payload;
  }

  async search(previewId, query) {
    const job = this.getJob(previewId);
    if (!job) throw makeError('NOT_FOUND', 'Preview not found', 404);
    if (job.status === 'rendering' || job.status === 'partial') await job.promise;
    if (job.status !== 'ready' || !fs.existsSync(job.pdfPath)) {
      throw makeError('NOT_READY', job.error || 'Preview not ready', 409);
    }
    const q = String(query || '').trim();
    if (!q) return { query: '', total: 0, truncated: false, hits: [] };
    const res = await this._tryPythonRequest({ cmd: 'search', pdf: job.pdfPath, query: q }, 20000);
    if (!res) {
      return { query: q, total: 0, truncated: false, hits: [], unsupported: true };
    }
    return {
      query: q,
      total: res.total || 0,
      truncated: Boolean(res.truncated),
      hits: Array.isArray(res.hits) ? res.hits : [],
    };
  }

  async exportPreviewPdf(previewId, outputPath = null) {
    const job = this.getJob(previewId);
    if (!job) throw makeError('NOT_FOUND', 'Preview not found', 404);
    if (job.status === 'rendering' || job.status === 'partial') await job.promise;
    if (job.status !== 'ready' || !fs.existsSync(job.pdfPath)) {
      throw makeError('NOT_READY', job.error || 'Preview PDF not ready', 409);
    }
    let target;
    if (outputPath) {
      target = path.resolve(outputPath);
    } else if (job.path) {
      target = path.join(path.dirname(job.path), `${path.basename(job.path, path.extname(job.path))}.pdf`);
    } else {
      target = path.join(job.dir, `${path.basename(job.name, path.extname(job.name))}.pdf`);
    }
    await fsp.mkdir(path.dirname(target), { recursive: true });
    if (path.resolve(job.pdfPath) !== path.resolve(target)) {
      await fsp.copyFile(job.pdfPath, target);
    }
    const st = await fsp.stat(target);
    return { exported: true, pdfPath: target, bytes: st.size };
  }

  async dispose() {
    for (const t of this._warmupTimers) clearTimeout(t);
    this._warmupTimers = [];
    const stops = [this._pyWorker.dispose().catch(() => {})];
    for (const d of this._daemons.values()) {
      stops.push(d.dispose().catch(() => {}));
    }
    this._daemons.clear();
    await Promise.all(stops);
  }
}
