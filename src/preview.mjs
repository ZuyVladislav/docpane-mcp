import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import cp from 'node:child_process';
import { fileURLToPath } from 'node:url';
import { getFormat, SUPPORTED_EXTENSIONS } from './formats.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(__dirname, '..');
const PDF_RENDERER_SCRIPT = path.join(__dirname, 'pdf-renderer.py');

const MAX_PREVIEW_FILE_BYTES = 100 * 1024 * 1024;
const PREVIEW_TTL_MS = 7 * 24 * 60 * 60 * 1000;
const WORKER_IDLE_MS = 90 * 1000;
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

function probePythonForPdf() {
  const candidates = process.platform === 'win32'
    ? [
        { cmd: 'python', prefixArgs: [] },
        { cmd: 'py', prefixArgs: ['-3'] },
        { cmd: 'python3', prefixArgs: [] },
      ]
    : [
        { cmd: 'python3', prefixArgs: [] },
        { cmd: 'python', prefixArgs: [] },
      ];
  for (const c of candidates) {
    try {
      const r = cp.spawnSync(
        c.cmd,
        [...c.prefixArgs, '-c', 'import importlib.util as u; print("ok" if (u.find_spec("pymupdf") or u.find_spec("fitz") or u.find_spec("pypdfium2")) else "no")'],
        { encoding: 'utf8', timeout: 4000, windowsHide: true }
      );
      if (r.status === 0 && String(r.stdout || '').trim() === 'ok') {
        return c;
      }
    } catch {}
  }
  return null;
}

class PythonPdfWorker {
  constructor(pythonSpec) {
    this.pythonSpec = pythonSpec;
    this.proc = null;
    this.engine = null;
    this.readyPromise = null;
    this.buf = '';
    this.nextId = 1;
    this.pending = new Map();
    this.idleTimer = null;
  }

  _touchIdle() {
    if (this.idleTimer) clearTimeout(this.idleTimer);
    this.idleTimer = setTimeout(() => {
      this.stop().catch(() => {});
    }, WORKER_IDLE_MS);
    this.idleTimer.unref();
  }

  _start() {
    if (this.proc && !this.proc.killed && this.readyPromise) {
      return this.readyPromise;
    }
    this.buf = '';
    this.readyPromise = new Promise((resolve, reject) => {
      const proc = cp.spawn(
        this.pythonSpec.cmd,
        [...this.pythonSpec.prefixArgs, '-u', PDF_RENDERER_SCRIPT],
        {
          stdio: ['pipe', 'pipe', 'pipe'],
          windowsHide: true,
          env: { ...process.env, PYTHONIOENCODING: 'utf-8', PYTHONUTF8: '1' },
        }
      );
      this.proc = proc;
      let settled = false;
      const startTimer = setTimeout(() => {
        if (!settled) {
          settled = true;
          try { proc.kill(); } catch {}
          reject(new Error('PDF renderer worker timed out during startup'));
        }
      }, 10000);
      startTimer.unref();

      let stderrTail = '';
      proc.stderr.on('data', chunk => {
        stderrTail = (stderrTail + chunk.toString('utf8')).slice(-800);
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
              this.engine = msg.engine || 'pymupdf';
              this._touchIdle();
              resolve(this.engine);
            } else {
              reject(new Error(msg.error || 'PDF renderer worker failed to initialize'));
            }
            continue;
          }
          if (msg.id && this.pending.has(msg.id)) {
            const p = this.pending.get(msg.id);
            this.pending.delete(msg.id);
            clearTimeout(p.timer);
            if (msg.ok) p.resolve(msg);
            else p.reject(new Error(msg.error || 'PDF renderer error'));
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
        const err = new Error(`PDF renderer worker exited (code ${code})${stderrTail ? `: ${stderrTail.trim()}` : ''}`);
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

    this._pythonSpec = undefined; // lazy probed
    this._pyWorker = null;
    this._popplerBin = undefined;
    this._pdfinfoBin = undefined;

    this._pruneOldPreviews();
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

  _getPythonWorker() {
    if (this._pythonSpec === undefined) {
      this._pythonSpec = fs.existsSync(PDF_RENDERER_SCRIPT) ? probePythonForPdf() : null;
    }
    if (!this._pythonSpec) return null;
    if (!this._pyWorker) {
      this._pyWorker = new PythonPdfWorker(this._pythonSpec);
    }
    return this._pyWorker;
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
      status: job.status, // 'rendering' | 'ready' | 'error'
      stage: job.stage || job.status,
      pageCount: job.pageCount || 0,
      pages: job.pages || [],
      hasTextLayer: Boolean(job.hasTextLayer),
      engine: job.engine || null,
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
    // Hydrate from disk cache if server restarted while UI kept a previewId.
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
          status: 'ready',
          stage: 'ready',
          error: null,
          promise: Promise.resolve(),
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

  async _convertViaOfficeHost(kind, inputCopyPath, outputPdfPath) {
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

  async _convertSourceToPdf(kind, sourceCopyPath, pdfPath, { liveBroker = false } = {}) {
    const tmpPdf = `${pdfPath}.${process.pid}.${Date.now()}.tmp.pdf`;
    try {
      // If requested from the currently active live session, export straight from live COM/UNO.
      if (liveBroker && this.broker?.active && this.broker?.native && !this.broker.native.exited) {
        const res = await this.broker.exportPdf(tmpPdf);
        if (res?.exported && fs.existsSync(tmpPdf) && fs.statSync(tmpPdf).size > 0) {
          await fsp.rename(tmpPdf, pdfPath);
          return 'live-office';
        }
      }

      let primaryErr = null;
      if (process.platform === 'win32' && findNativeOfficeHostExe()) {
        try {
          const ok = await this._convertViaOfficeHost(kind, sourceCopyPath, tmpPdf);
          if (ok) {
            await fsp.rename(tmpPdf, pdfPath);
            return 'ms-office-com';
          }
        } catch (err) {
          primaryErr = err;
        }
      }

      if (findSofficeBinary()) {
        const ok = await this._convertViaSoffice(sourceCopyPath, tmpPdf);
        if (ok) {
          await fsp.rename(tmpPdf, pdfPath);
          return 'libreoffice';
        }
      }

      if (primaryErr) throw primaryErr;
      throw makeError(
        'NO_CONVERTER',
        'No local Office PDF converter found (Microsoft Office or LibreOffice is required for preview).',
        503
      );
    } finally {
      await fsp.unlink(tmpPdf).catch(() => {});
    }
  }

  async _inspectPdf(pdfPath) {
    const py = this._getPythonWorker();
    if (py) {
      const res = await py.request({ cmd: 'info', pdf: pdfPath }, 20000);
      return {
        pageCount: res.pageCount || 0,
        pages: Array.isArray(res.pages) ? res.pages : [],
        hasTextLayer: Boolean(res.hasTextLayer),
        engine: res.engine || 'pymupdf',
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
    const py = this._getPythonWorker();
    if (py) {
      await py.request({ cmd: 'render', pdf: pdfPath, page: pageNum, dpi, outPath }, 25000);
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
    const cacheSeed = isLiveDirty
      ? `live|${resolved.toLowerCase()}|${this.broker.active.revision}|${Date.now()}`
      : `${resolved.toLowerCase()}|${stat.size}|${Math.round(stat.mtimeMs)}`;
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
    const metaPath = path.join(dir, 'meta.json');

    if (!force) {
      const existing = this.jobs.get(previewId);
      if (existing && (existing.status === 'ready' || existing.status === 'rendering')) {
        if (existing.status === 'rendering' && waitReadyMs > 0) {
          await Promise.race([
            existing.promise.catch(() => {}),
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
              status: 'ready',
              stage: 'ready',
              error: null,
              promise: Promise.resolve(),
              updatedAt: Date.now(),
            };
            this.jobs.set(previewId, hydrated);
            return this._publicJob(hydrated);
          }
        } catch {}
      }
    }

    await fsp.mkdir(dir, { recursive: true });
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
      status: 'rendering',
      stage: 'converting',
      pageCount: 0,
      pages: [],
      hasTextLayer: false,
      engine: null,
      error: null,
      updatedAt: Date.now(),
      promise: null,
    };
    this.jobs.set(previewId, job);

    job.promise = this._serialExport(async () => {
      const srcCopy = path.join(dir, `src.${extension}`);
      try {
        if (force) {
          await fsp.rm(path.join(dir, 'pages'), { recursive: true, force: true }).catch(() => {});
          if (this._pyWorker) {
            await this._pyWorker.request({ cmd: 'close', pdf: pdfPath }, 3000).catch(() => {});
          }
        }
        if (!liveBroker) {
          await fsp.copyFile(sourcePath, srcCopy);
        }
        job.stage = 'converting';
        job.updatedAt = Date.now();
        await this._convertSourceToPdf(kind, liveBroker ? sourcePath : srcCopy, pdfPath, { liveBroker });

        job.stage = 'inspecting';
        job.updatedAt = Date.now();
        const info = await this._inspectPdf(pdfPath);
        job.pageCount = info.pageCount;
        job.pages = info.pages;
        job.hasTextLayer = info.hasTextLayer;
        job.engine = info.engine;
        job.status = 'ready';
        job.stage = 'ready';
        job.error = null;
        job.updatedAt = Date.now();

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
          createdAt: new Date().toISOString(),
        };
        const tmpMeta = `${metaPath}.tmp`;
        await fsp.writeFile(tmpMeta, JSON.stringify(persist, null, 2));
        await fsp.rename(tmpMeta, metaPath);
      } catch (err) {
        job.status = 'error';
        job.stage = 'error';
        job.error = err?.message || String(err);
        job.updatedAt = Date.now();
      } finally {
        if (!isBlob) {
          await fsp.unlink(srcCopy).catch(() => {});
        }
      }
    });

    if (waitReadyMs > 0) {
      await Promise.race([
        job.promise.catch(() => {}),
        new Promise(r => setTimeout(r, waitReadyMs)),
      ]);
    }
    return this._publicJob(job);
  }

  async getPagePngPath(previewId, pageNum, rawDpi = 150) {
    const job = this.getJob(previewId);
    if (!job) throw makeError('NOT_FOUND', 'Preview not found', 404);
    if (job.status === 'rendering') {
      await job.promise;
    }
    if (job.status !== 'ready' || !fs.existsSync(job.pdfPath)) {
      throw makeError('NOT_READY', job.error || 'Preview PDF is not ready', 409);
    }
    const page = Number(pageNum);
    if (!Number.isInteger(page) || page < 1 || page > job.pageCount) {
      throw makeError('RANGE', `Page ${pageNum} out of range (1..${job.pageCount})`, 400);
    }
    const dpi = snapDpi(rawDpi);
    const pagesDir = path.join(job.dir, 'pages');
    const outPath = path.join(pagesDir, `p${page}_${dpi}.png`);
    if (fs.existsSync(outPath)) return outPath;

    const key = `${previewId}:${page}:${dpi}`;
    if (!this.inFlightPages.has(key)) {
      const p = this._renderPageToPng(job.pdfPath, page, dpi, outPath)
        .finally(() => this.inFlightPages.delete(key));
      this.inFlightPages.set(key, p);
    }
    return this.inFlightPages.get(key);
  }

  async getPageText(previewId, pageNum) {
    const job = this.getJob(previewId);
    if (!job) throw makeError('NOT_FOUND', 'Preview not found', 404);
    if (job.status === 'rendering') await job.promise;
    if (job.status !== 'ready' || !fs.existsSync(job.pdfPath)) {
      throw makeError('NOT_READY', job.error || 'Preview not ready', 409);
    }
    const page = Number(pageNum);
    if (!Number.isInteger(page) || page < 1 || page > job.pageCount) {
      throw makeError('RANGE', `Page ${pageNum} out of range`, 400);
    }
    const pagesDir = path.join(job.dir, 'pages');
    const textPath = path.join(pagesDir, `t${page}.json`);
    if (fs.existsSync(textPath)) {
      return JSON.parse(await fsp.readFile(textPath, 'utf8'));
    }
    const py = this._getPythonWorker();
    if (!py) {
      return { page, lines: [] };
    }
    const res = await py.request({ cmd: 'text', pdf: job.pdfPath, page }, 15000);
    const payload = { page, lines: Array.isArray(res.lines) ? res.lines : [] };
    await fsp.mkdir(pagesDir, { recursive: true });
    await fsp.writeFile(textPath, JSON.stringify(payload)).catch(() => {});
    return payload;
  }

  async search(previewId, query) {
    const job = this.getJob(previewId);
    if (!job) throw makeError('NOT_FOUND', 'Preview not found', 404);
    if (job.status === 'rendering') await job.promise;
    if (job.status !== 'ready' || !fs.existsSync(job.pdfPath)) {
      throw makeError('NOT_READY', job.error || 'Preview not ready', 409);
    }
    const q = String(query || '').trim();
    if (!q) return { query: '', total: 0, truncated: false, hits: [] };
    const py = this._getPythonWorker();
    if (!py) {
      return { query: q, total: 0, truncated: false, hits: [], unsupported: true };
    }
    const res = await py.request({ cmd: 'search', pdf: job.pdfPath, query: q }, 20000);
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
    if (job.status === 'rendering') await job.promise;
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
    if (this._pyWorker) {
      await this._pyWorker.stop().catch(() => {});
      this._pyWorker = null;
    }
  }
}
