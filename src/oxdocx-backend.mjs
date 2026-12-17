// Native headless OxDocx backend for instant .docx -> PDF conversion
// without requiring Microsoft Office or LibreOffice.
import fs from 'node:fs';
import fsp from 'node:fs/promises';
import path from 'node:path';
import crypto from 'node:crypto';
import cp from 'node:child_process';
import { performance } from 'node:perf_hooks';

export const DOCX_ENGINES = Object.freeze(['auto', 'oxdocx', 'office', 'libreoffice']);
export const OXDOCX_REVISIONS = Object.freeze(['accept', 'reject', 'markup', 'markup-format']);
export const OXDOCX_COMMENTS = Object.freeze(['hide', 'inline', 'endnotes', 'margin']);

export const DEFAULT_OXDOCX_TIMEOUT_MS = 60_000;
export const MIN_OXDOCX_TIMEOUT_MS = 1_000;
export const MAX_OXDOCX_TIMEOUT_MS = 600_000;
export const MAX_DOCX_BYTES = 100 * 1024 * 1024; // 100 MB

const PROBE_TIMEOUT_MS = 5_000;
const PROBE_CACHE_TTL_MS = 60_000;
const MAX_STDERR_CHARS = 1_200;

let probeCache = null; // { key, expiresAt, result }

function makeError(code, message, statusCode = 400) {
  return Object.assign(new Error(message), { code, statusCode });
}

function hasControlChars(value) {
  return /[\0\r\n]/.test(value);
}

export function validateSafePath(rawPath, label = 'path') {
  if (typeof rawPath !== 'string' || !rawPath.trim()) {
    throw makeError('INVALID_PATH', `Invalid ${label}: expected a non-empty path string.`, 400);
  }
  if (hasControlChars(rawPath)) {
    throw makeError('INVALID_PATH', `Invalid ${label}: control characters are not allowed.`, 400);
  }
  return path.resolve(rawPath.trim());
}

export function resolveDocxEngine(overrideEngine = null, env = process.env) {
  if (overrideEngine !== null && overrideEngine !== undefined && String(overrideEngine).trim() !== '') {
    const normalized = String(overrideEngine).trim().toLowerCase();
    if (!DOCX_ENGINES.includes(normalized)) {
      throw makeError(
        'INVALID_OPTION',
        `Unsupported DOCX engine "${overrideEngine}". Expected one of: ${DOCX_ENGINES.join(', ')}.`,
        400
      );
    }
    return normalized;
  }
  const fromEnv = String(env?.DOCPANE_DOCX_ENGINE || '').trim().toLowerCase();
  if (fromEnv && DOCX_ENGINES.includes(fromEnv)) {
    return fromEnv;
  }
  return 'auto';
}

export function resolveOxDocxTimeout(overrideTimeoutMs = null, env = process.env) {
  if (overrideTimeoutMs !== null && overrideTimeoutMs !== undefined) {
    const n = Number(overrideTimeoutMs);
    if (!Number.isFinite(n) || n < MIN_OXDOCX_TIMEOUT_MS || n > MAX_OXDOCX_TIMEOUT_MS) {
      throw makeError(
        'INVALID_OPTION',
        `Invalid OxDocx timeout "${overrideTimeoutMs}". Must be between ${MIN_OXDOCX_TIMEOUT_MS} and ${MAX_OXDOCX_TIMEOUT_MS} ms.`,
        400
      );
    }
    return Math.round(n);
  }
  const raw = env?.DOCPANE_OXDOCX_TIMEOUT_MS;
  if (raw !== undefined && raw !== null && String(raw).trim() !== '') {
    const n = Number(raw);
    if (Number.isFinite(n) && n > 0) {
      return Math.round(Math.min(MAX_OXDOCX_TIMEOUT_MS, Math.max(MIN_OXDOCX_TIMEOUT_MS, n)));
    }
  }
  return DEFAULT_OXDOCX_TIMEOUT_MS;
}

export function hasOxDocxSpecificOptions(options = {}) {
  if (!options || typeof options !== 'object') return false;
  return Boolean(
    options.pdfA ||
    options.pdf_a ||
    options.revisions ||
    options.comments ||
    options.evalFields ||
    options.eval_fields ||
    options.pureRust ||
    options.pure_rust ||
    options.fontDir ||
    (Array.isArray(options.fontDirs) && options.fontDirs.length > 0)
  );
}

function isRunnableFile(filePath, platform, fsModule) {
  try {
    const st = fsModule.statSync(filePath);
    if (!st.isFile()) return false;
    if (platform !== 'win32' && typeof fsModule.accessSync === 'function') {
      fsModule.accessSync(filePath, fs.constants.X_OK);
    }
    return true;
  } catch {
    return false;
  }
}

function searchPathForOxDocx(pathEnv, platform, fsModule) {
  const dirs = String(pathEnv || '').split(path.delimiter).filter(Boolean);
  // On Windows, never match .cmd/.bat shims (execFile runs with shell: false only).
  const names = platform === 'win32' ? ['oxdocx.exe', 'oxdocx'] : ['oxdocx'];
  for (const dir of dirs) {
    for (const name of names) {
      const candidate = path.join(dir, name);
      if (isRunnableFile(candidate, platform, fsModule)) {
        return path.resolve(candidate);
      }
    }
  }
  return null;
}

function resolveConfiguredBinary(rawValue, envName, pathEnv, platform, fsModule) {
  const trimmed = String(rawValue || '').trim();
  if (!trimmed) return null;
  if (hasControlChars(trimmed)) {
    return {
      binary: null,
      source: envName,
      reason: `Configured ${envName} contains invalid control characters.`,
    };
  }
  const hasSep = trimmed.includes('/') || trimmed.includes('\\') || path.isAbsolute(trimmed);
  if (hasSep) {
    const resolved = path.resolve(trimmed);
    if (isRunnableFile(resolved, platform, fsModule)) {
      return { binary: resolved, source: envName, reason: null };
    }
    return {
      binary: null,
      source: envName,
      reason: `Configured ${envName} binary not found: ${resolved}`,
    };
  }
  const dirs = String(pathEnv || '').split(path.delimiter).filter(Boolean);
  const candidates = platform === 'win32' && !trimmed.toLowerCase().endsWith('.exe')
    ? [`${trimmed}.exe`, trimmed]
    : [trimmed];
  for (const dir of dirs) {
    for (const name of candidates) {
      const candidate = path.join(dir, name);
      if (isRunnableFile(candidate, platform, fsModule)) {
        return { binary: path.resolve(candidate), source: envName, reason: null };
      }
    }
  }
  const localResolved = path.resolve(trimmed);
  if (isRunnableFile(localResolved, platform, fsModule)) {
    return { binary: localResolved, source: envName, reason: null };
  }
  return {
    binary: null,
    source: envName,
    reason: `Configured ${envName} binary "${trimmed}" was not found.`,
  };
}

export function findOxDocxBinary({ env = process.env, platform = process.platform, fsModule = fs } = {}) {
  const pathEnv = env?.PATH || env?.Path || '';

  const fromDocPaneEnv = resolveConfiguredBinary(env?.DOCPANE_OXDOCX_BIN, 'DOCPANE_OXDOCX_BIN', pathEnv, platform, fsModule);
  if (fromDocPaneEnv) return fromDocPaneEnv;

  const fromOxEnv = resolveConfiguredBinary(env?.OXDOCX_BIN, 'OXDOCX_BIN', pathEnv, platform, fsModule);
  if (fromOxEnv) return fromOxEnv;

  const onPath = searchPathForOxDocx(pathEnv, platform, fsModule);
  if (onPath) {
    return { binary: onPath, source: 'PATH', reason: null };
  }

  return {
    binary: null,
    source: null,
    reason: 'oxdocx binary not found on PATH (set DOCPANE_OXDOCX_BIN or OXDOCX_BIN).',
  };
}

export function parseOxDocxVersion(rawOutput) {
  const text = String(rawOutput || '').trim();
  if (!text) return null;
  const semver = /\b(\d+\.\d+\.\d+(?:-[0-9A-Za-z.-]+)?(?:\+[0-9A-Za-z.-]+)?)\b/.exec(text);
  if (semver) return semver[1];
  const firstLine = text.split(/\r?\n/).find(line => line.trim()) || '';
  return firstLine.trim().slice(0, 64) || null;
}

export function resetOxDocxCache() {
  probeCache = null;
}

function buildProbeCacheKey(env, platform) {
  return [
    platform,
    String(env?.DOCPANE_OXDOCX_BIN || '').trim(),
    String(env?.OXDOCX_BIN || '').trim(),
    String(env?.PATH || env?.Path || ''),
  ].join('\0');
}

export function probeOxDocx({
  env = process.env,
  platform = process.platform,
  forceRefresh = false,
  timeoutMs = PROBE_TIMEOUT_MS,
  execFileSyncFn = cp.execFileSync,
  fsModule = fs,
} = {}) {
  const useCache = execFileSyncFn === cp.execFileSync && fsModule === fs;
  const cacheKey = useCache ? buildProbeCacheKey(env, platform) : '';

  if (useCache && !forceRefresh && probeCache && probeCache.key === cacheKey && Date.now() < probeCache.expiresAt) {
    return { ...probeCache.result };
  }

  const found = findOxDocxBinary({ env, platform, fsModule });
  let result;

  if (!found.binary) {
    result = {
      available: false,
      binary: null,
      version: null,
      source: found.source,
      reason: found.reason,
    };
  } else {
    try {
      const stdout = execFileSyncFn(found.binary, ['--version'], {
        encoding: 'utf8',
        shell: false,
        windowsHide: true,
        timeout: timeoutMs,
        maxBuffer: 64 * 1024,
      });
      result = {
        available: true,
        binary: found.binary,
        version: parseOxDocxVersion(stdout),
        source: found.source,
        reason: null,
      };
    } catch (err) {
      const detail = String(err?.stderr || err?.message || err).trim().slice(0, 300);
      result = {
        available: false,
        binary: found.binary,
        version: null,
        source: found.source,
        reason: `Failed to execute oxdocx --version: ${detail}`,
      };
    }
  }

  if (useCache) {
    probeCache = {
      key: cacheKey,
      expiresAt: Date.now() + PROBE_CACHE_TTL_MS,
      result,
    };
  }
  return { ...result };
}

export function resolveActiveDocxEngine({
  env = process.env,
  officeProbe = null,
  hasSoffice = false,
  hasNativeOfficeHost = false,
  oxdocxProbe = null,
} = {}) {
  const configured = resolveDocxEngine(null, env);
  const ox = oxdocxProbe || probeOxDocx({ env });
  const backends = Array.isArray(officeProbe?.availableBackends) ? officeProbe.availableBackends : [];
  const hasOffice = Boolean(
    officeProbe?.backend === 'msoffice' ||
    officeProbe?.backend === 'macos-office' ||
    backends.includes('msoffice') ||
    backends.includes('macos-office') ||
    hasNativeOfficeHost
  );
  const hasLibreOffice = Boolean(
    officeProbe?.backend === 'libreoffice' ||
    backends.includes('libreoffice') ||
    hasSoffice
  );

  let active = 'none';
  if (configured === 'oxdocx') {
    active = ox.available ? 'oxdocx' : 'none';
  } else if (configured === 'office') {
    active = hasOffice ? 'office' : 'none';
  } else if (configured === 'libreoffice') {
    active = hasLibreOffice ? 'libreoffice' : 'none';
  } else {
    if (ox.available) active = 'oxdocx';
    else if (hasOffice) active = 'office';
    else if (hasLibreOffice) active = 'libreoffice';
  }

  return {
    configured,
    active,
    oxdocx: ox,
  };
}

export function buildOxDocxArgs(inputPath, outputPath, options = {}) {
  const resolvedInput = validateSafePath(inputPath, 'inputPath');
  const resolvedOutput = validateSafePath(outputPath, 'outputPath');
  const args = [];

  const pdfA = Boolean(options.pdfA ?? options.pdf_a);
  if (pdfA) args.push('--pdf-a');

  if (options.revisions !== undefined && options.revisions !== null && String(options.revisions).trim() !== '') {
    const rev = String(options.revisions).trim().toLowerCase();
    if (!OXDOCX_REVISIONS.includes(rev)) {
      throw makeError(
        'INVALID_OPTION',
        `Unsupported OxDocx revisions mode "${options.revisions}". Expected one of: ${OXDOCX_REVISIONS.join(', ')}.`,
        400
      );
    }
    args.push('--revisions', rev);
  }

  if (options.comments !== undefined && options.comments !== null && String(options.comments).trim() !== '') {
    const cmt = String(options.comments).trim().toLowerCase();
    if (!OXDOCX_COMMENTS.includes(cmt)) {
      throw makeError(
        'INVALID_OPTION',
        `Unsupported OxDocx comments mode "${options.comments}". Expected one of: ${OXDOCX_COMMENTS.join(', ')}.`,
        400
      );
    }
    args.push('--comments', cmt);
  }

  const evalFields = Boolean(options.evalFields ?? options.eval_fields);
  if (evalFields) args.push('--eval-fields');

  const pureRust = Boolean(options.pureRust ?? options.pure_rust);
  if (pureRust) args.push('--pure-rust');

  const fontDirs = [];
  if (typeof options.fontDir === 'string' && options.fontDir.trim()) {
    fontDirs.push(options.fontDir);
  }
  if (Array.isArray(options.fontDirs)) {
    for (const dir of options.fontDirs) {
      if (typeof dir === 'string' && dir.trim()) fontDirs.push(dir);
    }
  }
  for (const dir of fontDirs) {
    args.push('--font-dir', validateSafePath(dir, 'fontDir'));
  }

  if (options.metricsJson) args.push('--metrics-json');

  args.push(resolvedInput, resolvedOutput);
  return args;
}

function runExecFileAsync(execFileFn, command, args, opts) {
  return new Promise((resolve, reject) => {
    execFileFn(command, args, opts, (err, stdout, stderr) => {
      if (err) {
        err.stdout = stdout;
        err.stderr = stderr;
        reject(err);
        return;
      }
      resolve({ stdout: String(stdout || ''), stderr: String(stderr || '') });
    });
  });
}

async function renameWithRetry(fromPath, toPath) {
  for (let attempt = 0; attempt < 3; attempt++) {
    try {
      await fsp.rename(fromPath, toPath);
      return;
    } catch (err) {
      if ((err?.code === 'EPERM' || err?.code === 'EBUSY') && attempt < 2) {
        await new Promise(r => setTimeout(r, 80 * (attempt + 1)));
        continue;
      }
      throw err;
    }
  }
}

export async function convertDocxWithOxDocx(inputPath, outputPath, options = {}) {
  const env = options.env || process.env;
  const platform = options.platform || process.platform;
  const fsModule = options.fsModule || fs;
  const execFileSyncFn = options.execFileSyncFn || cp.execFileSync;
  const execFileFn = options.execFileFn || cp.execFile;

  const resolvedInput = validateSafePath(inputPath, 'inputPath');
  const resolvedOutput = validateSafePath(outputPath, 'outputPath');

  if (path.extname(resolvedInput).toLowerCase() !== '.docx') {
    throw makeError('FORMAT', `OxDocx only supports .docx files (received "${path.basename(resolvedInput)}").`, 400);
  }

  let inStat;
  try {
    inStat = await fsp.stat(resolvedInput);
  } catch {
    throw makeError('NOT_FOUND', `Input .docx file not found: ${resolvedInput}`, 404);
  }
  if (!inStat.isFile()) {
    throw makeError('NOT_FOUND', `Input path is not a regular file: ${resolvedInput}`, 400);
  }
  if (inStat.size === 0 || inStat.size > MAX_DOCX_BYTES) {
    throw makeError('SIZE', 'Input .docx file must be non-empty and up to 100 MB.', 400);
  }

  const head = Buffer.alloc(4);
  const fh = await fsp.open(resolvedInput, 'r');
  try {
    const { bytesRead } = await fh.read(head, 0, 4, 0);
    if (bytesRead < 4 || head.readUInt32LE(0) !== 0x04034b50) {
      throw makeError('CORRUPT', 'Input .docx file is not a valid OOXML ZIP archive.', 400);
    }
  } finally {
    await fh.close().catch(() => {});
  }

  const probe = options.probe || probeOxDocx({ env, platform, execFileSyncFn, fsModule });
  if (!probe.available || !probe.binary) {
    throw makeError(
      'OXDOCX_UNAVAILABLE',
      probe.reason || 'OxDocx binary is not available.',
      503
    );
  }

  const timeoutMs = resolveOxDocxTimeout(options.timeoutMs, env);
  const pureRust = options.pureRust ?? options.pure_rust ?? (env?.DOCPANE_OXDOCX_PURE_RUST === '1');
  const fontDir = options.fontDir ?? (env?.DOCPANE_OXDOCX_FONT_DIR || undefined);

  const outDir = path.dirname(resolvedOutput);
  await fsp.mkdir(outDir, { recursive: true });
  const tmpOutput = path.join(
    outDir,
    `.oxdocx-${process.pid}-${crypto.randomBytes(6).toString('hex')}.tmp.pdf`
  );

  const args = buildOxDocxArgs(resolvedInput, tmpOutput, {
    ...options,
    pureRust,
    fontDir,
  });

  const startedAt = performance.now();
  try {
    await runExecFileAsync(execFileFn, probe.binary, args, {
      shell: false,
      windowsHide: true,
      timeout: timeoutMs,
      maxBuffer: 4 * 1024 * 1024,
      encoding: 'utf8',
    });

    let outStat;
    try {
      outStat = await fsp.stat(tmpOutput);
    } catch {
      throw makeError('OXDOCX_INVALID_OUTPUT', 'OxDocx exited successfully but produced no PDF file.', 500);
    }
    if (!outStat.isFile() || outStat.size < 8) {
      throw makeError('OXDOCX_INVALID_OUTPUT', 'OxDocx produced an empty or truncated PDF file.', 500);
    }

    const pdfHead = Buffer.alloc(5);
    const outFh = await fsp.open(tmpOutput, 'r');
    try {
      const { bytesRead } = await outFh.read(pdfHead, 0, 5, 0);
      if (bytesRead < 5 || pdfHead.toString('ascii') !== '%PDF-') {
        throw makeError('OXDOCX_INVALID_OUTPUT', 'OxDocx output does not start with a valid %PDF- header.', 500);
      }
    } finally {
      await outFh.close().catch(() => {});
    }

    await renameWithRetry(tmpOutput, resolvedOutput);
    const durationMs = Math.max(1, Math.round(performance.now() - startedAt));

    return {
      exported: true,
      pdfPath: resolvedOutput,
      bytes: outStat.size,
      engine: 'oxdocx',
      version: probe.version,
      durationMs,
      options: {
        pdfA: Boolean(options.pdfA ?? options.pdf_a),
        revisions: options.revisions ? String(options.revisions).trim().toLowerCase() : null,
        comments: options.comments ? String(options.comments).trim().toLowerCase() : null,
        evalFields: Boolean(options.evalFields ?? options.eval_fields),
      },
    };
  } catch (err) {
    if (err?.code && String(err.code).startsWith('OXDOCX_') || err?.code === 'INVALID_OPTION' || err?.code === 'INVALID_PATH') {
      throw err;
    }
    if (err?.killed || err?.code === 'ETIMEDOUT') {
      throw makeError('OXDOCX_TIMEOUT', `OxDocx PDF conversion timed out after ${timeoutMs} ms.`, 504);
    }
    const stderrText = String(err?.stderr || '').trim().slice(0, MAX_STDERR_CHARS);
    const detail = stderrText || String(err?.message || err).trim().slice(0, MAX_STDERR_CHARS);
    throw makeError('OXDOCX_FAILED', `OxDocx conversion failed: ${detail}`, 500);
  } finally {
    await fsp.unlink(tmpOutput).catch(() => {});
  }
}
