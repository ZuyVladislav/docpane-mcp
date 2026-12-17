import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { EventEmitter } from 'node:events';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';
import {
  buildOxDocxArgs,
  convertDocxWithOxDocx,
  findOxDocxBinary,
  hasOxDocxSpecificOptions,
  parseOxDocxVersion,
  probeOxDocx,
  resetOxDocxCache,
  resolveActiveDocxEngine,
  resolveDocxEngine,
  resolveOxDocxTimeout,
  validateSafePath,
} from '../src/oxdocx-backend.mjs';
import { OfficeBroker } from '../src/broker.mjs';

const fixturesDir = path.resolve('native/fixtures');
const bootstrapDocx = path.join(fixturesDir, 'bootstrap.docx');

class MinimalFakeNativeClient extends EventEmitter {
  constructor(opts) {
    super();
    this.kind = opts.kind;
    this.backend = 'msoffice';
    this.exited = false;
    this.dirty = false;
    this.commands = [];
    this.openFile = null;
    this.ready = Promise.resolve({ event: 'ready', pid: 1001, officePid: 2002 });
    this.closed = Promise.resolve({ code: 0, signal: null });
  }

  async command(op, ...args) {
    this.commands.push([op, ...args]);
    if (op === 'open') {
      this.openFile = Buffer.from(args[0], 'hex').toString('utf16le');
      this.dirty = false;
      return { open: true, dirty: false, mode: 'hidden', pages: 1 };
    }
    if (op === 'state') {
      return { open: Boolean(this.openFile), dirty: this.dirty, mode: 'hidden', pages: 1 };
    }
    if (op === 'edit-word-replace-selection') {
      this.dirty = true;
      return { open: true, dirty: true };
    }
    if (op === 'snapshot') {
      const target = Buffer.from(args[0], 'hex').toString('utf16le');
      fs.copyFileSync(this.openFile, target);
      return { written: true };
    }
    if (op === 'save-ack') {
      this.dirty = args[0] !== '1';
      return {};
    }
    if (op === 'export-pdf') {
      const target = Buffer.from(args[0], 'hex').toString('utf16le');
      fs.writeFileSync(target, Buffer.from('%PDF-1.7\n% live-office\n%%EOF\n'));
      return { exported: true };
    }
    if (op === 'close' || op === 'quit') {
      this.openFile = null;
      this.dirty = false;
      if (op === 'quit') this.exited = true;
      return {};
    }
    return {};
  }

  open(filePath, fmt, initialMode = '') {
    const args = [Buffer.from(filePath, 'utf16le').toString('hex'), String(fmt)];
    if (initialMode === 'popout') args.push('popout');
    return this.command('open', ...args);
  }
  hide() { return this.command('hide'); }
  recoverAndStop() { this.exited = true; }
  async stop() { this.exited = true; return this.closed; }
}

test('findOxDocxBinary respects DOCPANE_OXDOCX_BIN -> OXDOCX_BIN -> PATH priority and blocks .cmd shims on Windows', () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-ox-detect-'));
  try {
    const binA = path.join(tmp, 'custom-a.exe');
    const binB = path.join(tmp, 'custom-b.exe');
    const pathDir = path.join(tmp, 'bin');
    fs.mkdirSync(pathDir, { recursive: true });
    const pathBinWin = path.join(pathDir, 'oxdocx.exe');
    const pathBinUnix = path.join(pathDir, 'oxdocx');
    const pathCmdShim = path.join(pathDir, 'oxdocx.cmd');
    fs.writeFileSync(binA, 'stub');
    fs.writeFileSync(binB, 'stub');
    fs.writeFileSync(pathBinWin, 'stub');
    fs.writeFileSync(pathBinUnix, 'stub');
    fs.writeFileSync(pathCmdShim, '@echo off');
    if (process.platform !== 'win32') {
      for (const f of [binA, binB, pathBinWin, pathBinUnix]) fs.chmodSync(f, 0o755);
    }

    // 1. DOCPANE_OXDOCX_BIN wins over OXDOCX_BIN and PATH
    const r1 = findOxDocxBinary({
      env: { DOCPANE_OXDOCX_BIN: binA, OXDOCX_BIN: binB, PATH: pathDir },
      platform: 'win32',
    });
    assert.equal(r1.binary, path.resolve(binA));
    assert.equal(r1.source, 'DOCPANE_OXDOCX_BIN');

    // 2. OXDOCX_BIN wins over PATH when DOCPANE_OXDOCX_BIN is unset
    const r2 = findOxDocxBinary({
      env: { OXDOCX_BIN: binB, PATH: pathDir },
      platform: 'win32',
    });
    assert.equal(r2.binary, path.resolve(binB));
    assert.equal(r2.source, 'OXDOCX_BIN');

    // 3. PATH lookup finds oxdocx.exe on win32 and oxdocx on linux
    const r3 = findOxDocxBinary({ env: { PATH: pathDir }, platform: 'win32' });
    assert.equal(r3.binary, path.resolve(pathBinWin));
    assert.equal(r3.source, 'PATH');

    const r4 = findOxDocxBinary({ env: { PATH: pathDir }, platform: 'linux' });
    assert.equal(r4.binary, path.resolve(pathBinUnix));
    assert.equal(r4.source, 'PATH');

    // 4. Windows PATH lookup ignores .cmd shims (shell: false only)
    const cmdOnlyDir = path.join(tmp, 'cmd-only');
    fs.mkdirSync(cmdOnlyDir, { recursive: true });
    fs.writeFileSync(path.join(cmdOnlyDir, 'oxdocx.cmd'), '@echo off');
    const r5 = findOxDocxBinary({ env: { PATH: cmdOnlyDir }, platform: 'win32' });
    assert.equal(r5.binary, null);

    // 5. Explicit missing DOCPANE_OXDOCX_BIN does not silently fall through to PATH
    const r6 = findOxDocxBinary({
      env: { DOCPANE_OXDOCX_BIN: path.join(tmp, 'does-not-exist.exe'), PATH: pathDir },
      platform: 'win32',
    });
    assert.equal(r6.binary, null);
    assert.equal(r6.source, 'DOCPANE_OXDOCX_BIN');
    assert.match(r6.reason, /not found/i);
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('probeOxDocx parses versions cleanly, runs with shell:false, and handles failures gracefully', () => {
  assert.equal(parseOxDocxVersion('oxdocx 1.2.3\n'), '1.2.3');
  assert.equal(parseOxDocxVersion('oxdocx 0.5.0-beta.1'), '0.5.0-beta.1');
  assert.equal(parseOxDocxVersion(''), null);

  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-ox-probe-'));
  try {
    const fakeBin = path.join(tmp, 'oxdocx.exe');
    fs.writeFileSync(fakeBin, 'stub');
    if (process.platform !== 'win32') fs.chmodSync(fakeBin, 0o755);

    let capturedOpts = null;
    const ok = probeOxDocx({
      env: { DOCPANE_OXDOCX_BIN: fakeBin },
      platform: 'win32',
      execFileSyncFn: (bin, args, opts) => {
        capturedOpts = { bin, args, opts };
        return 'oxdocx 1.0.4\n';
      },
    });
    assert.equal(ok.available, true);
    assert.equal(ok.version, '1.0.4');
    assert.equal(ok.binary, path.resolve(fakeBin));
    assert.equal(ok.source, 'DOCPANE_OXDOCX_BIN');
    assert.deepEqual(capturedOpts.args, ['--version']);
    assert.equal(capturedOpts.opts.shell, false);
    assert.equal(capturedOpts.opts.windowsHide, true);

    const fail = probeOxDocx({
      env: { DOCPANE_OXDOCX_BIN: fakeBin },
      platform: 'win32',
      execFileSyncFn: () => {
        throw new Error('spawn ENOENT');
      },
    });
    assert.equal(fail.available, false);
    assert.match(fail.reason, /Failed to execute oxdocx --version/);

    // Caching behavior: negative probe result is cached until resetOxDocxCache() or env change
    resetOxDocxCache();
    const dynamicBin = path.join(tmp, 'appearing-later.exe');
    const envWithDynamic = { DOCPANE_OXDOCX_BIN: dynamicBin, PATH: '' };
    const cachedMiss1 = probeOxDocx({ env: envWithDynamic });
    assert.equal(cachedMiss1.available, false);
    assert.match(cachedMiss1.reason, /not found/i);

    fs.writeFileSync(dynamicBin, 'not-an-exe');
    const cachedMiss2 = probeOxDocx({ env: envWithDynamic });
    assert.equal(cachedMiss2.reason, cachedMiss1.reason, 'Repeated probe must hit cache');

    resetOxDocxCache();
    const refreshed = probeOxDocx({ env: envWithDynamic, forceRefresh: true });
    assert.equal(refreshed.available, false);
    assert.equal(refreshed.binary, path.resolve(dynamicBin), 'After cache reset probe must re-check disk');
  } finally {
    resetOxDocxCache();
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('resolveDocxEngine, resolveActiveDocxEngine, and resolveOxDocxTimeout validate options accurately', () => {
  assert.equal(resolveDocxEngine(null, {}), 'auto');
  assert.equal(resolveDocxEngine(null, { DOCPANE_DOCX_ENGINE: 'OXDOCX' }), 'oxdocx');
  assert.equal(resolveDocxEngine('libreoffice', { DOCPANE_DOCX_ENGINE: 'oxdocx' }), 'libreoffice');
  assert.equal(resolveDocxEngine(null, { DOCPANE_DOCX_ENGINE: 'invalid-value' }), 'auto');
  assert.throws(() => resolveDocxEngine('bogus', {}), err => err.code === 'INVALID_OPTION');

  assert.equal(resolveOxDocxTimeout(null, {}), 60000);
  assert.equal(resolveOxDocxTimeout(null, { DOCPANE_OXDOCX_TIMEOUT_MS: '15000' }), 15000);
  assert.equal(resolveOxDocxTimeout(12345, {}), 12345);
  assert.throws(() => resolveOxDocxTimeout(100, {}), err => err.code === 'INVALID_OPTION');

  const autoOx = resolveActiveDocxEngine({
    env: {},
    oxdocxProbe: { available: true, version: '1.0.0', binary: '/bin/oxdocx', source: 'PATH', reason: null },
    officeProbe: { backend: 'msoffice', availableBackends: ['msoffice'] },
  });
  assert.equal(autoOx.configured, 'auto');
  assert.equal(autoOx.active, 'oxdocx');

  const autoFallbackOffice = resolveActiveDocxEngine({
    env: {},
    oxdocxProbe: { available: false, version: null, binary: null, source: null, reason: 'missing' },
    officeProbe: { backend: 'msoffice', availableBackends: ['msoffice'] },
  });
  assert.equal(autoFallbackOffice.active, 'office');

  const autoFallbackLo = resolveActiveDocxEngine({
    env: {},
    oxdocxProbe: { available: false, version: null, binary: null, source: null, reason: 'missing' },
    officeProbe: { backend: 'none', availableBackends: [] },
    hasSoffice: true,
  });
  assert.equal(autoFallbackLo.active, 'libreoffice');

  const forcedOffice = resolveActiveDocxEngine({
    env: { DOCPANE_DOCX_ENGINE: 'office' },
    oxdocxProbe: { available: true, version: '1.0.0', binary: '/bin/oxdocx', source: 'PATH', reason: null },
    officeProbe: { backend: 'msoffice', availableBackends: ['msoffice'] },
  });
  assert.equal(forcedOffice.configured, 'office');
  assert.equal(forcedOffice.active, 'office');
});

test('buildOxDocxArgs passes flags safely and defends against flag and shell injection', () => {
  const args = buildOxDocxArgs('input.docx', 'output.pdf', {
    pdfA: true,
    revisions: 'markup',
    comments: 'margin',
    evalFields: true,
    pureRust: true,
    fontDir: 'fonts',
  });
  assert.deepEqual(args.slice(0, 9), [
    '--pdf-a',
    '--revisions',
    'markup',
    '--comments',
    'margin',
    '--eval-fields',
    '--pure-rust',
    '--font-dir',
    path.resolve('fonts'),
  ]);
  assert.equal(args[9], path.resolve('input.docx'));
  assert.equal(args[10], path.resolve('output.pdf'));

  // Leading-dash filenames become absolute paths and can never be parsed as CLI flags.
  const dashArgs = buildOxDocxArgs('--pdf-a.docx', '-evil.pdf', {});
  assert.ok(!dashArgs[0].startsWith('-'), 'Resolved input path must never start with "-"');
  assert.ok(!dashArgs[1].startsWith('-'), 'Resolved output path must never start with "-"');

  // Control characters / null bytes are strictly rejected.
  assert.throws(() => validateSafePath('doc\0.docx'), err => err.code === 'INVALID_PATH');
  assert.throws(() => validateSafePath('doc\nwhoami.docx'), err => err.code === 'INVALID_PATH');
  assert.throws(() => validateSafePath('   '), err => err.code === 'INVALID_PATH');

  // Invalid revision/comment modes are rejected before spawning.
  assert.throws(() => buildOxDocxArgs('a.docx', 'b.pdf', { revisions: 'markup; rm -rf /' }), err => err.code === 'INVALID_OPTION');
  assert.throws(() => buildOxDocxArgs('a.docx', 'b.pdf', { comments: 'margin && calc' }), err => err.code === 'INVALID_OPTION');

  assert.equal(hasOxDocxSpecificOptions({}), false);
  assert.equal(hasOxDocxSpecificOptions({ pdfA: true }), true);
  assert.equal(hasOxDocxSpecificOptions({ revisions: 'markup' }), true);
  assert.equal(hasOxDocxSpecificOptions({ comments: 'margin' }), true);
});

test('convertDocxWithOxDocx runs execFile with shell:false, forwards All Markup/PDF-A flags, and validates output PDF', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-ox-convert-'));
  try {
    // Filename intentionally contains shell metacharacters (&, ;, $, parentheses, backtick).
    const trickyInput = path.join(tmp, 'report & $(echo INJECTED); `id`.docx');
    fs.copyFileSync(bootstrapDocx, trickyInput);
    const outPdf = path.join(tmp, 'sub', 'out & $(whoami).pdf');

    const calls = [];
    const fakeProbe = { available: true, binary: '/fake/oxdocx', version: '1.0.0', source: 'DOCPANE_OXDOCX_BIN', reason: null };

    const res = await convertDocxWithOxDocx(trickyInput, outPdf, {
      probe: fakeProbe,
      pdfA: true,
      revisions: 'markup',
      comments: 'margin',
      evalFields: true,
      timeoutMs: 12000,
      execFileFn: (bin, args, opts, cb) => {
        calls.push({ bin, args, opts });
        const tmpTarget = args[args.length - 1];
        fs.writeFileSync(tmpTarget, Buffer.from('%PDF-1.7\n% oxdocx-stub\n%%EOF\n'));
        cb(null, '', '');
      },
    });

    assert.equal(calls.length, 1);
    assert.equal(calls[0].bin, '/fake/oxdocx');
    assert.equal(calls[0].opts.shell, false);
    assert.equal(calls[0].opts.windowsHide, true);
    assert.equal(calls[0].opts.timeout, 12000);
    assert.deepEqual(calls[0].args.slice(0, 6), ['--pdf-a', '--revisions', 'markup', '--comments', 'margin', '--eval-fields']);
    assert.equal(calls[0].args[6], path.resolve(trickyInput));

    assert.equal(res.exported, true);
    assert.equal(res.engine, 'oxdocx');
    assert.equal(res.version, '1.0.0');
    assert.equal(res.pdfPath, path.resolve(outPdf));
    assert.ok(fs.readFileSync(outPdf, 'ascii').startsWith('%PDF-'));
    assert.deepEqual(res.options, { pdfA: true, revisions: 'markup', comments: 'margin', evalFields: true });

    // Timeout handling -> OXDOCX_TIMEOUT
    await assert.rejects(
      () => convertDocxWithOxDocx(trickyInput, path.join(tmp, 'timeout.pdf'), {
        probe: fakeProbe,
        timeoutMs: 2000,
        execFileFn: (_bin, _args, _opts, cb) => {
          const err = Object.assign(new Error('Command timed out'), { killed: true, code: 'ETIMEDOUT' });
          cb(err, '', '');
        },
      }),
      err => err.code === 'OXDOCX_TIMEOUT'
    );

    // Invalid PDF output header -> OXDOCX_INVALID_OUTPUT
    await assert.rejects(
      () => convertDocxWithOxDocx(trickyInput, path.join(tmp, 'bad.pdf'), {
        probe: fakeProbe,
        execFileFn: (_bin, args, _opts, cb) => {
          fs.writeFileSync(args[args.length - 1], Buffer.from('NOT-A-PDF-HEADER'));
          cb(null, '', '');
        },
      }),
      err => err.code === 'OXDOCX_INVALID_OUTPUT'
    );

    // Process failure surfaces stderr cleanly -> OXDOCX_FAILED
    await assert.rejects(
      () => convertDocxWithOxDocx(trickyInput, path.join(tmp, 'err.pdf'), {
        probe: fakeProbe,
        execFileFn: (_bin, _args, _opts, cb) => {
          cb(new Error('exit 1'), '', 'Corrupted XML in word/document.xml');
        },
      }),
      err => err.code === 'OXDOCX_FAILED' && /word\/document\.xml/.test(err.message)
    );

    // Corrupt non-ZIP .docx rejected before launching binary
    const corruptDocx = path.join(tmp, 'corrupt.docx');
    fs.writeFileSync(corruptDocx, 'not a zip');
    await assert.rejects(
      () => convertDocxWithOxDocx(corruptDocx, path.join(tmp, 'corrupt.pdf'), { probe: fakeProbe }),
      err => err.code === 'CORRUPT'
    );

    // Non-.docx rejected
    const legacyDoc = path.join(tmp, 'legacy.doc');
    fs.writeFileSync(legacyDoc, 'legacy');
    await assert.rejects(
      () => convertDocxWithOxDocx(legacyDoc, path.join(tmp, 'legacy.pdf'), { probe: fakeProbe }),
      err => err.code === 'FORMAT'
    );
  } finally {
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('OfficeBroker falls back gracefully when oxdocx is missing and preserves live dirty edits', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-ox-broker-'));
  const prevDocPaneBin = process.env.DOCPANE_OXDOCX_BIN;
  const prevOxBin = process.env.OXDOCX_BIN;
  const prevEngine = process.env.DOCPANE_DOCX_ENGINE;
  process.env.DOCPANE_OXDOCX_BIN = path.join(tmp, 'missing-oxdocx.exe');
  delete process.env.OXDOCX_BIN;
  delete process.env.DOCPANE_DOCX_ENGINE;
  resetOxDocxCache();

  const docPath = path.join(tmp, 'draft.docx');
  fs.copyFileSync(bootstrapDocx, docPath);

  let fake = null;
  const broker = new OfficeBroker({
    dataDir: path.join(tmp, 'data'),
    watchdogMs: 0,
    clientFactory: opts => { fake = new MinimalFakeNativeClient(opts); return fake; },
  });

  try {
    const st = await broker.status();
    assert.equal(st.oxdocx.available, false);
    assert.equal(st.probe.oxdocx.available, false);
    assert.ok(['office', 'libreoffice', 'none'].includes(st.docxEngine));

    // Open document and export without oxdocx -> falls back seamlessly to live-office
    await broker.open(docPath);
    const pdf1 = path.join(tmp, 'fallback.pdf');
    const res1 = await broker.exportPdf(pdf1);
    assert.equal(res1.exported, true);
    assert.equal(res1.engine, 'live-office');
    assert.ok(fs.readFileSync(pdf1, 'utf8').startsWith('%PDF-'));

    // Live dirty edit -> auto mode still routes to live-office to preserve unsaved changes
    await broker.applyEdit({ action: 'replace_selection', text: 'Live edit' });
    const pdf2 = path.join(tmp, 'live-dirty.pdf');
    const res2 = await broker.exportPdf(pdf2);
    assert.equal(res2.exported, true);
    assert.equal(res2.engine, 'live-office');

    // Requesting OxDocx-only options when oxdocx is absent fails with clear OXDOCX_UNAVAILABLE
    await assert.rejects(
      () => broker.exportPdf({ outputPath: path.join(tmp, 'archive.pdf'), pdfA: true }),
      err => err.code === 'OXDOCX_UNAVAILABLE'
    );

    // Explicit engine="oxdocx" on non-.docx fails cleanly with UNSUPPORTED_ENGINE
    const xlsxPath = path.join(tmp, 'sheet.xlsx');
    fs.copyFileSync(path.join(fixturesDir, 'bootstrap.xlsx'), xlsxPath);
    await assert.rejects(
      () => broker.exportPdf({ filePath: xlsxPath, outputPath: path.join(tmp, 'sheet.pdf'), engine: 'oxdocx' }),
      err => err.code === 'UNSUPPORTED_ENGINE'
    );
  } finally {
    await broker.dispose();
    if (prevDocPaneBin === undefined) delete process.env.DOCPANE_OXDOCX_BIN;
    else process.env.DOCPANE_OXDOCX_BIN = prevDocPaneBin;
    if (prevOxBin === undefined) delete process.env.OXDOCX_BIN;
    else process.env.OXDOCX_BIN = prevOxBin;
    if (prevEngine === undefined) delete process.env.DOCPANE_DOCX_ENGINE;
    else process.env.DOCPANE_DOCX_ENGINE = prevEngine;
    resetOxDocxCache();
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('MCP stdio exposes OxDocx diagnostics in docpane_status and optional OxDocx flags in docpane_export_pdf', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-ox-mcp-'));
  const missingBin = path.join(tmp, 'nonexistent-oxdocx');
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [path.resolve('src/server.mjs'), `--data-dir=${tmp}`],
    cwd: process.cwd(),
    env: {
      ...process.env,
      DOCPANE_OXDOCX_BIN: missingBin,
      DOCPANE_DOCX_ENGINE: 'auto',
    },
  });
  const client = new Client({ name: 'test-oxdocx-client', version: '0.1.0' });

  try {
    await client.connect(transport);

    const { tools } = await client.listTools();
    const exportTool = tools.find(t => t.name === 'docpane_export_pdf');
    assert.ok(exportTool, 'docpane_export_pdf must exist');
    const props = exportTool.inputSchema?.properties || {};
    for (const field of ['path', 'output_path', 'engine', 'pdfA', 'revisions', 'comments', 'evalFields']) {
      assert.ok(Object.hasOwn(props, field), `docpane_export_pdf schema must expose optional "${field}"`);
    }

    const statusRes = await client.callTool({ name: 'docpane_status', arguments: {} });
    assert.ok(!statusRes.isError, 'docpane_status must succeed');
    assert.equal(statusRes.structuredContent?.oxdocx?.available, false);
    assert.equal(statusRes.structuredContent?.probe?.oxdocx?.available, false);
    assert.equal(statusRes.structuredContent?.probe?.docxEngine?.configured, 'auto');

    // Explicit engine="oxdocx" when binary is missing returns structured OXDOCX_UNAVAILABLE error
    const errCall = await client.callTool({
      name: 'docpane_export_pdf',
      arguments: {
        path: bootstrapDocx,
        output_path: path.join(tmp, 'fail.pdf'),
        engine: 'oxdocx',
        pdfA: true,
      },
    });
    assert.equal(errCall.isError, true);
    assert.equal(errCall.structuredContent?.code, 'OXDOCX_UNAVAILABLE');
  } finally {
    await client.close().catch(() => {});
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('E2E smoke test with real OxDocx binary when OXDOCX_BIN / DOCPANE_OXDOCX_BIN is provided', async (t) => {
  const realBin = (process.env.DOCPANE_OXDOCX_BIN || process.env.OXDOCX_BIN || '').trim();
  if (!realBin || !fs.existsSync(realBin)) {
    t.skip('Set OXDOCX_BIN or DOCPANE_OXDOCX_BIN to run live OxDocx E2E conversion smoke test.');
    return;
  }

  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-ox-e2e-'));
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [path.resolve('src/server.mjs'), `--data-dir=${tmp}`],
    cwd: process.cwd(),
    env: {
      ...process.env,
      DOCPANE_DOCX_ENGINE: 'auto',
    },
  });
  const client = new Client({ name: 'test-oxdocx-e2e', version: '0.1.0' });

  try {
    await client.connect(transport);

    // 1. docpane_status reports OxDocx available + version + active engine="oxdocx"
    const statusRes = await client.callTool({ name: 'docpane_status', arguments: {} });
    assert.ok(!statusRes.isError);
    assert.equal(statusRes.structuredContent?.oxdocx?.available, true);
    assert.ok(statusRes.structuredContent?.oxdocx?.version, 'OxDocx version must be reported');
    assert.equal(statusRes.structuredContent?.docxEngine, 'oxdocx');

    // 2. Direct headless PDF export on filename with shell metacharacters (shell injection safety)
    const trickyDocx = path.join(tmp, 'smoke & $(echo safe); test.docx');
    fs.copyFileSync(bootstrapDocx, trickyDocx);
    const outPdf = path.join(tmp, 'smoke-out.pdf');
    const expRes = await client.callTool({
      name: 'docpane_export_pdf',
      arguments: {
        path: trickyDocx,
        output_path: outPdf,
      },
    });
    assert.ok(!expRes.isError, `Expected success, got: ${JSON.stringify(expRes.structuredContent)}`);
    assert.equal(expRes.structuredContent?.exported, true);
    assert.equal(expRes.structuredContent?.engine, 'oxdocx');
    assert.ok(expRes.structuredContent?.bytes > 100);
    assert.equal(fs.readFileSync(outPdf).subarray(0, 5).toString('ascii'), '%PDF-');

    // 3. Export with archival PDF/A-2b + All Markup flags
    const markupPdf = path.join(tmp, 'smoke-all-markup-pdfa.pdf');
    const markupRes = await client.callTool({
      name: 'docpane_export_pdf',
      arguments: {
        path: bootstrapDocx,
        output_path: markupPdf,
        engine: 'oxdocx',
        pdfA: true,
        revisions: 'markup',
        comments: 'margin',
      },
    });
    assert.ok(!markupRes.isError, `All Markup PDF/A export failed: ${JSON.stringify(markupRes.structuredContent)}`);
    assert.equal(markupRes.structuredContent?.engine, 'oxdocx');
    assert.equal(markupRes.structuredContent?.options?.pdfA, true);
    assert.equal(markupRes.structuredContent?.options?.revisions, 'markup');
    assert.equal(markupRes.structuredContent?.options?.comments, 'margin');
    assert.equal(fs.readFileSync(markupPdf).subarray(0, 5).toString('ascii'), '%PDF-');

    // 4. DOM Preview pipeline uses OxDocx converter for .docx
    const pvRes = await client.callTool({
      name: 'docpane_ui_preview',
      arguments: { path: bootstrapDocx, wait_ms: 15000 },
    });
    assert.ok(!pvRes.isError, `Preview failed: ${JSON.stringify(pvRes.structuredContent)}`);
    assert.equal(pvRes.structuredContent?.status, 'ready');
    assert.equal(pvRes.structuredContent?.converter, 'oxdocx');
    assert.ok(pvRes.structuredContent?.pageCount >= 1);
  } finally {
    await client.close().catch(() => {});
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});
