import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { EventEmitter } from 'node:events';
import { OfficeBroker, sha256, sanitizeSessionFilename } from '../src/broker.mjs';
import { detectExtension, getFormat } from '../src/formats.mjs';

const fixturesDir = path.resolve('native/fixtures');

class FakeNativeClient extends EventEmitter {
  constructor(opts) {
    super();
    this.opts = opts;
    this.kind = opts.kind;
    this.exited = false;
    this.commands = [];
    this.dirty = false;
    this.mode = 'hidden';
    this.openFile = null;
    this.snapshotFiles = [];
    this.shownMessages = [];
    this.promptCloseChoice = 'cancel';
    this.promptSaveAsResult = { cancelled: true, path: '' };
    this.ready = Promise.resolve({ event: 'ready', pid: 1234, officePid: 5678 });
    this.closed = Promise.resolve({ code: 0, signal: null });
  }

  async command(op, ...args) {
    this.commands.push([op, ...args]);
    if (op === 'open') {
      this.openFile = Buffer.from(args[0], 'hex').toString('utf16le');
      this.dirty = false;
      const initialMode = args[2] || '';
      if (initialMode === 'popout') this.mode = 'popout';
      return {
        open: true,
        dirty: false,
        mode: this.mode,
        visible: this.mode === 'popout',
        visibleRibbonWindows: this.mode === 'popout' ? 1 : 0,
        documentTop: this.mode === 'popout' ? 185 : 0,
        windowTitle: `${path.basename(this.openFile, path.extname(this.openFile))} - Word`,
        pages: 2,
        Tables: 1,
        OMaths: 3,
      };
    }
    if (op === 'state') {
      return {
        open: Boolean(this.openFile),
        dirty: this.dirty,
        mode: this.mode,
        visible: this.mode !== 'hidden',
        visibleRibbonWindows: this.mode !== 'hidden' ? 1 : 0,
        documentTop: this.mode !== 'hidden' ? 185 : 0,
        windowTitle: this.openFile ? `${path.basename(this.openFile, path.extname(this.openFile))} - Word` : '',
        pages: 2,
      };
    }
    if (op === 'attach-screen') {
      this.mode = 'docked';
      return { attached: true, method: 'owned-overlay' };
    }
    if (op === 'resize-docked') {
      this.mode = 'docked';
      return { attached: true, method: 'anchored-resize' };
    }
    if (op === 'heartbeat') {
      if (args[0] === '0') this.mode = 'hidden';
      return { open: Boolean(this.openFile), dirty: this.dirty, mode: this.mode, visible: args[0] === '1', pages: 2 };
    }
    if (op === 'popout') {
      this.mode = 'popout';
      return {
        open: Boolean(this.openFile),
        dirty: this.dirty,
        mode: 'popout',
        visible: args[0] === '1',
        visibleRibbonWindows: args[0] === '1' ? 1 : 0,
        documentTop: args[0] === '1' ? 185 : 0,
        windowTitle: this.openFile ? `${path.basename(this.openFile, path.extname(this.openFile))} - Word` : '',
      };
    }
    if (op === 'prompt-close') {
      return { choice: this.promptCloseChoice };
    }
    if (op === 'prompt-save-as') {
      return { ...this.promptSaveAsResult };
    }
    if (op === 'show-message') {
      this.shownMessages.push({
        title: Buffer.from(args[0], 'hex').toString('utf16le'),
        body: Buffer.from(args[1], 'hex').toString('utf16le'),
        icon: args[2],
      });
      return { shown: true };
    }
    if (op === 'hide') {
      this.mode = 'hidden';
      return {};
    }
    if (op === 'read-selection') {
      return { kind: this.kind, text: 'Selected paragraph text', start: 0, end: 23 };
    }
    if (op === 'read-content') {
      return { kind: this.kind, text: 'Full document body', truncated: false };
    }
    if (op === 'edit-word-replace-selection') {
      this.dirty = true;
      return { open: true, dirty: true };
    }
    if (op === 'snapshot') {
      const target = Buffer.from(args[0], 'hex').toString('utf16le');
      const src = fs.readFileSync(this.openFile);
      fs.writeFileSync(target, Buffer.concat([src, Buffer.from('EDITED')]));
      this.snapshotFiles.push(target);
      this.openFile = target;
      return { written: true };
    }
    if (op === 'save-ack') {
      this.dirty = args[0] !== '1';
      return {};
    }
    if (op === 'export-pdf') {
      const target = Buffer.from(args[0], 'hex').toString('utf16le');
      fs.writeFileSync(target, Buffer.from('%PDF-1.7\n%%EOF\n'));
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

  attachScreen(r, vis, slotSize) { return this.command('attach-screen', r.left, r.top, r.right, r.bottom, vis ? '1' : '0', slotSize?.topInIframe ?? 0, slotSize?.bottomInIframe ?? 0); }
  resizeDocked(s, vis) { return this.command('resize-docked', s.width, s.height, s.topInIframe ?? 0, s.bottomInIframe ?? 0, vis ? '1' : '0'); }
  heartbeat(vis) { return this.command('heartbeat', vis ? '1' : '0'); }
  popout(vis) { return this.command('popout', vis ? '1' : '0'); }
  hide() { return this.command('hide'); }
  open(filePath, fmt, initialMode = '') {
    const args = [Buffer.from(filePath, 'utf16le').toString('hex'), String(fmt)];
    if (initialMode === 'popout') args.push('popout');
    return this.command('open', ...args);
  }
  promptClose(docName) { return this.command('prompt-close', Buffer.from(docName || '', 'utf16le').toString('hex')); }
  promptSaveAs(defaultPath, ext) {
    return this.command(
      'prompt-save-as',
      Buffer.from(defaultPath || '', 'utf16le').toString('hex'),
      Buffer.from(ext || '', 'utf16le').toString('hex')
    );
  }
  showMessage(title, body, icon = 'error') {
    return this.command(
      'show-message',
      Buffer.from(title || '', 'utf16le').toString('hex'),
      Buffer.from(body || '', 'utf16le').toString('hex'),
      String(icon || 'error')
    );
  }
  recoverAndStop() { this.exited = true; }
  async stop() { this.exited = true; return this.closed; }
}

test('formats helper recognises supported document extensions', () => {
  assert.equal(detectExtension('report.DOCX'), 'docx');
  assert.equal(detectExtension('legacy.doc'), 'doc');
  assert.equal(detectExtension('sheet.xlsx'), 'xlsx');
  assert.equal(detectExtension('deck.pptx'), 'pptx');
  assert.equal(detectExtension('notes.txt'), null);
  assert.equal(getFormat('a.xlsx').kind, 'excel');
});

test('broker opens, docks via owned overlay, detects external SHA-256 conflict, saves atomically, and exports PDF', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-test-'));
  const docPath = path.join(tmp, 'sample.docx');
  fs.copyFileSync(path.join(fixturesDir, 'bootstrap.docx'), docPath);
  const originalSha = sha256(fs.readFileSync(docPath));

  const broker = new OfficeBroker({
    dataDir: path.join(tmp, 'data'),
    watchdogMs: 0,
    clientFactory: opts => new FakeNativeClient(opts),
  });

  try {
    const opened = await broker.open(docPath);
    assert.equal(opened.open, true);
    assert.equal(opened.kind, 'word');
    assert.equal(opened.dirty, false);

    const synced = await broker.syncBounds({
      screenRect: { left: 800, top: 100, right: 1600, bottom: 900 },
      slotSize: { width: 800, height: 800, topInIframe: 0, bottomInIframe: 28 },
      visible: true,
    });
    assert.equal(synced.attachResult.method, 'owned-overlay');

    // Splitter drag outside iframe: screenRect is null, broker uses anchored resize-docked.
    const resized = await broker.syncBounds({
      screenRect: null,
      slotSize: { width: 620, height: 800, topInIframe: 0, bottomInIframe: 28 },
      visible: true,
    });
    assert.equal(resized.attachResult.method, 'anchored-resize');

    // Switching tab/chat sends heartbeat(visible=false) and hides overlay immediately.
    const hidden = await broker.heartbeat({ visible: false });
    assert.equal(hidden.displayMode, 'hidden');

    const sel = await broker.readSelection();
    assert.equal(sel.text, 'Selected paragraph text');

    const edited = await broker.applyEdit({ action: 'replace_selection', text: 'Updated paragraph' });
    assert.equal(edited.ok, true);
    assert.equal(edited.state.dirty, true);

    fs.writeFileSync(docPath, Buffer.concat([fs.readFileSync(docPath), Buffer.from('EXT')]));
    await assert.rejects(() => broker.save({}), err => err.code === 'CONFLICT');

    const copyPath = path.join(tmp, 'sample-copy.docx');
    const savedCopy = await broker.save({ saveAsPath: copyPath });
    assert.equal(savedCopy.saved, true);
    assert.equal(fs.existsSync(copyPath), true);
    assert.notEqual(savedCopy.sha256, originalSha);

    const pdfRes = await broker.exportPdf();
    assert.equal(pdfRes.exported, true);
    assert.equal(fs.existsSync(pdfRes.pdfPath), true);
    assert.ok(fs.readFileSync(pdfRes.pdfPath, 'utf8').startsWith('%PDF-'));

    const closed = await broker.close({});
    assert.equal(closed.closed, true);
  } finally {
    await broker.dispose();
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('broker refuses to silently discard unsaved changes on close', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-close-'));
  const docPath = path.join(tmp, 'dirty.docx');
  fs.copyFileSync(path.join(fixturesDir, 'bootstrap.docx'), docPath);

  const broker = new OfficeBroker({
    dataDir: path.join(tmp, 'data'),
    watchdogMs: 0,
    clientFactory: opts => new FakeNativeClient(opts),
  });

  try {
    await broker.open(docPath);
    await broker.applyEdit({ action: 'replace_selection', text: 'Unsaved' });
    const ask = await broker.close({ discard: false });
    assert.equal(ask.closed, false);
    assert.equal(ask.needsConfirmation, true);

    const forced = await broker.close({ discard: true });
    assert.equal(forced.closed, true);
  } finally {
    await broker.dispose();
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('broker adapts default displayMode for CLI clients (popout) vs silent GUI background opens (hidden)', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-cli-'));
  const docPath = path.join(tmp, 'note.docx');
  fs.copyFileSync(path.join(fixturesDir, 'bootstrap.docx'), docPath);

  const guiBroker = new OfficeBroker({
    dataDir: path.join(tmp, 'gui'),
    watchdogMs: 0,
    clientFactory: opts => new FakeNativeClient(opts),
  });
  const cliBroker = new OfficeBroker({
    dataDir: path.join(tmp, 'cli'),
    watchdogMs: 0,
    clientFactory: opts => new FakeNativeClient(opts),
  });
  cliBroker.setClientSupportsUi(false);

  try {
    // GUI host without active UI heartbeat opens silently in hidden mode (never interrupts user).
    const guiBg = await guiBroker.open(docPath);
    assert.equal(guiBg.displayMode, 'hidden');

    // Inline card click with fallbackPopout opens natively in popout when side pane is closed.
    const cardPop = await guiBroker.open(docPath, { displayMode: 'docked', fromUi: false, fallbackPopout: true });
    assert.equal(cardPop.displayMode, 'popout');

    // GUI host initiated from interactive UI explicitly docking brings it back into the side pane.
    const guiUi = await guiBroker.open(docPath, { displayMode: 'docked', fromUi: true });
    assert.equal(guiUi.displayMode, 'docked');

    // Headless CLI client defaults to popout desktop window.
    const cliOpen = await cliBroker.open(docPath);
    assert.equal(cliOpen.displayMode, 'popout');
  } finally {
    await guiBroker.dispose();
    await cliBroker.dispose();
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('popout uses real sanitized filename (never input.docx) and preserves real name across snapshots', async () => {
  assert.equal(sanitizeSessionFilename('Научный отчет (Тест 2026).docx', 'docx', 80), 'Научный отчет (Тест 2026).docx');
  assert.equal(sanitizeSessionFilename('CON.docx', 'docx', 80), 'document.docx');
  const trimmed = sanitizeSessionFilename('Очень_длинное_название_'.repeat(15) + '.docx', 'docx', 180);
  assert.ok(trimmed.endsWith('.docx'));
  assert.ok(180 + 1 + trimmed.length <= 226);

  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-name-'));
  const docPath = path.join(tmp, 'Научный отчет (Тест 2026).docx');
  fs.copyFileSync(path.join(fixturesDir, 'bootstrap.docx'), docPath);

  let fake = null;
  const broker = new OfficeBroker({
    dataDir: path.join(tmp, 'data'),
    watchdogMs: 0,
    clientFactory: opts => { fake = new FakeNativeClient(opts); return fake; },
  });

  try {
    const opened = await broker.open(docPath, { displayMode: 'popout' });
    assert.equal(opened.displayMode, 'popout');
    assert.equal(opened.stats.mode, 'popout');
    assert.equal(opened.stats.visibleRibbonWindows, 1);
    assert.ok(opened.stats.documentTop > 80);
    assert.equal(path.basename(fake.openFile), 'Научный отчет (Тест 2026).docx');
    assert.ok(opened.stats.windowTitle.includes('Научный отчет (Тест 2026)'));
    assert.ok(!opened.stats.windowTitle.toLowerCase().startsWith('input'));

    await broker.applyEdit({ action: 'replace_selection', text: 'Глава 1' });
    await broker.save({});
    assert.equal(path.basename(fake.snapshotFiles.at(-1)), 'Научный отчет (Тест 2026).docx');

    const copyPath = path.join(tmp, 'Финал (2026).docx');
    await broker.save({ saveAsPath: copyPath });
    assert.equal(path.basename(fake.snapshotFiles.at(-1)), 'Финал (2026).docx');
  } finally {
    await broker.dispose();
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('popout handles native close_requested (clean, cancel, discard, save, conflict) and save_requested (Save + SaveAs)', async () => {
  const waitUntil = async (fn, ms = 3000) => {
    const end = Date.now() + ms;
    while (Date.now() < end) {
      if (await fn()) return true;
      await new Promise(r => setTimeout(r, 20));
    }
    return false;
  };

  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-events-'));
  const docPath = path.join(tmp, 'Отчет (Тест).docx');
  fs.copyFileSync(path.join(fixturesDir, 'bootstrap.docx'), docPath);

  let fake = null;
  const broker = new OfficeBroker({
    dataDir: path.join(tmp, 'data'),
    watchdogMs: 0,
    clientFactory: opts => { fake = new FakeNativeClient(opts); return fake; },
  });

  try {
    // 1. Clean close_requested closes immediately without dialog
    await broker.open(docPath, { displayMode: 'popout' });
    fake.emit('event', { event: 'close_requested' });
    assert.ok(await waitUntil(async () => !(await broker.status()).open), 'Clean close_requested must close session');
    assert.equal(fake.exited, true, 'Idle native host must stop after close');

    // 2. Dirty close_requested -> cancel keeps document open
    await broker.open(docPath, { displayMode: 'popout' });
    await broker.applyEdit({ action: 'replace_selection', text: 'Правка 1' });
    fake.promptCloseChoice = 'cancel';
    fake.emit('event', { event: 'close_requested' });
    await new Promise(r => setTimeout(r, 80));
    assert.equal((await broker.status()).open, true);
    assert.equal((await broker.status()).dirty, true);

    // 3. Dirty close_requested -> discard closes without modifying disk file
    const shaBeforeDiscard = sha256(fs.readFileSync(docPath));
    fake.promptCloseChoice = 'discard';
    fake.emit('event', { event: 'close_requested' });
    assert.ok(await waitUntil(async () => !(await broker.status()).open), 'Discard close_requested must close session');
    assert.equal(sha256(fs.readFileSync(docPath)), shaBeforeDiscard);

    // 4. Dirty close_requested -> save commits atomically and closes
    await broker.open(docPath, { displayMode: 'popout' });
    await broker.applyEdit({ action: 'replace_selection', text: 'Правка 2' });
    fake.promptCloseChoice = 'save';
    fake.emit('event', { event: 'close_requested' });
    assert.ok(await waitUntil(async () => !(await broker.status()).open), 'Save+close must finish cleanly');
    assert.notEqual(sha256(fs.readFileSync(docPath)), shaBeforeDiscard);

    // 5. save_requested with saveAs=true opens promptSaveAs and writes new copy; conflict shows OS error dialog
    await broker.open(docPath, { displayMode: 'popout' });
    await broker.applyEdit({ action: 'replace_selection', text: 'Правка 3' });
    const saveAsTarget = path.join(tmp, 'Копия (SaveAs).docx');
    fake.promptSaveAsResult = { cancelled: false, path: saveAsTarget };
    fake.emit('event', { event: 'save_requested', saveAs: true });
    assert.ok(await waitUntil(() => fs.existsSync(saveAsTarget)), 'save_requested(saveAs=true) must save to chosen path');
    assert.equal((await broker.status()).dirty, false);
    assert.equal((await broker.status()).name, 'Копия (SaveAs).docx');

    // External conflict on Ctrl+S -> native error MessageBox, document stays open
    await broker.applyEdit({ action: 'replace_selection', text: 'Правка 4' });
    fs.writeFileSync(saveAsTarget, Buffer.concat([fs.readFileSync(saveAsTarget), Buffer.from('EXTERNAL')]));
    fake.emit('event', { event: 'save_requested', saveAs: false });
    assert.ok(await waitUntil(() => fake.shownMessages.length > 0), 'Save failure must show native error dialog');
    assert.equal(fake.shownMessages[0].icon, 'error');
    assert.equal((await broker.status()).open, true);
  } finally {
    await broker.dispose();
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});
