#!/usr/bin/env node
/**
 * docpane-mcp: macOS Microsoft Office host via built-in JXA (osascript -l JavaScript).
 *
 * Implements the exact same tab-delimited stdin / JSON-lines stdout protocol as
 * native/office-host.cpp (Windows) and native/libreoffice-host.py (Linux/macOS/Windows).
 *
 * Security:
 * - Zero shell interpolation: all arguments are passed via osascript argv to `run(argv)`.
 * - Zero third-party dependencies or compilation required on macOS.
 * - Operates only on existing user-installed Microsoft Word / Excel / PowerPoint apps.
 *
 * License: Apache-2.0
 */

import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import cp from 'node:child_process';
import readline from 'node:readline';

const APP_BUNDLES = {
  word: ['Microsoft Word.app'],
  excel: ['Microsoft Excel.app'],
  powerpoint: ['Microsoft PowerPoint.app'],
};

const APP_NAMES = {
  word: 'Microsoft Word',
  excel: 'Microsoft Excel',
  powerpoint: 'Microsoft PowerPoint',
};

function findMacApp(kind) {
  const roots = ['/Applications', path.join(os.homedir(), 'Applications')];
  for (const root of roots) {
    for (const bundle of APP_BUNDLES[kind] || []) {
      const full = path.join(root, bundle);
      if (fs.existsSync(full)) return full;
    }
  }
  return '';
}

function probeMacOffice() {
  if (process.platform !== 'darwin') {
    return { probe: true, backend: 'macos-office', platform: process.platform, word: '', excel: '', powerpoint: '' };
  }
  return {
    probe: true,
    backend: 'macos-office',
    platform: 'darwin',
    word: findMacApp('word'),
    excel: findMacApp('excel'),
    powerpoint: findMacApp('powerpoint'),
  };
}

if (process.argv.includes('--probe')) {
  process.stdout.write(JSON.stringify(probeMacOffice()) + '\n');
  process.exit(0);
}

function unhexUtf16(hexStr) {
  if (!hexStr) return '';
  if (hexStr.length % 4 !== 0 || hexStr.length > 2_000_000) {
    throw new Error('Invalid UTF-16LE hex payload');
  }
  const text = Buffer.from(hexStr, 'hex').toString('utf16le');
  if (text.includes('\u0000')) throw new Error('NUL character in UTF-16 payload');
  return text;
}

function isPathInside(candidate, root) {
  const rel = path.relative(path.resolve(root), path.resolve(candidate));
  return Boolean(rel) && !rel.startsWith('..') && !path.isAbsolute(rel);
}

function runJxa(scriptSource, argv = [], timeoutMs = 25000) {
  const res = cp.spawnSync('osascript', ['-l', 'JavaScript', '-e', scriptSource, '--', ...argv.map(String)], {
    encoding: 'utf8',
    timeout: timeoutMs,
  });
  if (res.error) throw res.error;
  if (res.status !== 0) {
    const msg = (res.stderr || res.stdout || `osascript exited with code ${res.status}`).trim();
    throw new Error(msg);
  }
  const out = (res.stdout || '').trim();
  if (!out) return {};
  try {
    return JSON.parse(out);
  } catch {
    return { raw: out };
  }
}

class MacOfficeHost {
  constructor(kind, sessionRoot, filesRoot) {
    this.kind = kind;
    this.appName = APP_NAMES[kind];
    this.sessionRoot = path.resolve(sessionRoot);
    this.filesRoot = path.resolve(filesRoot);
    this.logPath = path.join(this.sessionRoot, 'office-host.jsonl');
    this.activeFile = null;
    this.docName = '';
    this.mode = 'hidden';
    this.visible = false;
    this.dirty = false;
    this.lastRect = null;
    this.stopping = false;
  }

  emit(obj) {
    const line = JSON.stringify(obj) + '\n';
    process.stdout.write(line);
    try { fs.appendFileSync(this.logPath, line); } catch {}
  }

  emitEvent(name, extra = {}) {
    this.emit({ event: name, ...extra });
  }

  scopedPath(hexPath) {
    const p = path.resolve(unhexUtf16(hexPath));
    if (!isPathInside(p, this.filesRoot)) {
      throw new Error('Path outside the editor session root');
    }
    return p;
  }

  fastStats() {
    if (!this.activeFile) return { open: false };
    return {
      open: true,
      dirty: this.dirty,
      officePid: 0,
      mode: this.mode,
      visible: this.visible,
      backend: 'macos-office',
    };
  }

  openDocument(filePath) {
    if (this.activeFile) throw new Error('Close the active document first');
    const res = runJxa(`
      function run(argv) {
        var appName = argv[0], kind = argv[1], filePath = argv[2];
        var app = Application(appName);
        app.includeStandardAdditions = true;
        var fileObj = Path(filePath);
        if (kind === "word") {
          var doc = app.open(fileObj, { readOnly: false });
          return JSON.stringify({ open: true, name: doc.name(), pages: 1, Paragraphs: doc.paragraphs.length, Tables: doc.tables.length, dirty: false });
        } else if (kind === "excel") {
          var wb = app.open(fileObj);
          var names = [];
          for (var i = 0; i < wb.worksheets.length; i++) names.push(wb.worksheets[i].name());
          return JSON.stringify({ open: true, name: wb.name(), sheets: names.length, sheetNames: names, activeSheet: wb.activeSheet.name(), dirty: false });
        } else {
          var pres = app.open(fileObj);
          return JSON.stringify({ open: true, name: pres.name(), slides: pres.slides.length, dirty: false });
        }
      }
    `, [this.appName, this.kind, filePath]);
    this.activeFile = filePath;
    this.docName = res.name || path.basename(filePath);
    this.dirty = false;
    this.mode = 'popout';
    this.visible = true;
    this.emitEvent('document_opened', { backend: 'macos-office', name: this.docName });
    return { ...this.fastStats(), ...res };
  }

  setWindowBounds(rect, visible) {
    this.visible = Boolean(visible);
    if (rect) this.lastRect = rect;
    try {
      runJxa(`
        function run(argv) {
          var appName = argv[0], vis = argv[1] === "1";
          var hasRect = argv[2] === "1";
          var l = parseInt(argv[3], 10), t = parseInt(argv[4], 10), r = parseInt(argv[5], 10), b = parseInt(argv[6], 10);
          var se = Application("System Events");
          var procs = se.processes.whose({ name: appName });
          if (procs.length > 0) procs[0].visible = vis;
          if (vis && hasRect) {
            var app = Application(appName);
            if (app.windows.length > 0) {
              app.windows[0].bounds = { x: l, y: t, width: Math.max(200, r - l), height: Math.max(200, b - t) };
            }
          }
          return JSON.stringify({ ok: true });
        }
      `, [
        this.appName,
        visible ? '1' : '0',
        rect ? '1' : '0',
        rect ? rect.left : 0,
        rect ? rect.top : 0,
        rect ? rect.right : 0,
        rect ? rect.bottom : 0,
      ]);
    } catch {}
  }

  state() {
    if (!this.activeFile) return { open: false };
    try {
      const res = runJxa(`
        function run(argv) {
          var appName = argv[0], kind = argv[1];
          var app = Application(appName);
          if (kind === "word") {
            var doc = app.activeDocument;
            return JSON.stringify({ dirty: !doc.saved(), Paragraphs: doc.paragraphs.length, Tables: doc.tables.length, pages: 1 });
          } else if (kind === "excel") {
            var wb = app.activeWorkbook;
            var names = [];
            for (var i = 0; i < wb.worksheets.length; i++) names.push(wb.worksheets[i].name());
            return JSON.stringify({ dirty: !wb.saved(), sheets: names.length, sheetNames: names, activeSheet: wb.activeSheet.name() });
          } else {
            var pres = app.activePresentation;
            return JSON.stringify({ dirty: !pres.saved(), slides: pres.slides.length });
          }
        }
      `, [this.appName, this.kind]);
      this.dirty = Boolean(res.dirty);
      return { ...this.fastStats(), ...res };
    } catch {
      return this.fastStats();
    }
  }

  readSelection() {
    if (!this.activeFile) return { open: false, text: '' };
    return runJxa(`
      function run(argv) {
        var appName = argv[0], kind = argv[1];
        var app = Application(appName);
        if (kind === "word") {
          var txt = String(app.selection.content() || "");
          return JSON.stringify({ kind: "word", start: 0, end: txt.length, text: txt });
        } else if (kind === "excel") {
          var sheet = app.activeSheet;
          var sel = app.selection;
          var addr = "";
          var txt = "";
          try {
            addr = String(sel.getAddress() || "");
            var val = sel.value();
            if (Array.isArray(val)) {
              txt = val.slice(0, 50).map(function(row) {
                return (Array.isArray(row) ? row : [row]).slice(0, 20).map(function(c) { return c == null ? "" : String(c); }).join("\\t");
              }).join("\\n");
            } else if (val != null) {
              txt = String(val);
            }
          } catch (e) {}
          return JSON.stringify({ kind: "excel", sheet: sheet.name(), address: addr, text: txt });
        } else {
          var txt = "";
          var slide = 1;
          try {
            var sel = app.activeWindow.selection;
            try { slide = sel.slideRange.slideIndex(); } catch (e) {}
            try { txt = String(sel.textRange.content() || ""); } catch (e) {}
          } catch (e) {}
          return JSON.stringify({ kind: "powerpoint", slide: slide, text: txt });
        }
      }
    `, [this.appName, this.kind]);
  }

  readContent(maxChars) {
    if (!this.activeFile) return { open: false };
    return runJxa(`
      function run(argv) {
        var appName = argv[0], kind = argv[1], maxC = Math.max(256, Math.min(200000, parseInt(argv[2], 10) || 40000));
        var app = Application(appName);
        if (kind === "word") {
          var txt = String(app.activeDocument.textObject.content() || "");
          var trunc = txt.length > maxC;
          if (trunc) txt = txt.slice(0, maxC);
          return JSON.stringify({ kind: "word", truncated: trunc, text: txt });
        } else if (kind === "excel") {
          var sheet = app.activeSheet;
          var used = sheet.usedRange;
          var val = used.value();
          var rawRows = Array.isArray(val) ? (Array.isArray(val[0]) ? val : [val]) : [[val]];
          var rows = rawRows.slice(0, 100).map(function(r) {
            return r.slice(0, 26).map(function(c) { return c == null ? "" : String(c); });
          });
          return JSON.stringify({
            kind: "excel",
            sheet: sheet.name(),
            address: String(used.getAddress() || ""),
            startRow: used.firstRowIndex(),
            startCol: used.firstColumnIndex(),
            totalRows: rawRows.length,
            totalCols: rawRows[0] ? rawRows[0].length : 0,
            truncated: rawRows.length > 100,
            rows: rows
          });
        } else {
          var pres = app.activePresentation;
          var slides = [];
          for (var i = 0; i < pres.slides.length; i++) {
            var s = pres.slides[i];
            var parts = [];
            for (var j = 0; j < s.shapes.length; j++) {
              try {
                if (s.shapes[j].hasTextFrame()) {
                  var t = String(s.shapes[j].textFrame.textRange.content() || "").trim();
                  if (t) parts.push(t);
                }
              } catch (e) {}
            }
            slides.push({ index: i + 1, text: parts.join("\\n") });
          }
          return JSON.stringify({ kind: "powerpoint", slides: slides });
        }
      }
    `, [this.appName, this.kind, maxChars]);
  }

  handleCommand(args) {
    if (args.length < 2) throw new Error('Invalid command');
    const op = args[1];

    if (op === 'open' && (args.length === 4 || args.length === 5)) {
      return this.openDocument(this.scopedPath(args[2]));
    }
    if (op === 'state' && args.length === 2) {
      return this.state();
    }
    if (op === 'attach-screen' && (args.length === 7 || args.length === 9)) {
      const rect = { left: +args[2], top: +args[3], right: +args[4], bottom: +args[5] };
      const vis = args[6] === '1';
      this.mode = vis ? 'docked' : 'hidden';
      this.setWindowBounds(rect, vis);
      return { attached: true, method: 'macos-jxa-bounds' };
    }
    if (op === 'resize-docked' && args.length === 7) {
      const w = +args[2], h = +args[3], vis = args[6] === '1';
      if (!this.lastRect) return { attached: false, method: 'anchored-resize' };
      const rect = { left: this.lastRect.right - w, top: this.lastRect.top, right: this.lastRect.right, bottom: this.lastRect.top + h };
      this.mode = vis ? 'docked' : 'hidden';
      this.setWindowBounds(rect, vis);
      return { attached: true, method: 'anchored-resize' };
    }
    if (op === 'heartbeat' && args.length === 3) {
      const vis = args[2] === '1';
      if (!vis && this.mode === 'docked') this.setWindowBounds(null, false);
      return this.fastStats();
    }
    if (op === 'popout' && args.length === 3) {
      const vis = args[2] === '1';
      this.mode = 'popout';
      this.setWindowBounds(vis ? { left: 120, top: 80, right: 1320, bottom: 900 } : null, vis);
      return { mode: 'popout' };
    }
    if (op === 'hide' && args.length === 2) {
      this.mode = 'hidden';
      this.setWindowBounds(null, false);
      return {};
    }
    if (op === 'read-selection' && args.length === 2) return this.readSelection();
    if (op === 'read-content' && args.length === 3) return this.readContent(parseInt(args[2], 10));

    if (op === 'edit-word-replace-selection' && args.length === 3 && this.kind === 'word') {
      runJxa(`function run(a){ var app = Application("Microsoft Word"); app.selection.content = a[0]; return "{}"; }`, [unhexUtf16(args[2])]);
      this.dirty = true;
      return this.fastStats();
    }
    if (op === 'edit-word-insert-after' && args.length === 3 && this.kind === 'word') {
      runJxa(`function run(a){ var app = Application("Microsoft Word"); var doc = app.activeDocument; doc.insertText({ text: a[0], at: doc.textObject.endOfContent }); return "{}"; }`, [unhexUtf16(args[2])]);
      this.dirty = true;
      return this.fastStats();
    }
    if (op === 'edit-word-find-replace' && args.length === 5 && this.kind === 'word') {
      const res = runJxa(`
        function run(a){
          var app = Application("Microsoft Word");
          var find = app.activeDocument.textObject.findObject;
          var ok = find.executeFind({ findText: a[0], replaceWith: a[1], replace: a[2] === "1" ? "replace all" : "replace one" });
          return JSON.stringify({ replaced: Boolean(ok), dirty: true });
        }
      `, [unhexUtf16(args[2]), unhexUtf16(args[3]), args[4]]);
      this.dirty = true;
      return res;
    }
    if (op === 'edit-excel-set-cell' && args.length === 5 && this.kind === 'excel') {
      runJxa(`
        function run(a){
          var app = Application("Microsoft Excel");
          var sheet = a[0] ? app.activeWorkbook.worksheets.byName(a[0]) : app.activeSheet;
          var cell = sheet.ranges.byName(a[1]);
          if (a[2].indexOf("=") === 0) cell.formula = a[2];
          else cell.value = a[2];
          return "{}";
        }
      `, [unhexUtf16(args[2]), unhexUtf16(args[3]), unhexUtf16(args[4])]);
      this.dirty = true;
      return this.fastStats();
    }
    if (op === 'edit-ppt-replace-text' && args.length === 5 && this.kind === 'powerpoint') {
      const res = runJxa(`
        function run(a){
          var app = Application("Microsoft PowerPoint");
          var slide = app.activePresentation.slides[parseInt(a[0], 10) - 1];
          var find = a[1], repl = a[2], count = 0;
          for (var i = 0; i < slide.shapes.length; i++) {
            try {
              if (!slide.shapes[i].hasTextFrame()) continue;
              var tr = slide.shapes[i].textFrame.textRange;
              var cur = String(tr.content() || "");
              if (find && cur.indexOf(find) !== -1) {
                var next = cur.split(find).join(repl);
                count += cur.split(find).length - 1;
                tr.content = next;
              }
            } catch (e) {}
          }
          return JSON.stringify({ replacedCount: count, dirty: count > 0 });
        }
      `, [args[2], unhexUtf16(args[3]), unhexUtf16(args[4])]);
      if (res.replacedCount > 0) this.dirty = true;
      return res;
    }
    if (op === 'edit-ppt-add-textbox' && args.length === 4 && this.kind === 'powerpoint') {
      runJxa(`
        function run(a){
          var app = Application("Microsoft PowerPoint");
          var slide = app.activePresentation.slides[parseInt(a[0], 10) - 1];
          var shape = app.make({ new: "text box", at: slide, withProperties: { leftPosition: 40, topPosition: 40, width: 520, height: 60 } });
          shape.textFrame.textRange.content = a[1];
          return "{}";
        }
      `, [args[2], unhexUtf16(args[3])]);
      this.dirty = true;
      return this.fastStats();
    }
    if (op === 'snapshot' && args.length === 4) {
      const target = this.scopedPath(args[2]);
      const keepDirty = args[3] === '1';
      runJxa(`
        function run(a){
          var appName = a[0], kind = a[1], outPath = a[2];
          var app = Application(appName);
          if (kind === "word") app.activeDocument.saveAs({ fileName: outPath });
          else if (kind === "excel") app.activeWorkbook.saveWorkbookAs({ filename: outPath, overwrite: true });
          else app.activePresentation.save({ in: outPath });
          return "{}";
        }
      `, [this.appName, this.kind, target]);
      this.dirty = keepDirty;
      return { written: true };
    }
    if (op === 'save-ack' && args.length === 3) {
      this.dirty = args[2] !== '1';
      return {};
    }
    if (op === 'export-pdf' && args.length === 3) {
      const target = this.scopedPath(args[2]);
      runJxa(`
        function run(a){
          var appName = a[0], kind = a[1], outPath = a[2];
          var app = Application(appName);
          if (kind === "word") app.activeDocument.saveAs({ fileName: outPath, fileFormat: "format PDF" });
          else if (kind === "excel") app.activeWorkbook.saveWorkbookAs({ filename: outPath, fileFormat: "PDF file format", overwrite: true });
          else app.activePresentation.save({ in: outPath, as: "save as PDF" });
          return "{}";
        }
      `, [this.appName, this.kind, target]);
      return { exported: true };
    }
    if (op === 'screenshot' && (args.length === 3 || args.length === 4)) {
      const target = this.scopedPath(args[2]);
      const area = args[3] || 'window';
      const winInfo = runJxa(`
        ObjC.import("CoreGraphics");
        function run(a){
          var owner = a[0];
          var list = ObjC.deepUnwrap($.CGWindowListCopyWindowInfo($.kCGWindowListOptionOnScreenOnly, $.kCGNullWindowID)) || [];
          for (var i = 0; i < list.length; i++) {
            var w = list[i];
            if (w.kCGWindowOwnerName === owner && w.kCGWindowLayer === 0 && w.kCGWindowBounds && w.kCGWindowBounds.Width > 100) {
              return JSON.stringify({ id: w.kCGWindowNumber, width: w.kCGWindowBounds.Width, height: w.kCGWindowBounds.Height });
            }
          }
          return JSON.stringify({ id: 0, width: 0, height: 0 });
        }
      `, [this.appName]);
      const scArgs = winInfo.id ? ['-l', String(winInfo.id), '-x', '-o', target] : ['-x', target];
      const sc = cp.spawnSync('screencapture', scArgs, { encoding: 'utf8', timeout: 15000 });
      if (sc.status !== 0 || !fs.existsSync(target)) {
        throw new Error((sc.stderr || 'macOS screencapture failed (grant Screen Recording permission if needed)').trim());
      }
      return { captured: true, width: winInfo.width || 0, height: winInfo.height || 0, area, backend: 'macos-office' };
    }
    if (op === 'agent-overlay' && args.length === 7) {
      return { active: args[2] === '1' };
    }
    if (op === 'navigate' && args.length === 5) {
      const target = args[2], arg1 = unhexUtf16(args[3]), arg2 = unhexUtf16(args[4]);
      return runJxa(`
        function run(a){
          var appName = a[0], kind = a[1], target = a[2], a1 = a[3], a2 = a[4];
          var app = Application(appName);
          if (kind === "word") {
            if (target === "find") {
              var ok = app.selection.findObject.executeFind({ findText: a1 });
              return JSON.stringify({ navigated: Boolean(ok), found: Boolean(ok), kind: "word", target: "find" });
            }
            if (target === "paragraph") {
              var p = app.activeDocument.paragraphs[Math.max(0, parseInt(a1, 10) - 1)];
              p.textObject.select();
              return JSON.stringify({ navigated: true, kind: "word", target: "paragraph", paragraph: parseInt(a1, 10) });
            }
            return JSON.stringify({ navigated: true, kind: "word", target: target, page: parseInt(a1, 10) || 1 });
          } else if (kind === "excel") {
            if (target === "sheet") {
              app.activeWorkbook.worksheets.byName(a1).activateObject();
              return JSON.stringify({ navigated: true, kind: "excel", target: "sheet", sheet: a1 });
            }
            var sheet = a1 ? app.activeWorkbook.worksheets.byName(a1) : app.activeSheet;
            sheet.activateObject();
            sheet.ranges.byName(a2).select();
            return JSON.stringify({ navigated: true, kind: "excel", target: "cell", sheet: sheet.name(), address: a2 });
          } else {
            var idx = Math.max(1, parseInt(a1, 10) || 1);
            app.activeWindow.view.goToSlide({ number: idx });
            return JSON.stringify({ navigated: true, kind: "powerpoint", target: "slide", slide: idx });
          }
        }
      `, [this.appName, this.kind, target, arg1, arg2]);
    }
    if (op === 'edit-word-track-changes' && args.length === 3 && this.kind === 'word') {
      const enabled = args[2] === '1';
      runJxa(`function run(a){ var app = Application("Microsoft Word"); app.activeDocument.trackRevisions = (a[0] === "1"); return "{}"; }`, [args[2]]);
      return { trackChanges: enabled };
    }
    if (op === 'edit-word-add-comment' && args.length === 4 && this.kind === 'word') {
      runJxa(`
        function run(a){
          var app = Application("Microsoft Word");
          var doc = app.activeDocument;
          if (a[0]) app.selection.findObject.executeFind({ findText: a[0] });
          app.make({ new: "word comment", at: doc, withProperties: { range: app.selection.textObject, commentText: a[1] } });
          return "{}";
        }
      `, [unhexUtf16(args[2]), unhexUtf16(args[3])]);
      this.dirty = true;
      return { commentAdded: true, dirty: true };
    }
    if (op === 'edit-excel-set-range' && args.length === 5 && this.kind === 'excel') {
      const sheetName = unhexUtf16(args[2]);
      const startCell = unhexUtf16(args[3]);
      const grid = unhexUtf16(args[4]).split('\x1e').map(r => r.split('\x1f'));
      const res = runJxa(`
        function run(a){
          var app = Application("Microsoft Excel");
          var sheet = a[0] ? app.activeWorkbook.worksheets.byName(a[0]) : app.activeSheet;
          var anchor = sheet.ranges.byName(a[1]);
          var r0 = anchor.firstRowIndex(), c0 = anchor.firstColumnIndex();
          var rows = JSON.parse(a[2]);
          var n = 0;
          for (var r = 0; r < rows.length; r++) {
            for (var c = 0; c < rows[r].length; c++) {
              var cell = sheet.rows[r0 + r - 1].cells[c0 + c - 1];
              var v = rows[r][c];
              if (v.indexOf("=") === 0) cell.formula = v; else cell.value = v;
              n++;
            }
          }
          return JSON.stringify({ writtenCells: n, dirty: true });
        }
      `, [sheetName, startCell, JSON.stringify(grid)]);
      this.dirty = true;
      return res;
    }
    if (op === 'close' && args.length === 3) {
      const discard = args[2] === 'discard';
      if (this.activeFile && !discard && this.dirty) throw new Error('Unsaved changes: close refused');
      if (this.activeFile) {
        try {
          runJxa(`
            function run(a){
              var app = Application(a[0]);
              if (a[1] === "word") app.activeDocument.close({ saving: "no" });
              else if (a[1] === "excel") app.activeWorkbook.close({ saving: "no" });
              else app.activePresentation.close({ saving: "no" });
              return "{}";
            }
          `, [this.appName, this.kind]);
        } catch {}
      }
      this.activeFile = null;
      this.dirty = false;
      this.mode = 'hidden';
      this.visible = false;
      return {};
    }
    if (op === 'quit' && args.length === 2) {
      if (this.activeFile && this.dirty) throw new Error('Unsaved document: quit refused');
      if (this.activeFile) this.handleCommand([args[0], 'close', 'discard']);
      this.stopping = true;
      return {};
    }
    throw new Error(`Unknown native host command: ${op}`);
  }

  run() {
    this.emitEvent('ready', { pid: process.pid, officePid: 0, backend: 'macos-office' });
    const rl = readline.createInterface({ input: process.stdin, crlfDelay: Infinity });
    rl.on('line', line => {
      if (!line.trim()) return;
      const args = line.split('\t');
      const id = /^\d+$/.test(args[0]) ? Number(args[0]) : 0;
      try {
        const result = this.handleCommand(args);
        this.emit({ id, ok: true, result });
      } catch (err) {
        this.emit({ id, ok: false, error: err?.message || String(err) });
      }
      if (this.stopping) {
        rl.close();
        process.exit(0);
      }
    });
    rl.on('close', () => process.exit(0));
  }
}

const kind = process.env.DOCPANE_EDITOR_KIND || '';
const sessionRoot = process.env.DOCPANE_SESSION_ROOT || '';
const filesRoot = process.env.DOCPANE_FILES_ROOT || '';
if (!['word', 'excel', 'powerpoint'].includes(kind) || !sessionRoot || !filesRoot) {
  process.stdout.write(JSON.stringify({ event: 'fatal', error: 'Missing required DOCPANE_* environment variables' }) + '\n');
  process.exit(1);
}
new MacOfficeHost(kind, sessionRoot, filesRoot).run();
