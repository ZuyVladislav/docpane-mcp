// Live Windows Microsoft Word E2E regression test for DocPane Popout mode:
// - Opens a compatibilityMode="14" .docx with Cyrillic, spaces & parentheses in filename
// - Verifies full Word Ribbon (visibleRibbonWindows >= 1, documentTop > 80) in BOTH direct popout and hidden->popout
// - Verifies real window title (contains document name, never "input" or "save-1") before & after Ctrl+S save
// - Verifies close_requested cleanly closes Word, releases all file locks, and allows renaming/deleting the original file
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import cp from 'node:child_process';
import { OfficeBroker, sha256 } from '../src/broker.mjs';
import { probeInstalledOffice } from '../src/native-client.mjs';

if (process.platform !== 'win32') {
  console.log('Skipping Windows MS Office popout E2E test on non-Windows platform.');
  process.exit(0);
}

const probe = probeInstalledOffice();
if (!probe.supported || probe.backend !== 'msoffice' || !probe.word) {
  console.log('Skipping Windows MS Office popout E2E test (Word or bin/office-host.exe unavailable).');
  process.exit(0);
}

// Create a real .docx with compatibilityMode="14" (Word 2010 compat mode, as in real thesis files)
// by patching word/settings.xml inside a copy of bootstrap.docx using PowerShell ZipFile API.
function makeCompat14Docx(srcDocx, dstDocx) {
  const psScript = `
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    Copy-Item -Force -LiteralPath $env:DP_SRC -Destination $env:DP_DST
    $zip = [System.IO.Compression.ZipFile]::Open($env:DP_DST, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
      $entry = $zip.GetEntry('word/settings.xml')
      if ($entry) { $entry.Delete() }
      $newEntry = $zip.CreateEntry('word/settings.xml')
      $sw = New-Object System.IO.StreamWriter($newEntry.Open(), (New-Object System.Text.UTF8Encoding($false)))
      $sw.Write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="14"/></w:compat></w:settings>')
      $sw.Dispose()
    } finally {
      $zip.Dispose()
    }
  `;
  const res = cp.spawnSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-Command', psScript], {
    env: { ...process.env, DP_SRC: srcDocx, DP_DST: dstDocx },
    encoding: 'utf8',
    windowsHide: true,
  });
  if (res.status !== 0) {
    throw new Error(`Failed to create compat14 docx: ${res.stderr || res.stdout}`);
  }
}

async function waitFor(predicate, timeoutMs = 10000, intervalMs = 100) {
  const deadline = Date.now() + timeoutMs;
  while (Date.now() < deadline) {
    if (await predicate()) return true;
    await new Promise(r => setTimeout(r, intervalMs));
  }
  return false;
}

function isProcessAlive(pid) {
  if (!pid) return false;
  try {
    process.kill(pid, 0);
    return true;
  } catch {
    return false;
  }
}

async function main() {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-popout-e2e-'));
  const fileName = 'Образец документа (Тест Popout).docx';
  const docPath = path.join(tmp, fileName);
  makeCompat14Docx(path.resolve('native/fixtures/bootstrap.docx'), docPath);
  const initialSha = sha256(fs.readFileSync(docPath));

  const broker = new OfficeBroker({
    dataDir: path.join(tmp, 'data'),
    watchdogMs: 0,
  });

  try {
    console.log('1) Direct Popout open (compatMode=14 + Cyrillic/spaces/parens)...');
    const opened = await broker.open(docPath, { displayMode: 'popout' });
    assert.equal(opened.open, true, 'Document must open');
    assert.equal(opened.displayMode, 'popout', 'Broker displayMode must be popout');

    const st = await broker.status();
    console.log('   Direct popout stats:', JSON.stringify(st.stats));
    assert.equal(st.stats.mode, 'popout', 'Native host mode must be popout');
    assert.equal(st.stats.visible, true, 'Word window must be visible');
    assert.ok(st.stats.visibleRibbonWindows >= 1, `Expected visibleRibbonWindows >= 1, got ${st.stats.visibleRibbonWindows}`);
    assert.ok(st.stats.documentTop > 80, `Expected documentTop > 80, got ${st.stats.documentTop}`);
    assert.ok(
      typeof st.stats.windowTitle === 'string' && st.stats.windowTitle.includes('Образец документа (Тест Popout)'),
      `Expected windowTitle to contain real filename, got: ${JSON.stringify(st.stats.windowTitle)}`
    );
    assert.ok(
      !/^input(\b|\s|-)/i.test(st.stats.windowTitle),
      `windowTitle must not start with "input": ${JSON.stringify(st.stats.windowTitle)}`
    );

    console.log('2) Edit + native save_requested (Ctrl+S) keeps real title and commits atomically...');
    await broker.applyEdit({ action: 'insert_after', text: '\nПроверка сохранения popout' });
    const afterEdit = await broker.status();
    assert.equal(afterEdit.dirty, true, 'Document must be dirty after edit');

    // Simulate Word DocumentBeforeSave -> save_requested { saveAs: false }
    broker.native.emit('event', { event: 'save_requested', saveAs: false });
    const savedOk = await waitFor(async () => {
      const cur = await broker.status();
      return cur.open && cur.dirty === false && sha256(fs.readFileSync(docPath)) !== initialSha;
    }, 15000);
    assert.ok(savedOk, 'save_requested must atomically commit changes and clear dirty flag');

    const afterSave = await broker.status();
    console.log('   Post-save windowTitle:', JSON.stringify(afterSave.stats.windowTitle));
    assert.ok(
      afterSave.stats.windowTitle.includes('Образец документа (Тест Popout)'),
      `windowTitle must keep real filename after Ctrl+S (never save-1), got: ${JSON.stringify(afterSave.stats.windowTitle)}`
    );

    console.log('3) Native close_requested (clean document) closes Word & releases all locks...');
    const wordPid = afterSave.stats.officePid;
    broker.native.emit('event', { event: 'close_requested' });
    const closedOk = await waitFor(async () => {
      const cur = await broker.status();
      return cur.open === false && !isProcessAlive(wordPid);
    }, 15000);
    assert.ok(closedOk, 'close_requested on clean doc must close session and terminate WINWORD.EXE');

    // Original file must be completely unlocked (rename + rename back must succeed!)
    const renamedPath = path.join(tmp, 'Образец документа (Переименован).docx');
    fs.renameSync(docPath, renamedPath);
    fs.renameSync(renamedPath, docPath);
    console.log('   Original file rename check: PASS (zero locks)');

    console.log('4) Hidden (WS_POPUP) -> Popout transition restores full Ribbon...');
    const hiddenOpen = await broker.open(docPath, { displayMode: 'hidden' });
    assert.equal(hiddenOpen.displayMode, 'hidden');
    await broker.syncBounds({ mode: 'popout', visible: true });
    const popped = await broker.status();
    console.log('   Hidden->Popout stats:', JSON.stringify(popped.stats));
    assert.equal(popped.stats.mode, 'popout');
    assert.equal(popped.stats.visible, true);
    assert.ok(popped.stats.visibleRibbonWindows >= 1, `Expected visibleRibbonWindows >= 1 after hidden->popout, got ${popped.stats.visibleRibbonWindows}`);
    assert.ok(popped.stats.documentTop > 80, `Expected documentTop > 80 after hidden->popout, got ${popped.stats.documentTop}`);
    assert.ok(
      popped.stats.windowTitle.includes('Образец документа (Тест Popout)'),
      `Expected real title after hidden->popout, got: ${JSON.stringify(popped.stats.windowTitle)}`
    );

    // Cleanly close via close_requested
    const wordPid2 = popped.stats.officePid;
    broker.native.emit('event', { event: 'close_requested' });
    const closedOk2 = await waitFor(async () => {
      const cur = await broker.status();
      return cur.open === false && !isProcessAlive(wordPid2);
    }, 15000);
    assert.ok(closedOk2, 'Second close_requested must terminate Word cleanly');

    console.log('ALL WINDOWS POPOUT E2E CHECKS PASSED!');
  } finally {
    await broker.dispose();
    fs.rmSync(tmp, { recursive: true, force: true });
  }
}

main().catch(err => {
  console.error('POPOUT E2E FAILED:', err);
  process.exit(1);
});
