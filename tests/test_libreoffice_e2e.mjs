// Live E2E verification for the cross-platform LibreOffice UNO backend (Linux, macOS, Windows).
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import assert from 'node:assert/strict';
import { NativeOfficeClient, encodeUtf16Hex, probeInstalledOffice } from '../src/native-client.mjs';

const prev = process.env.DOCPANE_BACKEND;
process.env.DOCPANE_BACKEND = 'libreoffice';
const probe = probeInstalledOffice();
if (prev === undefined) delete process.env.DOCPANE_BACKEND;
else process.env.DOCPANE_BACKEND = prev;

assert.equal(probe.supported, true, `LibreOffice UNO backend unavailable: ${JSON.stringify(probe)}`);
assert.equal(probe.backend, 'libreoffice');

const root = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-lo-e2e-'));
let active = null;

try {
  // 1. Writer (.docx): Cyrillic insert, find/replace, read-content, atomic snapshot, PDF export
  {
    const sess = path.join(root, 'w');
    fs.mkdirSync(sess);
    const sample = path.join(sess, 'sample.docx');
    const snap = path.join(sess, 'snap.docx');
    const pdf = path.join(sess, 'out.pdf');
    fs.copyFileSync(path.resolve('native/fixtures/bootstrap.docx'), sample);

    const c = new NativeOfficeClient({ sessionRoot: sess, filesRoot: root, kind: 'word', backend: 'libreoffice' });
    active = c;
    await c.ready;
    const st = await c.open(sample, 16);
    assert.equal(st.open, true);
    assert.equal(st.backend, 'libreoffice');

    await c.command('edit-word-insert-after', encodeUtf16Hex('Привет, LibreOffice UNO!'));
    const repl = await c.command('edit-word-find-replace', encodeUtf16Hex('UNO'), encodeUtf16Hex('DocPane'), '1');
    assert.equal(repl.replaced, true);

    const content = await c.command('read-content', '4000');
    assert.ok(content.text.includes('Привет, LibreOffice DocPane!'), `Unexpected text: ${content.text}`);

    await c.command('snapshot', encodeUtf16Hex(snap), '0');
    await c.command('export-pdf', encodeUtf16Hex(pdf));
    assert.ok(fs.statSync(snap).size > 500, 'Snapshot .docx too small');
    assert.ok(fs.readFileSync(pdf, 'latin1').startsWith('%PDF-'), 'Invalid PDF header');

    await c.command('close', 'discard');
    await c.stop();
    active = null;
    console.log(`LO WRITER E2E: PASS (snap=${fs.statSync(snap).size}B, pdf=${fs.statSync(pdf).size}B)`);
  }

  // 2. Calc (.xlsx): Cyrillic label, numeric value, formula evaluation, UsedRange address, PDF export
  {
    const sess = path.join(root, 'x');
    fs.mkdirSync(sess);
    const sample = path.join(sess, 'sample.xlsx');
    const pdf = path.join(sess, 'out.pdf');
    fs.copyFileSync(path.resolve('native/fixtures/bootstrap.xlsx'), sample);

    const c = new NativeOfficeClient({ sessionRoot: sess, filesRoot: root, kind: 'excel', backend: 'libreoffice' });
    active = c;
    await c.ready;
    await c.open(sample, 51);

    await c.command('edit-excel-set-cell', encodeUtf16Hex(''), encodeUtf16Hex('B2'), encodeUtf16Hex('Итого'));
    await c.command('edit-excel-set-cell', encodeUtf16Hex(''), encodeUtf16Hex('B3'), encodeUtf16Hex('125'));
    await c.command('edit-excel-set-cell', encodeUtf16Hex(''), encodeUtf16Hex('C3'), encodeUtf16Hex('=B3*4'));

    const content = await c.command('read-content', '4000');
    const flat = JSON.stringify(content);
    assert.ok(flat.includes('Итого'), `Missing Cyrillic label: ${flat}`);
    assert.ok(flat.includes('500'), `Formula =B3*4 did not evaluate to 500: ${flat}`);
    assert.ok(content.startRow >= 1 && content.startCol >= 1);

    await c.command('export-pdf', encodeUtf16Hex(pdf));
    assert.ok(fs.readFileSync(pdf, 'latin1').startsWith('%PDF-'), 'Invalid Calc PDF');

    await c.command('close', 'discard');
    await c.stop();
    active = null;
    console.log(`LO CALC E2E: PASS (addr=${content.address}, pdf=${fs.statSync(pdf).size}B)`);
  }

  // 3. Impress (.pptx): Cyrillic textbox, find/replace, read-content, PDF export
  {
    const sess = path.join(root, 'p');
    fs.mkdirSync(sess);
    const sample = path.join(sess, 'sample.pptx');
    const pdf = path.join(sess, 'out.pdf');
    fs.copyFileSync(path.resolve('native/fixtures/bootstrap.pptx'), sample);

    const c = new NativeOfficeClient({ sessionRoot: sess, filesRoot: root, kind: 'powerpoint', backend: 'libreoffice' });
    active = c;
    await c.ready;
    await c.open(sample, 24);

    await c.command('edit-ppt-add-textbox', '1', encodeUtf16Hex('Слайд LibreOffice'));
    const repl = await c.command('edit-ppt-replace-text', '1', encodeUtf16Hex('LibreOffice'), encodeUtf16Hex('DocPane UNO'));
    assert.ok(repl.replacedCount >= 1);

    const content = await c.command('read-content', '4000');
    assert.ok(JSON.stringify(content).includes('DocPane UNO'), `Missing slide text: ${JSON.stringify(content)}`);

    await c.command('export-pdf', encodeUtf16Hex(pdf));
    assert.ok(fs.readFileSync(pdf, 'latin1').startsWith('%PDF-'), 'Invalid Impress PDF');

    await c.command('close', 'discard');
    await c.stop();
    active = null;
    console.log(`LO IMPRESS E2E: PASS (pdf=${fs.statSync(pdf).size}B)`);
  }

  console.log('ALL LIBREOFFICE UNO E2E TESTS: PASS');
} catch (err) {
  if (active) {
    try { await active.command('close', 'discard'); await active.stop(); } catch {}
  }
  throw err;
} finally {
  try { fs.rmSync(root, { recursive: true, force: true }); } catch {}
}
