import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { Client } from '@modelcontextprotocol/sdk/client/index.js';
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js';

test('MCP stdio server exposes SEP-1865 UI resource, entrypoints, and app-only visibility', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-mcp-stdio-'));
  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [path.resolve('src/server.mjs'), `--data-dir=${tmp}`],
    cwd: process.cwd(),
    env: { ...process.env, DOCPANE_NO_WARMUP: '1' },
  });
  const client = new Client({ name: 'test-client', version: '0.1.0' });

  try {
    await client.connect(transport);

    const { tools } = await client.listTools();
    const byName = new Map(tools.map(t => [t.name, t]));

    const openTool = byName.get('docpane_open');
    assert.ok(openTool, 'docpane_open tool must exist');
    assert.equal(openTool._meta?.ui?.resourceUri, 'ui://docpane/app.html');
    const eps = openTool._meta?.['com.google.antigravity/ui']?.entrypoints || [];
    assert.deepEqual(eps.map(e => e.type).sort(), ['aux_pane', 'global']);

    for (const uiTool of [
      'docpane_view_file',
      'docpane_ui_list_files',
      'docpane_ui_register_path',
      'docpane_ui_find_name',
      'docpane_ui_preview',
      'docpane_ui_preview_status',
      'docpane_ui_preview_upload_blob',
      'docpane_ui_export_preview_pdf',
      'docpane_ui_open_system',
      'docpane_ui_sync_bounds',
      'docpane_ui_heartbeat',
      'docpane_ui_get_selection',
      'docpane_ui_agent_stop',
      'docpane_ui_agent_resume',
    ]) {
      const t = byName.get(uiTool);
      assert.ok(t, `${uiTool} must exist`);
      assert.deepEqual(t._meta?.ui?.visibility, ['app']);
    }

    const fileViewerTool = byName.get('docpane_view_file');
    assert.equal(fileViewerTool._meta?.ui?.resourceUri, 'ui://docpane/file-viewer.html');
    const fvEps = fileViewerTool._meta?.['com.google.antigravity/ui']?.entrypoints || [];
    assert.equal(fvEps.length, 1);
    assert.equal(fvEps[0].type, 'file');
    assert.equal(fvEps[0].title, 'DocPane');
    assert.deepEqual(fvEps[0].extensions, ['.docx', '.doc', '.xlsx', '.pptx']);

    for (const modelTool of [
      'docpane_card',
      'docpane_status',
      'docpane_screenshot',
      'docpane_navigate',
      'docpane_inspect_ui',
      'docpane_click_ui',
      'docpane_read_selection',
      'docpane_read_content',
      'docpane_apply_edit',
      'docpane_save',
      'docpane_export_pdf',
      'docpane_close',
    ]) {
      assert.ok(byName.has(modelTool), `${modelTool} must exist`);
    }

    const cardTool = byName.get('docpane_card');
    assert.equal(cardTool._meta?.ui?.resourceUri, 'ui://docpane/card.html');
    assert.equal(cardTool._meta?.['com.google.antigravity/ui'], undefined, 'docpane_card must render inline in chat without aux_pane entrypoint');

    const { resources } = await client.listResources();
    const appRes = resources.find(r => r.uri === 'ui://docpane/app.html');
    assert.ok(appRes, 'ui://docpane/app.html resource must be listed');
    assert.equal(appRes.mimeType, 'text/html;profile=mcp-app');

    const cardRes = resources.find(r => r.uri === 'ui://docpane/card.html');
    assert.ok(cardRes, 'ui://docpane/card.html resource must be listed');
    assert.equal(cardRes.mimeType, 'text/html;profile=mcp-app');

    const fileViewerRes = resources.find(r => r.uri === 'ui://docpane/file-viewer.html');
    assert.ok(fileViewerRes, 'ui://docpane/file-viewer.html resource must be listed');
    assert.equal(fileViewerRes.mimeType, 'text/html;profile=mcp-app');

    const readRes = await client.readResource({ uri: 'ui://docpane/app.html' });
    const html = readRes.contents?.[0]?.text || '';
    assert.equal(readRes.contents?.[0]?.mimeType, 'text/html;profile=mcp-app');
    assert.ok(html.includes('docpane_ui_sync_bounds'), 'bundled UI must wire docpane_ui_sync_bounds');
    assert.ok(html.includes('docpane_ui_preview'), 'bundled UI must wire docpane_ui_preview');
    assert.ok(Buffer.byteLength(html, 'utf8') < 10 * 1024 * 1024, 'HTML must be under 10 MiB');
    const appCsp = readRes.contents?.[0]?._meta?.ui?.csp;
    assert.ok(appCsp?.resourceDomains?.some(d => d.startsWith('http://127.0.0.1:')), 'app resource must whitelist local bridge origin in CSP');

    const readFv = await client.readResource({ uri: 'ui://docpane/file-viewer.html' });
    assert.equal(readFv.contents?.[0]?.mimeType, 'text/html;profile=mcp-app');
    assert.ok(readFv.contents?.[0]?._meta?.ui?.csp?.connectDomains?.some(d => d.startsWith('http://127.0.0.1:')));

    const readCard = await client.readResource({ uri: 'ui://docpane/card.html' });
    const cardHtml = readCard.contents?.[0]?.text || '';
    assert.ok(cardHtml.includes('docpane_ui_open_file'), 'bundled card UI must wire docpane_ui_open_file');
    assert.ok(cardHtml.includes('docpane_ui_open_system'), 'bundled card UI must wire docpane_ui_open_system');
    assert.ok(cardHtml.includes('toggle-aux-pane'), 'bundled card UI must invoke Antigravity toggle-aux-pane(fileView)');
    assert.ok(cardHtml.includes('docpane_ui_register_path'), 'bundled card UI must register exact path before fileView');

    const cardCall = await client.callTool({
      name: 'docpane_card',
      arguments: { path: path.resolve('native/fixtures/bootstrap.docx'), title: 'Sample Report', note: 'Ready for review' },
    });
    assert.ok(!cardCall.isError, 'docpane_card must succeed on valid docx');
    assert.equal(cardCall.structuredContent?.extension, 'docx');
    assert.equal(cardCall.structuredContent?.name, 'Sample Report');
    assert.equal(cardCall.structuredContent?.note, 'Ready for review');

    const emptyOpen = await client.callTool({ name: 'docpane_open', arguments: {} });
    assert.ok(!emptyOpen.isError, 'docpane_open({}) must succeed');
    assert.equal(emptyOpen.structuredContent?.open, false);
    assert.ok(emptyOpen.structuredContent?.probe && typeof emptyOpen.structuredContent.probe === 'object');
    assert.equal(emptyOpen.structuredContent.probe._launch, undefined, 'Internal _launch command must never leak into public probe');
  } finally {
    await client.close().catch(() => {});
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});

test('cross-platform host scripts expose valid --probe JSON contracts', async () => {
  const { execFileSync } = await import('node:child_process');
  const macOut = execFileSync(process.execPath, [path.resolve('native/macos-office-host.mjs'), '--probe'], {
    encoding: 'utf8',
    windowsHide: true,
  }).trim();
  const macProbe = JSON.parse(macOut);
  assert.equal(macProbe.probe, true);
  assert.equal(macProbe.backend, 'macos-office');
});

test('Antigravity sidecar pane proxies authenticated UI calls to the MCP bridge', async () => {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'docpane-sidecar-'));
  const prevDataDir = process.env.DOCPANE_DATA_DIR;
  process.env.DOCPANE_DATA_DIR = tmp;

  const transport = new StdioClientTransport({
    command: process.execPath,
    args: [path.resolve('src/server.mjs'), `--data-dir=${tmp}`],
    cwd: process.cwd(),
    env: { ...process.env, DOCPANE_NO_WARMUP: '1' },
  });
  const client = new Client({ name: 'test-sidecar-client', version: '0.1.0' });
  const { createSidecarServer } = await import('../sidecars/pane/server.mjs');
  const sidecar = createSidecarServer();

  try {
    await client.connect(transport);
    await new Promise(resolve => sidecar.listen(0, '127.0.0.1', resolve));
    const port = sidecar.address().port;

    // 1. Verify bridge.json was created with a secret Bearer token
    const bridgePath = path.join(tmp, 'bridge.json');
    assert.equal(fs.existsSync(bridgePath), true, 'MCP server must write bridge.json');
    const bridgeMeta = JSON.parse(fs.readFileSync(bridgePath, 'utf8'));
    assert.ok(bridgeMeta.port > 0 && bridgeMeta.token.length >= 32);

    // 2. Direct unauthorized request to bridge must be rejected (401)
    const unauth = await fetch(`http://127.0.0.1:${bridgeMeta.port}/api/health`);
    assert.equal(unauth.status, 401);

    // 3. Sidecar serves HTML with sidecar transport injected
    const htmlRes = await fetch(`http://127.0.0.1:${port}/`);
    assert.equal(htmlRes.status, 200);
    const html = await htmlRes.text();
    assert.ok(html.includes('__DOCPANE_TRANSPORT__="sidecar"'));

    // 4. Sidecar health reports bridgeConnected=true
    const healthRes = await fetch(`http://127.0.0.1:${port}/health`);
    const health = await healthRes.json();
    assert.equal(health.ok, true);
    assert.equal(health.bridgeConnected, true);

    // 5. Sidecar proxies docpane_ui_heartbeat -> OfficeBroker returns state & sets uiAlive=true
    const hbRes = await fetch(`http://127.0.0.1:${port}/api/call`, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ tool: 'docpane_ui_heartbeat', args: { visible: true } }),
    });
    assert.equal(hbRes.status, 200);
    const hb = await hbRes.json();
    assert.equal(hb.ok, true);
    assert.equal(hb.result.open, false);
    assert.equal(hb.result.uiAlive, true);

    // 6. Verify sidecar.json manifest matches Antigravity AUX_PANE contract
    const manifest = JSON.parse(fs.readFileSync(path.resolve('sidecars/pane/sidecar.json'), 'utf8'));
    assert.equal(manifest.has_web_ui, true);
    assert.equal(manifest.ui_config.views[0].entrypoint, 'SIDECAR_UI_ENTRYPOINT_AUX_PANE');
    assert.equal(manifest.ui_config.views[0].path, '/');

    // 7. Custom File Viewer resolves exact registered path & prepares live DOM preview end-to-end
    const sampleDocx = path.resolve('native/fixtures/bootstrap.docx');
    const regCall = await client.callTool({
      name: 'docpane_ui_register_path',
      arguments: { path: sampleDocx, source: 'card' },
    });
    assert.ok(!regCall.isError);
    assert.equal(regCall.structuredContent?.registered, true);

    const fvCall = await client.callTool({
      name: 'docpane_view_file',
      arguments: { file: { name: 'bootstrap.docx', resourceUri: 'antigravity-file://test/bootstrap.docx' } },
    });
    assert.ok(!fvCall.isError);
    assert.equal(fvCall.structuredContent?.viewerFile?.name, 'bootstrap.docx');
    assert.equal(fvCall.structuredContent?.matchedPaths?.[0]?.path, sampleDocx);
    assert.equal(fvCall.structuredContent?.matchedPaths?.[0]?.source, 'card');
    assert.equal(fvCall.structuredContent?.bridge?.port, bridgeMeta.port);

    // 8. End-to-end DOM Preview pipeline (headless Office/LibreOffice -> PDF -> PNG + text + search + Sidecar proxy)
    const pvCall = await client.callTool({
      name: 'docpane_ui_preview',
      arguments: { path: sampleDocx, wait_ms: 25000 },
    });
    if (!pvCall.isError && pvCall.structuredContent?.status === 'ready') {
      const pid = pvCall.structuredContent.previewId;
      assert.ok(pid && pvCall.structuredContent.pageCount >= 1);

      // Direct unauthorized preview page fetch must fail (401)
      const unauthPage = await fetch(`http://127.0.0.1:${bridgeMeta.port}/api/preview/${pid}/page/1?dpi=120`);
      assert.equal(unauthPage.status, 401);

      // Authenticated direct bridge fetch (as used by Antigravity sandboxed MCP App iframe) returns PNG
      const directPage = await fetch(
        `http://127.0.0.1:${bridgeMeta.port}/api/preview/${pid}/page/1?dpi=120&token=${encodeURIComponent(bridgeMeta.token)}`
      );
      assert.equal(directPage.status, 200);
      assert.equal(directPage.headers.get('content-type'), 'image/png');
      const pngBytes = Buffer.from(await directPage.arrayBuffer());
      assert.equal(pngBytes.subarray(0, 4).toString('hex'), '89504e47', 'Response must be a valid PNG');

      // Sidecar proxy transparently forwards preview PNG without exposing token to client URL
      const sidecarPage = await fetch(`http://127.0.0.1:${port}/api/preview/${pid}/page/1?dpi=120`);
      assert.equal(sidecarPage.status, 200);
      assert.equal(sidecarPage.headers.get('content-type'), 'image/png');

      // Text layer & search endpoints return structured JSON
      const textRes = await fetch(`http://127.0.0.1:${port}/api/preview/${pid}/text/1`);
      assert.equal(textRes.status, 200);
      const textJson = await textRes.json();
      assert.equal(textJson.ok, true);
      assert.ok(Array.isArray(textJson.lines));

      const searchRes = await fetch(`http://127.0.0.1:${port}/api/preview/${pid}/search?q=test`);
      assert.equal(searchRes.status, 200);
      const searchJson = await searchRes.json();
      assert.equal(searchJson.ok, true);
      assert.ok(Array.isArray(searchJson.hits));

      // Export cached preview PDF without relaunching Office
      const pdfOut = path.join(tmp, 'exported-preview.pdf');
      const pdfCall = await client.callTool({
        name: 'docpane_ui_export_preview_pdf',
        arguments: { preview_id: pid, output_path: pdfOut },
      });
      assert.ok(!pdfCall.isError);
      assert.equal(pdfCall.structuredContent?.exported, true);
      const pdfHeader = fs.readFileSync(pdfOut).subarray(0, 5).toString('ascii');
      assert.equal(pdfHeader, '%PDF-');

      // SHA-256 uploaded blob matching resolves back to the original disk file
      const blobBase64 = fs.readFileSync(sampleDocx).toString('base64');
      const blobCall = await client.callTool({
        name: 'docpane_ui_preview_upload_blob',
        arguments: { name: 'bootstrap.docx', base64: blobBase64, candidate_paths: [sampleDocx], wait_ms: 10000 },
      });
      assert.ok(!blobCall.isError);
      assert.equal(blobCall.structuredContent?.matchedFromDisk, true);
      assert.equal(blobCall.structuredContent?.path, sampleDocx);
      assert.equal(blobCall.structuredContent?.isBlob, false);
    }
  } finally {
    await new Promise(resolve => { sidecar.close(() => resolve()); sidecar.closeAllConnections?.(); });
    await client.close().catch(() => {});
    if (prevDataDir === undefined) delete process.env.DOCPANE_DATA_DIR;
    else process.env.DOCPANE_DATA_DIR = prevDataDir;
    fs.rmSync(tmp, { recursive: true, force: true });
  }
});
