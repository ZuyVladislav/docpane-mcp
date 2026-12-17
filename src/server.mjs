#!/usr/bin/env node
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import { z } from 'zod';
import { OfficeBroker } from './broker.mjs';
import { startSidecarBridge } from './bridge.mjs';
import { SUPPORTED_EXTENSIONS } from './formats.mjs';

const __dirname = path.dirname(fileURLToPath(import.meta.url));
const repoRoot = path.resolve(__dirname, '..');

export const APP_URI = 'ui://docpane/app.html';
export const CARD_URI = 'ui://docpane/card.html';
export const FILE_VIEW_URI = 'ui://docpane/file-viewer.html';
export const APP_MIME = 'text/html;profile=mcp-app';
export const VIEWER_FILE_EXTENSIONS = SUPPORTED_EXTENSIONS.map(ext => `.${ext}`);

function parseDataDir(argv) {
  for (const arg of argv) {
    if (arg.startsWith('--data-dir=')) {
      const val = arg.slice('--data-dir='.length).trim();
      if (val && !val.includes('${PLUGIN_DATA}')) return val;
    }
  }
  if (process.env.DOCPANE_DATA_DIR) return process.env.DOCPANE_DATA_DIR;
  return path.join(os.homedir(), '.docpane-mcp');
}

function readBundledHtml(envKey, filename) {
  const htmlPath = process.env[envKey] || path.join(repoRoot, 'dist', filename);
  if (!fs.existsSync(htmlPath)) {
    throw new Error(`MCP App UI bundle not found at ${htmlPath}. Run "npm run build:ui".`);
  }
  return fs.readFileSync(htmlPath, 'utf8');
}

function readAppHtml() {
  return readBundledHtml('DOCPANE_APP_HTML', 'app.html');
}

function readCardHtml() {
  return readBundledHtml('DOCPANE_CARD_HTML', 'card.html');
}

function okResult(summaryText, structured) {
  return {
    content: [{ type: 'text', text: summaryText }],
    structuredContent: structured,
  };
}

function errResult(err) {
  const msg = err?.message || String(err);
  return {
    isError: true,
    content: [{ type: 'text', text: `Error: ${msg}` }],
    structuredContent: { ok: false, error: msg, code: err?.code || 'ERROR' },
  };
}

export function createDocPaneServer({ dataDir, brokerOptions = {} } = {}) {
  const broker = new OfficeBroker({ dataDir, ...brokerOptions });

  const server = new McpServer(
    { name: 'docpane-mcp', version: '0.5.0' },
    { capabilities: { tools: {}, resources: {} } }
  );

  // Detect whether the connected MCP host supports SEP-1865 MCP Apps UI
  // vs headless CLI stdio clients.
  server.server.oninitialized = () => {
    try {
      const caps = server.server.getClientCapabilities?.() || {};
      const clientInfo = server.server.getClientVersion?.() || {};
      const name = String(clientInfo.name || '').toLowerCase();
      const hasUiCap = Boolean(
        caps?.extensions?.['io.modelcontextprotocol/ui'] ||
        caps?.experimental?.ui ||
        name.includes('antigravity') ||
        name.includes('claude-desktop') ||
        name.includes('claude-ai')
      );
      broker.setClientSupportsUi(hasUiCap);
    } catch {}
  };

  function getAppResourceMeta() {
    const origins = [];
    if (broker.bridgeInfo?.port) {
      origins.push(`http://127.0.0.1:${broker.bridgeInfo.port}`);
      origins.push(`http://localhost:${broker.bridgeInfo.port}`);
    }
    const ui = { prefersBorder: false };
    if (origins.length > 0) {
      ui.csp = {
        resourceDomains: origins,
        connectDomains: origins,
      };
    }
    return { ui };
  }

  server.registerResource(
    'docpane-app',
    APP_URI,
    {
      title: 'DocPane Desktop Document Bridge',
      description: 'Embeds a locally installed desktop document editor (.docx, .doc, .xlsx, .pptx) and smooth DOM preview alongside an MCP App pane.',
      mimeType: APP_MIME,
    },
    async () => {
      const meta = getAppResourceMeta();
      return {
        contents: [
          {
            uri: APP_URI,
            mimeType: APP_MIME,
            text: readAppHtml(),
            _meta: meta,
          },
        ],
      };
    }
  );

  server.registerResource(
    'docpane-file-viewer',
    FILE_VIEW_URI,
    {
      title: 'DocPane File Viewer (.docx, .doc, .xlsx, .pptx)',
      description: 'Native Antigravity custom file viewer for Microsoft Office documents with smooth DOM preview and one-click live Word/Excel/PowerPoint editing.',
      mimeType: APP_MIME,
    },
    async () => {
      const meta = getAppResourceMeta();
      return {
        contents: [
          {
            uri: FILE_VIEW_URI,
            mimeType: APP_MIME,
            text: readAppHtml(),
            _meta: meta,
          },
        ],
      };
    }
  );

  server.registerResource(
    'docpane-card',
    CARD_URI,
    {
      title: 'DocPane Inline Document Card',
      description: 'Compact clickable document chip rendered inline in chat with one-click Open in DocPane / Window / PDF actions.',
      mimeType: APP_MIME,
      _meta: { ui: { prefersBorder: false } },
    },
    async () => ({
      contents: [
        {
          uri: CARD_URI,
          mimeType: APP_MIME,
          text: readCardHtml(),
          _meta: { ui: { prefersBorder: false } },
        },
      ],
    })
  );

  const PANE_META = {
    ui: { resourceUri: APP_URI },
    'ui/resourceUri': APP_URI,
    'com.google.antigravity/ui': {
      entrypoints: [
        { type: 'aux_pane', title: 'DocPane' },
        { type: 'global', title: 'DocPane' },
      ],
    },
  };

  const FILE_VIEWER_META = {
    ui: { resourceUri: FILE_VIEW_URI, visibility: ['app'] },
    'ui/resourceUri': FILE_VIEW_URI,
    'com.google.antigravity/ui': {
      entrypoints: [
        {
          type: 'file',
          title: 'DocPane',
          extensions: VIEWER_FILE_EXTENSIONS,
        },
      ],
    },
  };

  const CARD_META = {
    ui: { resourceUri: CARD_URI },
    'ui/resourceUri': CARD_URI,
  };

  const APP_ONLY_META = {
    ui: { visibility: ['app'] },
  };

  // Model and entrypoint tools

  server.registerTool(
    'docpane_open',
    {
      title: 'Open Document in DocPane',
      description:
        'Interactively open a local .docx, .doc, .xlsx, or .pptx document in DocPane using the desktop editor installed on this machine. Omit path to open the file picker. Interactive single-user sessions only.',
      inputSchema: {
        path: z.string().optional().describe('Absolute or workspace-relative path to a .docx, .doc, .xlsx, or .pptx file. Omit to open the file picker.'),
        display_mode: z.enum(['docked', 'popout', 'hidden']).optional().describe('"docked" (side pane in MCP Apps hosts), "popout" (standalone desktop window, default for CLI clients), or "hidden" (background).'),
        restore_recovery: z.boolean().optional().describe('Restore an unsaved recovery draft if one exists (default: true).'),
      },
      _meta: PANE_META,
    },
    async ({ path: filePath, display_mode, restore_recovery } = {}) => {
      try {
        if (!filePath || !filePath.trim()) {
          const st = await broker.status();
          const listing = broker.listWorkspaceFiles(process.cwd());
          const payload = { ...st, workspace: listing };
          const text = st.open
            ? `Currently open: ${st.name} (${st.kind}, ${st.dirty ? 'unsaved changes' : 'saved'}).`
            : `DocPane ready (${listing.files.length} documents found in workspace). Supported: ${SUPPORTED_EXTENSIONS.join(', ')}.`;
          return okResult(text, payload);
        }
        const st = await broker.open(filePath, {
          restoreRecovery: restore_recovery !== false,
          displayMode: display_mode || null,
        });
        return okResult(`Opened "${st.name}" (${st.kind}, mode=${st.displayMode}). Path: ${st.source}`, st);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_status',
    {
      title: 'DocPane Status',
      description: 'Return status and statistics of the currently open desktop document (file path, dirty flag, pages/tables/equations/sheets/slides), detected local desktop editors, OxDocx availability/version, and active .docx engine.',
      inputSchema: {},
    },
    async () => {
      try {
        const st = await broker.status();
        const oxLabel = st.oxdocx?.available
          ? `oxdocx ${st.oxdocx.version || 'available'} (${st.oxdocx.source || 'detected'})`
          : 'oxdocx unavailable';
        const engineSummary = `DOCX engine: ${st.docxEngine || 'none'} (${oxLabel})`;
        const text = st.open
          ? `Open: ${st.name} (${st.kind}), dirty=${st.dirty}, mode=${st.displayMode}. ${engineSummary}. Stats: ${JSON.stringify(st.stats || {})}`
          : `No document is currently open. ${engineSummary}. Detected local backends: ${JSON.stringify(st.probe)}`;
        return okResult(text, st);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_read_selection',
    {
      title: 'Read Active Document Selection',
      description: 'Read what the user currently has highlighted with their cursor inside the live desktop document window.',
      inputSchema: {},
    },
    async () => {
      try {
        const sel = await broker.readSelection();
        const preview = sel.text ? sel.text.slice(0, 4000) : '(empty selection)';
        return okResult(`Selection in ${sel.name} (${sel.kind}):\n${preview}`, sel);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_read_content',
    {
      title: 'Read Open Document Content',
      description: 'Read live text, active spreadsheet cells, or presentation slides directly from the open desktop document (including unsaved edits).',
      inputSchema: {
        max_chars: z.number().int().min(256).max(200000).optional().describe('Maximum character count for word documents (default: 40000).'),
      },
    },
    async ({ max_chars } = {}) => {
      try {
        const data = await broker.readContent(max_chars || 40000);
        return okResult(JSON.stringify(data, null, 2), data);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_card',
    {
      title: 'Show Clickable Document Card in Chat',
      description:
        'Render a compact, clickable inline document chip (.docx, .doc, .xlsx, .pptx) directly inside the chat message (like a PDF chip) without interrupting the user. Clicking it opens the document in the DocPane side pane, in a standalone window, or exports to PDF.',
      inputSchema: {
        path: z.string().describe('Absolute or workspace-relative path to a local .docx, .doc, .xlsx, or .pptx file.'),
        title: z.string().optional().describe('Optional friendly display title (defaults to filename).'),
        note: z.string().optional().describe('Optional short subtitle or summary note displayed on the chip.'),
      },
      _meta: CARD_META,
    },
    async ({ path: filePath, title, note }) => {
      try {
        const meta = broker.inspectFile(filePath, { title: title || null, note: note || null });
        return okResult(
          `Document card: ${meta.name} (${meta.extension.toUpperCase()}, ${meta.size} bytes) - ${meta.path}`,
          meta
        );
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_screenshot',
    {
      title: 'Capture Live Document Screenshot',
      description:
        'Take a PNG screenshot of the currently open desktop document window (or just the document canvas via area="document") to visually inspect page layout, tables, formatting, and page breaks.',
      inputSchema: {
        area: z.enum(['window', 'document']).optional().describe('"window" captures the full editor including Ribbon/toolbar (default); "document" captures the document canvas area only.'),
        output_path: z.string().optional().describe('Optional path to also save the PNG screenshot on disk.'),
      },
    },
    async ({ area, output_path } = {}) => {
      try {
        const res = await broker.screenshot({ area: area || 'window', outputPath: output_path || null });
        const summary = `Captured ${res.area} screenshot of "${res.name}" (${res.width}x${res.height}, ${res.bytes} bytes)` +
          (res.savedPath ? ` -> ${res.savedPath}` : '') + '.';
        return {
          content: [
            { type: 'text', text: summary },
            { type: 'image', data: res.base64, mimeType: 'image/png' },
          ],
          structuredContent: {
            captured: true,
            source: res.source,
            name: res.name,
            kind: res.kind,
            area: res.area,
            width: res.width,
            height: res.height,
            bytes: res.bytes,
            savedPath: res.savedPath,
          },
        };
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_navigate',
    {
      title: 'Navigate Inside Open Document',
      description:
        'Scroll, jump to, and highlight a specific location inside the live open document. ' +
        'Word: target="start" | "end" | "page" (page) | "paragraph" (paragraph) | "find" (find text, scrolls and highlights it). ' +
        'Excel: target="sheet" (sheet name) or target="cell" (sheet optional, cell/range e.g. "B2:D10"). ' +
        'PowerPoint: target="slide" (1-based slide).',
      inputSchema: {
        target: z.enum(['start', 'end', 'page', 'paragraph', 'find', 'sheet', 'cell', 'slide']).optional(),
        page: z.number().int().min(1).optional(),
        paragraph: z.number().int().min(1).optional(),
        find: z.string().optional(),
        sheet: z.string().optional(),
        cell: z.string().optional(),
        slide: z.number().int().min(1).optional(),
      },
    },
    async (args = {}) => {
      try {
        const res = await broker.navigate(args);
        return okResult(`Navigated inside "${res.name}": ${JSON.stringify(res)}`, res);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_inspect_ui',
    {
      title: 'Inspect Desktop Editor Ribbon & UI Controls',
      description:
        'List visible interactive Ribbon tabs, buttons, menus, and controls inside the live open desktop editor window via Windows UI Automation, returning names, control types, toggle states, and relative coordinates for docpane_click_ui.',
      inputSchema: {
        filter: z.string().optional().describe('Optional case-insensitive substring filter (e.g. "Вставить", "Insert", "Рецензирование", "Жирный", "Bold").'),
      },
    },
    async ({ filter } = {}) => {
      try {
        const res = await broker.inspectUi({ filter: filter || '' });
        return okResult(
          `Found ${res.count} visible UI controls in "${res.name}" (${res.windowWidth}x${res.windowHeight}):\n` +
          JSON.stringify(res.elements, null, 2),
          res
        );
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_click_ui',
    {
      title: 'Click Ribbon Tab or Button',
      description:
        'Visually glide the blue DocPane AI vector cursor onto a visible Ribbon tab, button, toggle, or menu inside the open Word/Excel/PowerPoint window, show a click ripple, and activate it via UI Automation (without hijacking the user physical mouse!). Pass "name" (optionally with "control_type" like "Button" vs "TabItem" to disambiguate identical labels such as Russian "Вставить") or relative "x","y" coordinates.',
      inputSchema: {
        name: z.string().optional().describe('Visible control name (exact or substring, e.g. "Рецензирование", "Макет", "Жирный", "Копировать", "Вставить", "Insert", "Review").'),
        control_type: z.enum(['Button', 'TabItem', 'SplitButton', 'MenuItem', 'ComboBox', 'CheckBox', 'RadioButton', 'ListItem', 'Hyperlink', 'Edit']).optional().describe('Optional UIA control type filter to disambiguate controls with identical names (e.g. "Button" vs "TabItem").'),
        x: z.number().optional().describe('Optional X coordinate relative to the document window left edge (used when name is omitted).'),
        y: z.number().optional().describe('Optional Y coordinate relative to the document window top edge (used when name is omitted).'),
      },
    },
    async ({ name, control_type, x, y } = {}) => {
      try {
        const res = await broker.clickUi({ name: name || '', controlType: control_type || '', x: x ?? -1, y: y ?? -1 });
        return okResult(`Clicked UI control "${res.name}" (${res.type}, via ${res.method}) at (${res.x}, ${res.y}).`, res);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_apply_edit',
    {
      title: 'Edit Open Document Live',
      description:
        'Apply a live edit, formatting change, table update, hyperlink, clipboard action, or review annotation inside the open desktop document (preserves native Undo / Ctrl+Z and auto-scrolls the viewport). ' +
        'Word actions: "type_text" (live human-like typing at cursor: text, typing_delay_ms?), "replace_selection" (text), "insert_after" (text), "find_replace" (find, replace, replace_all), ' +
        '"copy", "paste", "cut", "undo", "redo", "insert_hyperlink" (url, text?, find?), ' +
        '"format_selection" (bold, italic, underline, font_name, font_size, color "#RRGGBB", align, style, keep_with_next, line_spacing, space_before, space_after, first_line_indent_cm, list_type "numbered"|"bullet"|"none"), ' +
        '"add_comment" (comment, optional find text), "set_track_changes" (enabled), "accept_all_revisions", "reject_all_revisions", ' +
        '"insert_table" (rows, cols, data 2D array, col_widths % array?, table_auto_fit "content"|"window"|"fixed"?, header_bold?, header_bg?), ' +
        '"table_edit" (table_index 1-based, table_op "add_row"|"delete_row"|"set_cell"|"set_col_widths"|"auto_fit"|"style_row", row?, col?, text?, row_values?, col_widths?, table_auto_fit?, bold?, bg_color?, color?). ' +
        'Excel actions: "set_cell" (sheet?, cell, value), "set_range" (sheet?, cell top-left, data 2D array), ' +
        '"format_range" (sheet?, range/cell, bold, italic, color, bg_color, number_format, auto_fit). ' +
        'PowerPoint actions: "replace_slide_text" (slide, find, replace), "add_textbox" (slide, text), "add_slide" (title, body), "set_notes" (slide, notes).',
      inputSchema: {
        action: z.enum([
          'type_text',
          'replace_selection',
          'insert_after',
          'find_replace',
          'copy',
          'paste',
          'cut',
          'undo',
          'redo',
          'insert_hyperlink',
          'format_selection',
          'add_comment',
          'set_track_changes',
          'accept_all_revisions',
          'reject_all_revisions',
          'insert_table',
          'table_edit',
          'set_cell',
          'set_range',
          'format_range',
          'replace_slide_text',
          'add_textbox',
          'add_slide',
          'set_notes',
        ]),
        text: z.string().optional(),
        typing_delay_ms: z.number().int().min(0).max(120).optional(),
        url: z.string().optional(),
        find: z.string().optional(),
        replace: z.string().optional(),
        replace_all: z.boolean().optional(),
        bold: z.boolean().optional(),
        italic: z.boolean().optional(),
        underline: z.boolean().optional(),
        font_name: z.string().optional(),
        font_size: z.number().min(4).max(200).optional(),
        color: z.string().optional(),
        bg_color: z.string().optional(),
        align: z.enum(['left', 'center', 'right', 'justify']).optional(),
        style: z.string().optional(),
        keep_with_next: z.boolean().optional(),
        line_spacing: z.number().min(0.5).max(5).optional(),
        space_before: z.number().min(0).max(200).optional(),
        space_after: z.number().min(0).max(200).optional(),
        first_line_indent_cm: z.number().min(-5).max(10).optional(),
        list_type: z.enum(['numbered', 'bullet', 'none']).optional(),
        comment: z.string().optional(),
        enabled: z.boolean().optional(),
        rows: z.number().int().min(1).max(100).optional(),
        cols: z.number().int().min(1).max(30).optional(),
        data: z.array(z.array(z.string())).optional(),
        col_widths: z.array(z.number().positive()).optional(),
        table_auto_fit: z.enum(['content', 'window', 'fixed']).optional(),
        header_bold: z.boolean().optional(),
        header_bg: z.string().optional(),
        table_index: z.number().int().min(1).optional(),
        table_op: z.enum(['add_row', 'delete_row', 'set_cell', 'set_col_widths', 'auto_fit', 'style_row']).optional(),
        row: z.number().int().min(1).optional(),
        col: z.number().int().min(1).optional(),
        row_values: z.array(z.string()).optional(),
        sheet: z.string().optional(),
        cell: z.string().optional(),
        range: z.string().optional(),
        value: z.string().optional(),
        number_format: z.string().optional(),
        auto_fit: z.boolean().optional(),
        slide: z.number().int().min(1).optional(),
        title: z.string().optional(),
        body: z.string().optional(),
        notes: z.string().optional(),
      },
    },
    async (args) => {
      try {
        const res = await broker.applyEdit({
          action: args.action,
          text: args.text,
          typingDelayMs: args.typing_delay_ms,
          url: args.url,
          find: args.find,
          replace: args.replace,
          replaceAll: Boolean(args.replace_all),
          bold: args.bold,
          italic: args.italic,
          underline: args.underline,
          fontName: args.font_name,
          fontSize: args.font_size,
          color: args.color,
          bgColor: args.bg_color,
          align: args.align,
          style: args.style,
          keepWithNext: args.keep_with_next,
          lineSpacing: args.line_spacing,
          spaceBefore: args.space_before,
          spaceAfter: args.space_after,
          firstLineIndentCm: args.first_line_indent_cm,
          listType: args.list_type,
          comment: args.comment,
          enabled: args.enabled,
          rows: args.rows,
          cols: args.cols,
          data: args.data,
          colWidths: args.col_widths,
          tableAutoFit: args.table_auto_fit,
          headerBold: args.header_bold,
          headerBg: args.header_bg,
          tableIndex: args.table_index,
          tableOp: args.table_op,
          row: args.row,
          col: args.col,
          rowValues: args.row_values,
          sheet: args.sheet,
          cell: args.cell,
          range: args.range,
          value: args.value,
          numberFormat: args.number_format,
          autoFit: Boolean(args.auto_fit),
          slide: args.slide,
          title: args.title,
          body: args.body,
          notes: args.notes,
        });
        return okResult(`Applied "${args.action}" to live document. Result: ${JSON.stringify(res.result)}`, res);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_batch',
    {
      title: 'Execute Multiple Document Steps in One Fast Batch',
      description:
        'Execute an ordered sequence of up to 30 live document operations ("navigate", "edit", "click_ui", "sleep_ms") in a single call while keeping cursor animations, auto-scroll, and Stop interception active. Each step uses the fields of docpane_navigate / docpane_apply_edit / docpane_click_ui plus "tool".',
      inputSchema: {
        steps: z.array(
          z.object({
            tool: z.enum(['navigate', 'edit', 'click_ui', 'sleep_ms']),
          }).passthrough()
        ).min(1).max(30),
        stop_on_error: z.boolean().optional().describe('Stop the batch immediately on the first failed step (default: true).'),
      },
    },
    async ({ steps, stop_on_error } = {}) => {
      try {
        const res = await broker.runBatch({ steps, stopOnError: stop_on_error !== false });
        if (res.stopped) {
          return {
            isError: true,
            content: [{ type: 'text', text: `Batch stopped by user after ${res.completed}/${res.total} steps (USER_STOPPED).` }],
            structuredContent: res,
          };
        }
        return okResult(
          `Executed batch: ${res.completed}/${res.total} steps succeeded.`,
          res
        );
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_save',
    {
      title: 'Save Open Document',
      description: 'Atomically save the open desktop document to disk with SHA-256 external-conflict detection and automatic session backup.',
      inputSchema: {
        save_as_path: z.string().optional(),
        force: z.boolean().optional(),
      },
    },
    async ({ save_as_path, force } = {}) => {
      try {
        const res = await broker.save({ saveAsPath: save_as_path || null, force: Boolean(force) });
        return okResult(`Saved "${res.path}" (sha256=${res.sha256.slice(0, 12)}...).`, res);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_export_pdf',
    {
      title: 'Export Document to PDF',
      description:
        'Export the currently open document—or a local file passed via "path"—to PDF. For .docx files, uses native headless OxDocx when available (zero MS Word/LibreOffice dependency, with optional PDF/A-2b and All Markup flags) and gracefully falls back to Office or LibreOffice.',
      inputSchema: {
        path: z.string().optional().describe('Optional path to a local .docx, .doc, .xlsx, or .pptx file to export directly without an open desktop session. Omit to export the currently open document.'),
        output_path: z.string().optional().describe('Optional destination PDF path. Defaults to <source>.pdf next to the source document.'),
        engine: z.enum(['auto', 'oxdocx', 'office', 'libreoffice']).optional().describe('PDF engine for .docx export (default: DOCPANE_DOCX_ENGINE or "auto").'),
        pdfA: z.boolean().optional().describe('Export archival PDF/A-2b (ISO 19005-2) via OxDocx.'),
        pdf_a: z.boolean().optional().describe('Alias for pdfA: export archival PDF/A-2b (ISO 19005-2) via OxDocx.'),
        revisions: z.enum(['accept', 'reject', 'markup', 'markup-format']).optional().describe('Track Changes rendering mode via OxDocx (default: "accept"; use "markup" for All Markup).'),
        comments: z.enum(['hide', 'inline', 'endnotes', 'margin']).optional().describe('Comment rendering mode via OxDocx (default: "hide"; use "margin" for Word-style margin callout cards).'),
        evalFields: z.boolean().optional().describe('Refresh supported dynamic fields via OxDocx.'),
        eval_fields: z.boolean().optional().describe('Alias for evalFields: refresh supported dynamic fields via OxDocx.'),
      },
    },
    async ({ path: filePath, output_path, engine, pdfA, pdf_a, revisions, comments, evalFields, eval_fields } = {}) => {
      try {
        const res = await broker.exportPdf({
          filePath: filePath || null,
          outputPath: output_path || null,
          engine: engine || null,
          pdfA: pdfA ?? pdf_a,
          revisions,
          comments,
          evalFields: evalFields ?? eval_fields,
        });
        const timing = Number.isFinite(res.durationMs) ? `, ${res.durationMs}ms` : '';
        const eng = res.engine ? `, engine=${res.engine}` : '';
        return okResult(`Exported PDF to "${res.pdfPath}" (${res.bytes} bytes${eng}${timing}).`, res);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_close',
    {
      title: 'Close Open Document',
      description: 'Close the active document cleanly. Refuses to discard unsaved edits unless discard=true.',
      inputSchema: {
        discard: z.boolean().optional(),
      },
    },
    async ({ discard } = {}) => {
      try {
        const res = await broker.close({ discard: Boolean(discard) });
        const text = res.closed
          ? 'Closed document.'
          : 'Document has unsaved edits. Save first or pass discard=true.';
        return okResult(text, res);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  // App-only tools (called exclusively by the MCP App UI)

  server.registerTool(
    'docpane_ui_list_files',
    {
      title: 'List Workspace Documents (UI)',
      description: 'List .docx, .doc, .xlsx, and .pptx files in a directory and recent history.',
      inputSchema: { dir: z.string().optional() },
      _meta: APP_ONLY_META,
    },
    async ({ dir } = {}) => {
      try {
        return okResult('Workspace files listed', broker.listWorkspaceFiles(dir || process.cwd()));
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_open_file',
    {
      title: 'Open File from UI',
      description: 'Open a document initiated by the DocPane UI or inline document card.',
      inputSchema: {
        path: z.string().optional(),
        preview_id: z.string().optional(),
        display_mode: z.enum(['docked', 'popout']).optional(),
        from_card: z.boolean().optional(),
        fallback_popout: z.boolean().optional(),
      },
      _meta: APP_ONLY_META,
    },
    async ({ path: filePath, preview_id, display_mode, from_card, fallback_popout }) => {
      try {
        let targetPath = filePath;
        if (!targetPath && preview_id) {
          const job = broker.preview.getJob(preview_id);
          targetPath = job?.path || job?.sourceFile || '';
        }
        const st = await broker.open(targetPath, {
          displayMode: display_mode || null,
          fromUi: !from_card,
          fallbackPopout: Boolean(fallback_popout),
        });
        return okResult(`Opened ${st.name}`, st);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_view_file',
    {
      title: 'DocPane File Viewer',
      description: 'Host-invoked custom file viewer entrypoint for .docx, .doc, .xlsx, and .pptx files in the Antigravity side panel.',
      inputSchema: {
        file: z.object({
          name: z.string().optional(),
          resourceUri: z.string().optional(),
          uri: z.string().optional(),
          path: z.string().optional(),
        }).passthrough().optional(),
      },
      _meta: FILE_VIEWER_META,
    },
    async ({ file } = {}) => {
      try {
        let explicitPath = null;
        if (file?.path && fs.existsSync(file.path)) {
          explicitPath = path.resolve(file.path);
        } else if (typeof file?.uri === 'string' && file.uri.startsWith('file://')) {
          try {
            const p = fileURLToPath(file.uri);
            if (fs.existsSync(p)) explicitPath = path.resolve(p);
          } catch {}
        }
        const name = file?.name || (explicitPath ? path.basename(explicitPath) : '');
        const matches = name ? broker.findByName(name) : [];
        if (explicitPath && !matches.some(m => m.path.toLowerCase() === explicitPath.toLowerCase())) {
          try {
            const info = broker.registerPath(explicitPath, 'host');
            matches.unshift({
              path: info.path,
              name: info.name,
              extension: info.extension,
              kind: info.kind,
              size: info.size,
              mtime: info.mtime,
              source: 'host',
              ageMs: 0,
            });
          } catch {}
        }
        const st = await broker.status();
        return okResult(
          `DocPane file viewer for ${name || 'document'}`,
          {
            ...st,
            viewerFile: file || null,
            matchedPaths: matches,
          }
        );
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_register_path',
    {
      title: 'Register Document Path for File Viewer (UI)',
      description: 'Remember an exact local file path before invoking host toggle-aux-pane(fileView) so the custom file viewer resolves the original file on disk.',
      inputSchema: {
        path: z.string(),
        source: z.string().optional(),
      },
      _meta: APP_ONLY_META,
    },
    async ({ path: filePath, source } = {}) => {
      try {
        const res = broker.registerPath(filePath, source || 'card');
        return okResult(`Registered ${res.name}`, res);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_find_name',
    {
      title: 'Find Local Document by Filename (UI)',
      description: 'Resolve candidate disk paths for a filename opened via host file viewer.',
      inputSchema: {
        name: z.string(),
      },
      _meta: APP_ONLY_META,
    },
    async ({ name } = {}) => {
      try {
        const matches = broker.findByName(name || '');
        return okResult(`Found ${matches.length} candidate(s) for ${name}`, { name, matches });
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_preview',
    {
      title: 'Prepare DOM Preview (UI)',
      description: 'Convert a local Office document to a cached PDF and prepare fast DOM page previews without flashing desktop windows.',
      inputSchema: {
        path: z.string(),
        wait_ms: z.number().int().min(0).max(30000).optional(),
        force: z.boolean().optional(),
        live: z.boolean().optional(),
      },
      _meta: APP_ONLY_META,
    },
    async ({ path: filePath, wait_ms, force, live } = {}) => {
      try {
        const res = await broker.previewFile(filePath, {
          waitReadyMs: wait_ms ?? 4500,
          force: Boolean(force),
          live: Boolean(live),
        });
        return okResult(`Preview ${res.status}: ${res.name} (${res.pageCount} pages)`, res);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_preview_status',
    {
      title: 'Get DOM Preview Status (UI)',
      description: 'Poll status of a background document preview conversion.',
      inputSchema: {
        preview_id: z.string(),
      },
      _meta: APP_ONLY_META,
    },
    async ({ preview_id } = {}) => {
      try {
        const res = {
          ...broker.preview.getStatus(preview_id),
          bridge: broker.publicBridgeInfo(),
        };
        return okResult(`Preview ${res.status}`, res);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_preview_upload_blob',
    {
      title: 'Prepare DOM Preview from Uploaded Blob (UI)',
      description: 'Accept base64 bytes read via antigravity-file://, match against candidate disk paths by SHA-256 when possible, and prepare DOM preview.',
      inputSchema: {
        name: z.string(),
        base64: z.string(),
        candidate_paths: z.array(z.string()).optional(),
        wait_ms: z.number().int().min(0).max(30000).optional(),
      },
      _meta: APP_ONLY_META,
    },
    async ({ name, base64, candidate_paths, wait_ms } = {}) => {
      try {
        const buf = Buffer.from(String(base64 || ''), 'base64');
        const res = await broker.resolveUploadedBlob(name || 'document.docx', buf, {
          candidatePaths: candidate_paths || [],
          waitReadyMs: wait_ms ?? 4500,
        });
        return okResult(`Preview ${res.status}: ${res.name}`, res);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_export_preview_pdf',
    {
      title: 'Save Cached Preview as PDF (UI)',
      description: 'Copy the already-rendered preview PDF next to the document without launching Office again.',
      inputSchema: {
        preview_id: z.string(),
        output_path: z.string().optional(),
      },
      _meta: APP_ONLY_META,
    },
    async ({ preview_id, output_path } = {}) => {
      try {
        const res = await broker.preview.exportPreviewPdf(preview_id, output_path || null);
        return okResult(`Exported PDF: ${res.pdfPath}`, res);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_open_system',
    {
      title: 'Open Original File in System App (UI)',
      description: 'Open the original document file directly in the default OS application (or reveal it in File Explorer) without starting a DocPane co-editing session.',
      inputSchema: {
        path: z.string(),
        reveal: z.boolean().optional(),
      },
      _meta: APP_ONLY_META,
    },
    async ({ path: filePath, reveal } = {}) => {
      try {
        const res = broker.openInSystem(filePath, { reveal: Boolean(reveal) });
        return okResult(reveal ? `Revealed ${res.name}` : `Opened ${res.name} in system app`, res);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_sync_bounds',
    {
      title: 'Sync Native Window Bounds (UI)',
      description: 'Position, resize, hide, or pop out the owned native desktop editor window to match the DocPane slot.',
      inputSchema: {
        pointer: z.object({
          screenX: z.number(),
          screenY: z.number(),
          offsetX: z.number(),
          offsetY: z.number(),
          dpr: z.number().optional(),
        }).nullable().optional(),
        screen_rect: z.object({
          left: z.number(),
          top: z.number(),
          right: z.number(),
          bottom: z.number(),
        }).nullable().optional(),
        slot_size: z.object({
          width: z.number(),
          height: z.number(),
          topInIframe: z.number().optional(),
          bottomInIframe: z.number().optional(),
          dpr: z.number().optional(),
        }).nullable().optional(),
        visible: z.boolean().optional(),
        mode: z.enum(['docked', 'popout', 'hidden']).nullable().optional(),
      },
      _meta: APP_ONLY_META,
    },
    async ({ pointer, screen_rect, slot_size, visible, mode } = {}) => {
      try {
        const st = await broker.syncBounds({
          pointer: pointer || null,
          screenRect: screen_rect || null,
          slotSize: slot_size || null,
          visible: visible !== false,
          mode: mode || null,
        });
        return okResult('Synced bounds', st);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_heartbeat',
    {
      title: 'DocPane UI Heartbeat',
      description: 'Keep-alive heartbeat and dirty/stats polling from the MCP App view.',
      inputSchema: { visible: z.boolean().optional() },
      _meta: APP_ONLY_META,
    },
    async ({ visible } = {}) => {
      try {
        const st = await broker.heartbeat({ visible: visible !== false });
        return okResult('ok', st);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_save',
    {
      title: 'Save Document (UI)',
      description: 'Save the open document from the UI toolbar.',
      inputSchema: { save_as_path: z.string().optional(), force: z.boolean().optional() },
      _meta: APP_ONLY_META,
    },
    async ({ save_as_path, force } = {}) => {
      try {
        return okResult('Saved', await broker.save({ saveAsPath: save_as_path || null, force: Boolean(force) }));
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_export_pdf',
    {
      title: 'Export PDF (UI)',
      description: 'Export the open document to PDF from the UI toolbar.',
      inputSchema: {},
      _meta: APP_ONLY_META,
    },
    async () => {
      try {
        const res = await broker.exportPdf(null);
        return okResult(`Exported PDF: ${res.pdfPath}`, res);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_close',
    {
      title: 'Close Document (UI)',
      description: 'Close the open document from the UI toolbar.',
      inputSchema: { discard: z.boolean().optional() },
      _meta: APP_ONLY_META,
    },
    async ({ discard } = {}) => {
      try {
        const res = await broker.close({ discard: Boolean(discard) });
        return okResult(res.closed ? 'Closed' : 'Needs confirmation', res);
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_get_selection',
    {
      title: 'Read Selection (UI)',
      description: 'Fetch active selection from the open document so the UI can attach it to chat context.',
      inputSchema: {},
      _meta: APP_ONLY_META,
    },
    async () => {
      try {
        return okResult('Selection read', await broker.readSelection());
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_agent_stop',
    {
      title: 'Stop AI Agent Control (UI)',
      description: 'Immediately stop/pause automated AI agent actions in DocPane and hand control back to the user.',
      inputSchema: {},
      _meta: APP_ONLY_META,
    },
    async () => {
      try {
        return okResult('Agent paused by user', broker.stopAgent());
      } catch (err) {
        return errResult(err);
      }
    }
  );

  server.registerTool(
    'docpane_ui_agent_resume',
    {
      title: 'Resume AI Agent Control (UI)',
      description: 'Allow the AI agent to resume interactive actions in DocPane.',
      inputSchema: {},
      _meta: APP_ONLY_META,
    },
    async () => {
      try {
        return okResult('Agent resumed', broker.resumeAgent());
      } catch (err) {
        return errResult(err);
      }
    }
  );

  return { server, broker };
}

async function main() {
  const dataDir = parseDataDir(process.argv.slice(2));
  const { server, broker } = createDocPaneServer({ dataDir });
  const transport = new StdioServerTransport();
  let bridge = null;
  try {
    bridge = await startSidecarBridge({ broker, dataDir });
  } catch (err) {
    process.stderr.write(`docpane-mcp sidecar bridge warning: ${err?.message || err}\n`);
  }

  let shuttingDown = false;
  const shutdown = async () => {
    if (shuttingDown) return;
    shuttingDown = true;
    await bridge?.close().catch(() => {});
    await broker.dispose().catch(() => {});
    process.exit(0);
  };
  process.on('SIGINT', shutdown);
  process.on('SIGTERM', shutdown);
  process.stdin.on('end', shutdown);

  await server.connect(transport);
}

const isMain = process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url);
if (isMain) {
  main().catch(err => {
    process.stderr.write(`docpane-mcp fatal: ${err?.stack || err}\n`);
    process.exit(1);
  });
}
