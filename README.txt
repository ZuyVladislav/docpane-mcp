DocPane MCP v0.5.0

Cross-platform MCP and MCP App (SEP-1865) server for previewing and
co-editing local .docx, .doc, .xlsx, and .pptx documents through locally
installed desktop office suites. Zero IDE binary patches.

License: Apache-2.0 (see LICENSE)

Trademark notice: DocPane MCP is an independent open-source project. It does
not bundle, modify, or redistribute third-party office software. Microsoft,
Word, Excel, and PowerPoint are trademarks of Microsoft Corporation. LibreOffice
is a trademark of The Document Foundation.


1. What it does
---------------
- Native file viewer & side-pane DOM preview:
  Converts .docx natively via headless OxDocx (https://github.com/ZuyVladislav/oxdocx)
  with zero Microsoft Office or LibreOffice dependency, and falls back
  automatically to headless Office COM or LibreOffice for .doc/.xlsx/.pptx or
  unsaved live edits. Renders fast lazy PNG pages, selectable text layers, and
  full-document search directly inside the host webview with smooth browser
  zoom and scrolling.
- Live desktop editor bridge (1 click from preview or via MCP tools):
  - Windows: C++17 Win32/COM host (native/office-host.cpp) driving Microsoft
    Word, Excel, or PowerPoint, with automatic LibreOffice UNO fallback. Docked
    borderless mode attaches via GWLP_HWNDPARENT (never WS_CHILD / SetParent)
    so the native Ribbon, equations, and Ctrl+Z stack remain intact. Standalone
    popout mode places a regular window beside the IDE or terminal.
  - Linux: Python LibreOffice UNO host (native/libreoffice-host.py) with
    X11/XWayland borderless overlay and Wayland popout mode.
  - macOS: Node.js JXA host (native/macos-office-host.mjs) with LibreOffice UNO
    fallback.
- Safe session handling:
  Edits happen in an isolated session copy, saved atomically back to the target
  file with SHA-256 external modification conflict detection, lock retries, and
  revision backups. Macros are disabled (AutomationSecurity = ForceDisable /
  MacroExecutionMode = NEVER_EXECUTE).


2. Requirements
---------------
- Node.js 20+
- Installed local desktop office suite:
  - Windows: Microsoft Office (2016/2019/2021/2024/365) or LibreOffice
  - Linux: libreoffice-writer, libreoffice-calc, libreoffice-impress, python3-uno
  - macOS: Microsoft Office for Mac or LibreOffice
- Optional for DOM preview text layer and document search:
  Python 3 with PyMuPDF (pymupdf). Falls back to pypdfium2, poppler (pdftoppm),
  or Windows built-in Windows.Data.Pdf for page rendering.
- Optional for rebuilding bin/office-host.exe on Windows:
  Visual Studio 2022 or Build Tools with C++ x64 desktop workload.


3. Build and test from source
-----------------------------
  git clone https://github.com/ZuyVladislav/docpane-mcp.git
  cd docpane-mcp
  npm install
  npm run build
  npm test


4. MCP configuration
--------------------
Standard stdio MCP server entry:

  {
    "mcpServers": {
      "docpane": {
        "command": "node",
        "args": ["/path/to/docpane-mcp/src/server.mjs"]
      }
    }
  }

Optional environment variables:
- DOCPANE_DOCX_ENGINE        auto (default), oxdocx, office, libreoffice
- DOCPANE_OXDOCX_BIN         explicit path to the oxdocx binary
- OXDOCX_BIN                 fallback path to the oxdocx binary before PATH
- DOCPANE_OXDOCX_TIMEOUT_MS  OxDocx conversion timeout in ms (default: 60000)
- DOCPANE_OXDOCX_PURE_RUST   set to 1 for portable --pure-rust mode
- DOCPANE_OXDOCX_FONT_DIR    optional font directory passed via --font-dir
- DOCPANE_BACKEND            auto (default), msoffice, libreoffice, macos-office
- DOCPANE_DATA_DIR           session/preview cache directory (default: ~/.docpane-mcp)
- DOCPANE_HOST_EXE           pin Windows docking to a specific host executable name
- DOCPANE_SOFFICE_BIN        custom LibreOffice soffice binary path
- DOCPANE_UNO_PYTHON         custom LibreOffice Python binary path

When installed as an IDE plugin with sidecar support (plugin.json,
mcp_config.json, sidecars/pane/sidecar.json), the custom file viewer registers
for .docx, .doc, .xlsx, and .pptx, and the sidecar pane connects to the local
authenticated HTTP bridge on 127.0.0.1.


5. Exposed MCP tools
--------------------
Model & entrypoint tools:
- docpane_card            Inline clickable chat card for a local document
- docpane_open            Open a document (docked / popout / hidden) or picker
- docpane_status          Active document path, dirty flag, stats, editor probe
- docpane_screenshot      Capture PNG screenshot of window or document canvas
- docpane_inspect_ui      List visible Ribbon controls via UI Automation
- docpane_click_ui        Activate a Ribbon control by name/type or coordinates
- docpane_navigate        Jump to page, paragraph, text, sheet, range, or slide
- docpane_read_selection  Read active user cursor selection
- docpane_read_content    Read document text, active sheet cells, or slide text
- docpane_apply_edit      Edit Word/Excel/PowerPoint content with undo support
- docpane_batch           Run up to 30 ordered navigate/edit/click_ui steps
- docpane_save            Atomic write back to disk with SHA-256 check
- docpane_export_pdf      Export active document (or local path) to PDF, with optional OxDocx flags (engine, pdfA, revisions, comments, evalFields)
- docpane_close           Close session (guards unsaved edits unless discard=true)

Internal UI tools (visibility: ["app"]):
- docpane_view_file, docpane_ui_preview, docpane_ui_preview_status,
  docpane_ui_preview_upload_blob, docpane_ui_export_preview_pdf,
  docpane_ui_register_path, docpane_ui_find_name, docpane_ui_list_files,
  docpane_ui_open_file, docpane_ui_open_system, docpane_ui_sync_bounds,
  docpane_ui_heartbeat, docpane_ui_save, docpane_ui_export_pdf,
  docpane_ui_close, docpane_ui_get_selection, docpane_ui_agent_stop,
  docpane_ui_agent_resume


6. Known constraints
--------------------
- Pure Wayland sessions on Linux fall back to popout windows because Wayland
  does not allow arbitrary client-side global window positioning.
- Windows PowerPoint allows a single COM instance per desktop session; close
  standalone PowerPoint before opening a .pptx in live mode (DOM preview runs
  separately; LibreOffice Impress has no single-instance restriction).
