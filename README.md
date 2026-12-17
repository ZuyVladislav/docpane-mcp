# DocPane MCP

> **Cross-platform MCP & MCP App (`SEP-1865`) server for DOM preview and live desktop co-editing of local `.docx`, `.doc`, `.xlsx`, and `.pptx` documents through locally installed desktop office suites — with zero IDE binary patches.**

[Русская версия](README.ru.md)

[![License: Apache-2.0](https://img.shields.io/badge/License-Apache--2.0-blue.svg)](LICENSE)
[![Protocol: MCP & SEP-1865](https://img.shields.io/badge/Protocol-MCP%20%2B%20SEP--1865-2563EB.svg)](#architecture)
[![Node.js: >=20](https://img.shields.io/badge/Node.js-%3E%3D20-339933.svg)](#requirements)
[![docpane-mcp MCP server on Glama](https://glama.ai/mcp/servers/ZuyVladislav/docpane-mcp/badges/score.svg)](https://glama.ai/mcp/servers/ZuyVladislav/docpane-mcp)

> **Trademark notice:** DocPane MCP is an independent open-source project. It does not bundle, modify, or redistribute third-party office software. Microsoft, Word, Excel, and PowerPoint are trademarks of Microsoft Corporation. LibreOffice is a trademark of The Document Foundation.

---

## Why DocPane MCP

AI IDEs and MCP clients lack a fast side-by-side workspace for real Office documents where both the user and the assistant can inspect exact pagination, select text, click Ribbon controls, and save changes without corrupting equations, Track Changes, or complex layouts.

**DocPane MCP (`v0.5.0`)** combines a smooth web preview with a native live desktop bridge running 100% locally:

- **Native File Viewer & DOM Preview:** Converts `.docx` natively via headless **[OxDocx](https://github.com/ZuyVladislav/oxdocx)** (zero MS Word or LibreOffice required) with automatic fallback to headless Office COM or LibreOffice for `.doc`, `.xlsx`, `.pptx`, or unsaved live edits. Renders lazy PNG pages, selectable text layers, and full-document search directly inside the host webview with smooth zoom and scrolling.
- **Live Desktop Editor Bridge (1-Click from Preview or via MCP Tools):**
  - **Windows:** C++17 Win32/COM host (`native/office-host.cpp`) driving Microsoft Word, Excel, or PowerPoint with automatic LibreOffice UNO fallback. Borderless docked mode attaches via `GWLP_HWNDPARENT` (never `WS_CHILD` / `SetParent`) so the native Ribbon, OMML equations, and `Ctrl+Z` undo stack remain intact; standalone popout mode places a regular window beside the IDE or terminal.
  - **Linux:** Python LibreOffice UNO host (`native/libreoffice-host.py`) with X11/XWayland borderless overlay and Wayland popout fallback.
  - **macOS:** Node.js JXA host (`native/macos-office-host.mjs`) with LibreOffice UNO fallback.
- **Safe Session Handling & Macro Guard:** Edits run in an isolated session copy and save atomically back to disk with SHA-256 external modification conflict detection, lock retries, and revision backups. Macros are strictly disabled (`AutomationSecurity = ForceDisable` / `MacroExecutionMode = NEVER_EXECUTE`).

---

## Architecture

1. **MCP + MCP Apps Server (`src/server.mjs`):** Exposes 14 model/entrypoint tools and `app`-only UI tools (`ui://docpane/app.html`, `ui://docpane/file-viewer.html`, `ui://docpane/card.html`), dynamically whitelisting the local HTTP bridge origin in `_meta.ui.csp`.
2. **Local Authenticated Bridge (`src/bridge.mjs`):** Binds to `127.0.0.1:0` with a per-session 256-bit `Bearer` token (`timingSafeEqual`), serving lazy preview pages (`/api/preview/:id/page/:page`), text layers, search, and UI actions.
3. **Sidecar Server (`sidecars/pane/server.mjs`):** Optional `AUX_PANE` web host for Antigravity that serves the built UI bundle and proxies authenticated `/api/*` requests to the active local bridge.

---

## Native `.docx` Mode with OxDocx (Zero Word / LibreOffice)

DocPane MCP integrates with **[OxDocx](https://github.com/ZuyVladislav/oxdocx)** (`src/oxdocx-backend.mjs`) for instant headless `.docx` preview and PDF export — including archival **PDF/A-2b** (`pdfA: true`) and **All Markup** Track Changes + Word-style margin comments (`revisions: "markup"`, `comments: "margin"`) — without installing Microsoft Office or LibreOffice.

### How Engine Routing Works (`DOCPANE_DOCX_ENGINE`)

- **Binary auto-detection:** Checks `DOCPANE_OXDOCX_BIN` -> `OXDOCX_BIN` -> `oxdocx` / `oxdocx.exe` on `PATH` and caches availability + version (`oxdocx --version`).
- **`auto` (default):**
  - Uses native `oxdocx` for `.docx` read-only previews and PDF exports (both direct `docpane_export_pdf({ path })` and clean open sessions) with zero Office startup overhead.
  - Automatically falls back to Microsoft Office or LibreOffice when `oxdocx` is not installed, when handling `.doc` / `.xlsx` / `.pptx` files, or when an open `.docx` has unsaved live co-editing changes in Word.
- **`oxdocx` / `office` / `libreoffice`:** Pins `.docx` preview and PDF export strictly to the chosen backend.
- **Diagnostics:** `docpane_status` reports `oxdocx` availability, binary version, and the active `.docx` engine (`docxEngine`, `probe.oxdocx`, `probe.docxEngine`).

```json
{
  "mcpServers": {
    "docpane": {
      "command": "node",
      "args": ["/absolute/path/to/docpane-mcp/src/server.mjs"],
      "env": {
        "DOCPANE_DOCX_ENGINE": "auto",
        "OXDOCX_BIN": "/usr/local/bin/oxdocx"
      }
    }
  }
}
```

---

## Requirements

- **Node.js:** `20+`
- **For instant `.docx` preview & PDF without Office (optional, recommended):** **[OxDocx](https://github.com/ZuyVladislav/oxdocx)** binary on `PATH` (or via `DOCPANE_OXDOCX_BIN` / `OXDOCX_BIN`).
- **For live desktop co-editing and `.doc` / `.xlsx` / `.pptx`:**
  - **Windows:** Microsoft Office (`2016` / `2019` / `2021` / `2024` / `365`) or LibreOffice
  - **Linux:** `libreoffice-writer`, `libreoffice-calc`, `libreoffice-impress`, `python3-uno`
  - **macOS:** Microsoft Office for Mac or LibreOffice
- **Optional (DOM preview text layer & search):** Python 3 with PyMuPDF (`pymupdf`); falls back to `pypdfium2`, Poppler (`pdftoppm`), or built-in `Windows.Data.Pdf`.
- **Optional (rebuild `bin/office-host.exe` on Windows):** Visual Studio 2022 or Build Tools with C++ x64 desktop workload.

---

## Installation

### 1. Antigravity Plugin

```bash
git clone https://github.com/ZuyVladislav/docpane-mcp.git ~/.gemini/config/plugins/docpane-mcp
cd ~/.gemini/config/plugins/docpane-mcp
npm install
npm run build
npm test
```

Enable `"docpane-mcp": { "enabled": true }` under `"plugins"` in `~/.gemini/config/config.json`, then run `Developer: Reload Window` (or restart Antigravity) to activate the MCP server, custom `.docx`/`.doc`/`.xlsx`/`.pptx` file viewer, and `DocPane` sidecar.

### 2. Standard MCP Clients (Claude Desktop, Cursor, VS Code, Codex CLI, etc.)

```json
{
  "mcpServers": {
    "docpane": {
      "command": "node",
      "args": ["/absolute/path/to/docpane-mcp/src/server.mjs"]
    }
  }
}
```

### Optional Environment Variables

| Variable | Purpose |
| --- | --- |
| `DOCPANE_DOCX_ENGINE` | `.docx` preview & PDF engine: `auto` (default), `oxdocx`, `office`, `libreoffice` |
| `DOCPANE_OXDOCX_BIN` | Explicit path to the `oxdocx` binary (highest priority) |
| `OXDOCX_BIN` | Fallback path to the `oxdocx` binary before searching `PATH` |
| `DOCPANE_OXDOCX_TIMEOUT_MS` | OxDocx conversion timeout in milliseconds (default: `60000`) |
| `DOCPANE_OXDOCX_PURE_RUST` | Set to `1` to pass `--pure-rust` to OxDocx (portable mode without Windows system fonts) |
| `DOCPANE_OXDOCX_FONT_DIR` | Optional font directory passed to OxDocx via `--font-dir` |
| `DOCPANE_BACKEND` | Live desktop editor backend: `auto` (default), `msoffice`, `libreoffice`, `macos-office` |
| `DOCPANE_DATA_DIR` | Session and preview cache directory (default: `~/.docpane-mcp`) |
| `DOCPANE_HOST_EXE` | Pin Windows docking to a specific host executable name |
| `DOCPANE_SOFFICE_BIN` | Custom LibreOffice `soffice` binary path |
| `DOCPANE_UNO_PYTHON` | Custom LibreOffice Python binary path |

---

## Exposed MCP Tools

| Tool | Description |
| --- | --- |
| `docpane_card` | Render a compact clickable document chip inline in chat |
| `docpane_open` | Open a `.docx`, `.doc`, `.xlsx`, or `.pptx` file (`docked` / `popout` / `hidden`) or list workspace files |
| `docpane_status` | Active document path, dirty flag, page/table/sheet/slide stats, OxDocx version, and active `.docx` engine |
| `docpane_screenshot` | Capture PNG screenshot of the full editor window or document canvas (`area="document"`) |
| `docpane_inspect_ui` | List visible Ribbon tabs, buttons, and UI controls via Windows UI Automation |
| `docpane_click_ui` | Smoothly move the visual pointer and activate a Ribbon control by name or coordinates |
| `docpane_navigate` | Jump to a page, paragraph, found text, Excel sheet/cell/range, or PowerPoint slide |
| `docpane_read_selection` | Read the text currently highlighted by the user cursor |
| `docpane_read_content` | Read live text, active Excel cells, or PowerPoint slide contents (including unsaved edits) |
| `docpane_apply_edit` | Live edit, format, table edit, comment, track changes, Excel range, or slide update with Undo support |
| `docpane_batch` | Execute up to 30 ordered `navigate` / `edit` / `click_ui` / `sleep_ms` steps in one call |
| `docpane_save` | Atomically save back to disk with SHA-256 external modification check |
| `docpane_export_pdf` | Export the active document (or a file passed via `path`) to PDF, with optional OxDocx flags (`engine`, `pdfA`, `revisions`, `comments`, `evalFields`) |
| `docpane_close` | Close the session (guards unsaved edits unless `discard=true`) |

*(Plus internal `ui://` app-only bridge tools with `visibility: ["app"]`.)*

---

## Known Constraints

- Pure Wayland sessions on Linux fall back to popout windows because Wayland restricts arbitrary client-side global window positioning.
- Windows PowerPoint allows a single COM instance per desktop session; close standalone PowerPoint before opening a `.pptx` in live mode (DOM preview runs separately, and LibreOffice Impress has no single-instance restriction).

## License

Licensed under the [Apache License 2.0](LICENSE).
