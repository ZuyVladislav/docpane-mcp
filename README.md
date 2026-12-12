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

- **Native File Viewer & DOM Preview:** Converts `.docx`, `.doc`, `.xlsx`, and `.pptx` locally via headless Office COM or LibreOffice to a cached PDF, rendering lazy PNG pages, selectable text layers, and full-document search directly inside the host webview with smooth zoom and scrolling.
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

## Requirements

- **Node.js:** `20+`
- **Installed local desktop office suite:**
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
| `DOCPANE_BACKEND` | `auto` (default), `msoffice`, `libreoffice`, `macos-office` |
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
| `docpane_status` | Active document path, dirty flag, page/table/sheet/slide stats, and detected office suites |
| `docpane_screenshot` | Capture PNG screenshot of the full editor window or document canvas (`area="document"`) |
| `docpane_inspect_ui` | List visible Ribbon tabs, buttons, and UI controls via Windows UI Automation |
| `docpane_click_ui` | Smoothly move the visual pointer and activate a Ribbon control by name or coordinates |
| `docpane_navigate` | Jump to a page, paragraph, found text, Excel sheet/cell/range, or PowerPoint slide |
| `docpane_read_selection` | Read the text currently highlighted by the user cursor |
| `docpane_read_content` | Read live text, active Excel cells, or PowerPoint slide contents (including unsaved edits) |
| `docpane_apply_edit` | Live edit, format, table edit, comment, track changes, Excel range, or slide update with Undo support |
| `docpane_batch` | Execute up to 30 ordered `navigate` / `edit` / `click_ui` / `sleep_ms` steps in one call |
| `docpane_save` | Atomically save back to disk with SHA-256 external modification check |
| `docpane_export_pdf` | Export the active document to PDF |
| `docpane_close` | Close the session (guards unsaved edits unless `discard=true`) |

*(Plus internal `ui://` app-only bridge tools with `visibility: ["app"]`.)*

---

## Known Constraints

- Pure Wayland sessions on Linux fall back to popout windows because Wayland restricts arbitrary client-side global window positioning.
- Windows PowerPoint allows a single COM instance per desktop session; close standalone PowerPoint before opening a `.pptx` in live mode (DOM preview runs separately, and LibreOffice Impress has no single-instance restriction).

## License

Licensed under the [Apache License 2.0](LICENSE).
