# DocPane MCP

> **Кроссплатформенный MCP и MCP App (`SEP-1865`) сервер для DOM-превью и живого совместного редактирования локальных `.docx`, `.doc`, `.xlsx` и `.pptx` через установленный на ПК офисный пакет - без единого патча бинарников IDE.**

[English version](README.md)

[![License: Apache-2.0](https://img.shields.io/badge/License-Apache--2.0-blue.svg)](LICENSE)
[![Protocol: MCP & SEP-1865](https://img.shields.io/badge/Protocol-MCP%20%2B%20SEP--1865-2563EB.svg)](#архитектура)
[![Node.js: >=20](https://img.shields.io/badge/Node.js-%3E%3D20-339933.svg)](#требования)

> **Примечание о товарных знаках:** DocPane MCP - независимый open-source проект. Он не включает в себя, не модифицирует и не распространяет стороннее офисное ПО. Microsoft, Word, Excel и PowerPoint являются товарными знаками Microsoft Corporation. LibreOffice является товарным знаком The Document Foundation.

---

## Зачем нужен DocPane MCP

В обычных ИИ-IDE и MCP-клиентах неудобно работать со сложными офисными документами бок о бок: пропадает точная пагинация, формулы, рецензирование и таблицы.

**DocPane MCP (`v0.5.0`)** объединяет быстрый веб-просмотр и живой нативный мост к вашему настольному офису полностью локально:

- **Встроенный просмотрщик и DOM-превью:** конвертирует `.docx`, `.doc`, `.xlsx` и `.pptx` локально через Office COM или LibreOffice в кэшированный PDF и отдает быстрые ленивые PNG-страницы, текстовый слой и поиск по всему документу внутри IDE.
- **Живой мост к настольному редактору (в 1 клик из превью или через MCP):**
  - **Windows:** C++17 Win32/COM хост (`native/office-host.cpp`) для Microsoft Word, Excel и PowerPoint с автоматическим fallback на LibreOffice UNO. Пристыкованный режим использует `GWLP_HWNDPARENT` (без `WS_CHILD` / `SetParent`), сохраняя родную ленту Ribbon, формулы OMML и стек отмены `Ctrl+Z`.
  - **Linux:** Python LibreOffice UNO хост (`native/libreoffice-host.py`) для X11/XWayland и popout на Wayland.
  - **macOS:** Node.js JXA хост (`native/macos-office-host.mjs`) с fallback на LibreOffice UNO.
- **Безопасная сессия и защита от макросов:** правки идут в изолированной сессионной копии с атомарным сохранением на диск, SHA-256 проверкой внешних изменений, ретраями блокировок и бэкапом ревизий. Выполнение макросов отключено (`AutomationSecurity = ForceDisable` / `MacroExecutionMode = NEVER_EXECUTE`).

---

## Архитектура

1. **MCP + MCP Apps сервер (`src/server.mjs`):** регистрирует 14 основных инструментов и служебные UI-инструменты (`ui://docpane/app.html`, `ui://docpane/file-viewer.html`, `ui://docpane/card.html`), динамически разрешая локальный мост в `_meta.ui.csp`.
2. **Локальный HTTP-мост (`src/bridge.mjs`):** слушает `127.0.0.1:0` с одноразовым 256-битным `Bearer`-токеном (`timingSafeEqual`), отдавая страницы превью, текстовый слой и поиск.
3. **Sidecar-сервер (`sidecars/pane/server.mjs`):** опциональная `AUX_PANE` панель для Antigravity, проксирующая `/api/*` к активному мосту.

---

## Требования

- **Node.js:** `20+`
- **Локальный офисный пакет:**
  - **Windows:** Microsoft Office (`2016` / `2019` / `2021` / `2024` / `365`) или LibreOffice
  - **Linux:** `libreoffice-writer`, `libreoffice-calc`, `libreoffice-impress`, `python3-uno`
  - **macOS:** Microsoft Office для Mac или LibreOffice
- **Опционально (текстовый слой и поиск):** Python 3 с PyMuPDF (`pymupdf`); поддерживается fallback на `pypdfium2`, Poppler (`pdftoppm`) или встроенный `Windows.Data.Pdf`.

---

## Установка и сборка

### 1. Плагин Antigravity

```bash
git clone https://github.com/ZuyVladislav/docpane-mcp.git ~/.gemini/config/plugins/docpane-mcp
cd ~/.gemini/config/plugins/docpane-mcp
npm install
npm run build
npm test
```

Включите `"docpane-mcp": { "enabled": true }` в `~/.gemini/config/config.json` и выполните `Developer: Reload Window` (или перезапустите Antigravity).

### 2. Стандартные MCP-клиенты (Claude Desktop, Cursor, VS Code, Codex CLI и др.)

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

### Основные MCP-инструменты

- `docpane_card` - компактная кликабельная карточка документа прямо в чате
- `docpane_open`, `docpane_status`, `docpane_close` - открытие (`docked` / `popout` / `hidden`), статус и безопасное закрытие с проверкой несохраненных правок
- `docpane_screenshot`, `docpane_inspect_ui`, `docpane_click_ui` - визуальный скриншот и работа с лентой Ribbon через UI Automation
- `docpane_navigate`, `docpane_read_selection`, `docpane_read_content` - переходы к страницам/абзацам/ячейкам/слайдам, чтение выделения пользователя и живого содержимого
- `docpane_apply_edit`, `docpane_batch`, `docpane_save`, `docpane_export_pdf` - живые правки с сохранением `Ctrl+Z`, пакеты до 30 шагов, атомарная запись с проверкой SHA-256 и экспорт в PDF

## Лицензия

[Apache License 2.0](LICENSE).
