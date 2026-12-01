#!/usr/bin/env python3
"""Persistent NDJSON PDF rasterizer & text-layer extractor for DocPane DOM preview.

Supports PyMuPDF (pymupdf / fitz) with full page rendering, normalized text-layer
extraction, and fast full-document search, plus pypdfium2 fallback for rasterization.
"""

import json
import os
import sys
import traceback
from collections import OrderedDict

ENGINE = None
pymupdf_mod = None
pdfium_mod = None

try:
    import pymupdf as _pymupdf  # type: ignore
    pymupdf_mod = _pymupdf
    ENGINE = "pymupdf"
except Exception:
    try:
        import fitz as _fitz  # type: ignore
        pymupdf_mod = _fitz
        ENGINE = "pymupdf"
    except Exception:
        try:
            import pypdfium2 as _pdfium  # type: ignore
            pdfium_mod = _pdfium
            ENGINE = "pypdfium2"
        except Exception:
            ENGINE = None


def emit(obj):
    sys.stdout.write(json.dumps(obj, ensure_ascii=False) + "\n")
    sys.stdout.flush()


class DocCache:
    def __init__(self, max_open=4):
        self.max_open = max_open
        self.items = OrderedDict()

    def _sig(self, pdf_path):
        st = os.stat(pdf_path)
        return (st.st_mtime_ns, st.st_size)

    def get(self, pdf_path):
        norm = os.path.abspath(pdf_path)
        sig = self._sig(norm)
        entry = self.items.get(norm)
        if entry is not None:
            if entry["sig"] == sig:
                self.items.move_to_end(norm)
                return entry["doc"]
            self.close(norm)
        if ENGINE == "pymupdf":
            doc = pymupdf_mod.open(norm)
        elif ENGINE == "pypdfium2":
            doc = pdfium_mod.PdfDocument(norm)
        else:
            raise RuntimeError("No Python PDF engine available (pymupdf or pypdfium2)")
        self.items[norm] = {"sig": sig, "doc": doc}
        while len(self.items) > self.max_open:
            _, oldest = self.items.popitem(last=False)
            try:
                oldest["doc"].close()
            except Exception:
                pass
        return doc

    def close(self, pdf_path=None):
        if pdf_path is None:
            while self.items:
                _, entry = self.items.popitem(last=False)
                try:
                    entry["doc"].close()
                except Exception:
                    pass
            return
        norm = os.path.abspath(pdf_path)
        entry = self.items.pop(norm, None)
        if entry is not None:
            try:
                entry["doc"].close()
            except Exception:
                pass


cache = DocCache(max_open=4)


def handle_info(req):
    pdf = req["pdf"]
    doc = cache.get(pdf)
    pages = []
    if ENGINE == "pymupdf":
        count = len(doc)
        for i in range(count):
            rect = doc[i].rect
            pages.append({
                "page": i + 1,
                "widthPt": round(float(rect.width), 2),
                "heightPt": round(float(rect.height), 2),
            })
        return {"pageCount": count, "pages": pages, "hasTextLayer": True, "engine": ENGINE}
    else:
        count = len(doc)
        for i in range(count):
            w, h = doc.get_page_size(i)
            pages.append({
                "page": i + 1,
                "widthPt": round(float(w), 2),
                "heightPt": round(float(h), 2),
            })
        return {"pageCount": count, "pages": pages, "hasTextLayer": False, "engine": ENGINE}


def handle_render(req):
    pdf = req["pdf"]
    page_num = int(req.get("page", 1))
    dpi = max(72, min(300, int(req.get("dpi", 150))))
    out_path = os.path.abspath(req["outPath"])
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    tmp_path = f"{out_path}.{os.getpid()}.tmp.png"

    doc = cache.get(pdf)
    count = len(doc)
    if page_num < 1 or page_num > count:
        raise ValueError(f"Page {page_num} out of range (1..{count})")

    scale = dpi / 72.0
    if ENGINE == "pymupdf":
        page = doc[page_num - 1]
        mat = pymupdf_mod.Matrix(scale, scale)
        pix = page.get_pixmap(matrix=mat, alpha=False)
        pix.save(tmp_path)
        width, height = int(pix.width), int(pix.height)
    else:
        page = doc[page_num - 1]
        bitmap = page.render(scale=scale)
        pil_img = bitmap.to_pil()
        pil_img.save(tmp_path, format="PNG")
        width, height = int(pil_img.width), int(pil_img.height)
        try:
            page.close()
        except Exception:
            pass

    os.replace(tmp_path, out_path)
    size = os.path.getsize(out_path)
    return {"page": page_num, "dpi": dpi, "width": width, "height": height, "bytes": size}


def handle_text(req):
    pdf = req["pdf"]
    page_num = int(req.get("page", 1))
    if ENGINE != "pymupdf":
        return {"page": page_num, "lines": []}
    doc = cache.get(pdf)
    count = len(doc)
    if page_num < 1 or page_num > count:
        raise ValueError(f"Page {page_num} out of range (1..{count})")
    page = doc[page_num - 1]
    rect = page.rect
    pw = float(rect.width) or 1.0
    ph = float(rect.height) or 1.0

    raw = page.get_text("dict")
    lines = []
    for block in raw.get("blocks", []):
        if block.get("type", 0) != 0:
            continue
        for line in block.get("lines", []):
            spans = line.get("spans", [])
            if not spans:
                continue
            text = "".join(s.get("text", "") for s in spans)
            if not text.strip():
                continue
            x0, y0, x1, y1 = line.get("bbox", (0, 0, 0, 0))
            w = max(0.0, x1 - x0)
            h = max(0.0, y1 - y0)
            if w <= 0.5 or h <= 0.5:
                continue
            lines.append({
                "x": round(x0 / pw, 5),
                "y": round(y0 / ph, 5),
                "w": round(w / pw, 5),
                "h": round(h / ph, 5),
                "t": text,
            })
    return {"page": page_num, "lines": lines}


def handle_search(req):
    pdf = req["pdf"]
    query = str(req.get("query", "")).strip()
    max_hits = max(1, min(1000, int(req.get("maxHits", 400))))
    if not query or ENGINE != "pymupdf":
        return {"query": query, "total": 0, "truncated": False, "hits": []}

    doc = cache.get(pdf)
    hits = []
    truncated = False
    for idx in range(len(doc)):
        page = doc[idx]
        rect = page.rect
        pw = float(rect.width) or 1.0
        ph = float(rect.height) or 1.0
        found = page.search_for(query)
        for r in found:
            if len(hits) >= max_hits:
                truncated = True
                break
            hits.append({
                "page": idx + 1,
                "x": round(float(r.x0) / pw, 5),
                "y": round(float(r.y0) / ph, 5),
                "w": round(max(0.002, float(r.x1 - r.x0) / pw), 5),
                "h": round(max(0.002, float(r.y1 - r.y0) / ph), 5),
            })
        if truncated:
            break
    return {"query": query, "total": len(hits), "truncated": truncated, "hits": hits}


def main():
    if sys.platform == "win32":
        try:
            sys.stdin.reconfigure(encoding="utf-8")
            sys.stdout.reconfigure(encoding="utf-8")
        except Exception:
            pass

    if not ENGINE:
        emit({"ready": False, "error": "Neither pymupdf/fitz nor pypdfium2 is installed"})
        sys.exit(2)

    emit({"ready": True, "engine": ENGINE})

    while True:
        raw_line = sys.stdin.readline()
        if not raw_line:
            break
        line = raw_line.strip()
        if not line:
            continue
        req_id = None
        try:
            req = json.loads(line)
            req_id = req.get("id")
            cmd = req.get("cmd")
            if cmd == "quit":
                cache.close()
                emit({"id": req_id, "ok": True})
                break
            elif cmd == "close":
                cache.close(req.get("pdf"))
                emit({"id": req_id, "ok": True})
            elif cmd == "info":
                res = handle_info(req)
                emit({"id": req_id, "ok": True, **res})
            elif cmd == "render":
                res = handle_render(req)
                emit({"id": req_id, "ok": True, **res})
            elif cmd == "text":
                res = handle_text(req)
                emit({"id": req_id, "ok": True, **res})
            elif cmd == "search":
                res = handle_search(req)
                emit({"id": req_id, "ok": True, **res})
            else:
                emit({"id": req_id, "ok": False, "error": f"Unknown command: {cmd}"})
        except Exception as exc:
            emit({
                "id": req_id,
                "ok": False,
                "error": str(exc),
                "trace": traceback.format_exc(limit=3),
            })

    cache.close()


if __name__ == "__main__":
    main()
