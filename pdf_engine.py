"""PDF Studio Pro - Local High-Precision Engine & All-Format Converter Server.
Runs 100% offline on http://127.0.0.1:8765 using PyMuPDF, pypdf, pdfplumber,
python-docx, openpyxl, python-pptx, Pillow, LibreOffice, and Chrome.
"""
from __future__ import annotations

import base64
import csv
import difflib
import hashlib
import html as html_mod
import io
import json
import os
import pathlib
import re
import shutil
import subprocess
import sys
import tempfile
import threading
import urllib.parse
import urllib.request
import webbrowser
import zipfile
from typing import Any

APP_DIR = os.path.dirname(os.path.abspath(__file__))
LIBS_DIR = os.path.join(APP_DIR, "libs")
if os.path.isdir(LIBS_DIR) and LIBS_DIR not in sys.path:
    sys.path.append(LIBS_DIR)

import docx
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from fastapi import FastAPI, Request
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse, JSONResponse, Response
import fitz  # PyMuPDF
from fontTools.ttLib import TTFont
import img2pdf
import markdown as md_lib
import openpyxl
from openpyxl.styles import Font, PatternFill
from PIL import Image, ImageChops, ImageEnhance, ImageOps
import pdf2docx
import pdfplumber
import pikepdf
from pptx import Presentation
from pptx.util import Inches as PptxInches
import pypdf
from reportlab.graphics import renderPDF
from reportlab.graphics.barcode import qr
from reportlab.graphics.shapes import Drawing
import uvicorn

HTML_PATH = os.path.join(APP_DIR, "PDF-Studio.html")
BUNDLED_FONTS_DIR = os.path.join(APP_DIR, "fonts")

SOFFICE_CANDIDATES = [
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    shutil.which("soffice") or "",
    shutil.which("libreoffice") or "",
]
CHROME_CANDIDATES = [
    r"C:\Program Files\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Google\Chrome\Application\chrome.exe",
    r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
    r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    shutil.which("google-chrome") or "",
    shutil.which("chromium") or "",
    shutil.which("chromium-browser") or "",
    shutil.which("chrome") or "",
    shutil.which("msedge") or "",
]

SOFFICE = next((p for p in SOFFICE_CANDIDATES if p and os.path.exists(p)), None)
CHROME = next((p for p in CHROME_CANDIDATES if p and os.path.exists(p)), None)
TESSERACT = shutil.which("tesseract") or (r"C:\Program Files\Tesseract-OCR\tesseract.exe" if os.path.exists(r"C:\Program Files\Tesseract-OCR\tesseract.exe") else None)

app = FastAPI(title="PDF Studio Pro Engine")
app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_methods=["*"],
    allow_headers=["*"],
)


def b64_dec(s: str) -> bytes:
    if "," in s and s.startswith("data:"):
        s = s.split(",", 1)[1]
    return base64.b64decode(s)


def b64_enc(b: bytes) -> str:
    return base64.b64encode(b).decode("ascii")


def has_rtl(text: str) -> bool:
    for ch in text or "":
        o = ord(ch)
        if 0x0590 <= o <= 0x08FF or 0xFB1D <= o <= 0xFEFF:
            return True
    return False


def parse_ranges(spec: str, max_pages: int) -> list[int]:
    s = (spec or "").strip().lower()
    if not s or s in ("all", "*"):
        return list(range(max_pages))
    out: list[int] = []
    for part in s.replace(";", ",").split(","):
        part = part.strip()
        if not part:
            continue
        if "-" in part:
            a_s, b_s = part.split("-", 1)
            if a_s.strip().isdigit() and b_s.strip().isdigit():
                a, b = int(a_s), int(b_s)
                lo, hi = min(a, b), max(a, b)
                for p in range(lo, hi + 1):
                    if 1 <= p <= max_pages:
                        out.append(p - 1)
        elif part.isdigit():
            p = int(part)
            if 1 <= p <= max_pages:
                out.append(p - 1)
    return out


def convert_with_libreoffice(in_path: str, out_dir: str, target_ext: str = "pdf", extra_args: list[str] | None = None) -> str:
    if not SOFFICE:
        raise RuntimeError("LibreOffice is not installed on this machine.")
    prof_dir = os.path.join(out_dir, "_lo_profile")
    os.makedirs(prof_dir, exist_ok=True)
    cmd = [
        SOFFICE,
        f"-env:UserInstallation={pathlib.Path(prof_dir).as_uri()}",
        "--headless",
        "--norestore",
        "--nofirststartwizard",
    ]
    if extra_args:
        cmd.extend(extra_args)
    cmd.extend(["--convert-to", target_ext, "--outdir", out_dir, in_path])
    res = subprocess.run(cmd, capture_output=True, text=True, timeout=90)
    if res.returncode != 0:
        raise RuntimeError(res.stderr.strip() or res.stdout.strip() or "LibreOffice conversion failed")
    base = os.path.splitext(os.path.basename(in_path))[0]
    out_path = os.path.join(out_dir, f"{base}.{target_ext.split(':')[0]}")
    if not os.path.exists(out_path):
        # Look for any generated file with target extension
        ext = "." + target_ext.split(":")[0].lower()
        for fn in os.listdir(out_dir):
            if fn.lower().endswith(ext):
                return os.path.join(out_dir, fn)
        raise RuntimeError("LibreOffice did not produce output file.")
    return out_path


def convert_html_with_chrome(html_str: str, out_pdf: str) -> None:
    if not CHROME:
        raise RuntimeError("Chrome/Edge not found for HTML->PDF rendering.")
    with tempfile.TemporaryDirectory() as tmp:
        html_path = os.path.join(tmp, "input.html")
        prof_dir = os.path.join(tmp, "chrome_prof")
        with open(html_path, "w", encoding="utf-8") as f:
            f.write(html_str)
        cmd = [
            CHROME,
            "--headless=new",
            "--no-sandbox",
            "--disable-dev-shm-usage",
            "--disable-gpu",
            "--no-pdf-header-footer",
            f"--user-data-dir={prof_dir}",
            f"--print-to-pdf={out_pdf}",
            pathlib.Path(html_path).as_uri(),
        ]
        subprocess.run(cmd, capture_output=True, text=True, timeout=45)
        if not os.path.exists(out_pdf) or os.path.getsize(out_pdf) == 0:
            raise RuntimeError("Chrome failed to render HTML to PDF.")


@app.get("/")
def serve_app():
    if not os.path.exists(HTML_PATH):
        return JSONResponse({"error": "PDF-Studio.html not found"}, status_code=404)
    return FileResponse(HTML_PATH, media_type="text/html; charset=utf-8")


@app.get("/ads-config.js")
def serve_ads_config():
    p = os.path.join(APP_DIR, "ads-config.js")
    if os.path.exists(p):
        return FileResponse(p, media_type="application/javascript; charset=utf-8")
    return Response(content="window.PDFSTUDIO_ADS = { enabled: false };", media_type="application/javascript")


@app.get("/ads.txt")
def serve_ads_txt():
    p = os.path.join(APP_DIR, "ads.txt")
    if os.path.exists(p):
        return FileResponse(p, media_type="text/plain; charset=utf-8")
    return Response(content="", media_type="text/plain")


@app.get("/robots.txt")
def serve_robots():
    return Response(content="User-agent: *\nAllow: /\n", media_type="text/plain")


@app.get("/api/health")
def health():
    return {
        "ok": True,
        "engine": "PyMuPDF " + fitz.__doc__.splitlines()[0].split()[1].rstrip(":"),
        "libreoffice": bool(SOFFICE),
        "chrome": bool(CHROME),
        "features": [
            "vector_redact", "clean_text_strip", "to_pdf", "from_pdf",
            "merge", "split", "compress", "protect", "unlock", "repair",
            "compare", "extract_images", "scan_enhance",
            "ocr", "nup", "resize", "bates", "remove_blank", "interleave",
            "grayscale", "invert", "sanitize", "find_redact", "qr",
            "fonts_catalog", "pikepdf", "pdf2docx", "img2pdf",
        ],
    }


# ---------------------------------------------------------------------------
# System Font Catalog (Arabic, English, Numerals) — 550+ Fonts
# ---------------------------------------------------------------------------
_FONT_CACHE: list[dict[str, Any]] | None = None

FONT_ALIAS_MAP = {
    "helvetica": "arial",
    "arialmt": "arial",
    "times": "timesnewroman",
    "timesroman": "timesnewroman",
    "timesnewromanps": "timesnewroman",
    "timesnewromanpsmt": "timesnewroman",
    "courier": "couriernew",
    "cour": "couriernew",
    "simplifiedarabic": "simplifiedarabic",
    "traditionalarabic": "traditionalarabic",
    "arabictypesetting": "arabictypesetting",
    "sakkalmajalla": "sakkalmajalla",
    "andalus": "andalus",
    "notonaskharabic": "amiri",
    "notosansarabic": "dubai",
}


def _norm_font(s: str) -> str:
    s = re.sub(r"^[A-Z]{6}\+", "", s or "")
    return re.sub(r"[^a-z0-9]", "", s.lower())


def get_font_catalog() -> list[dict[str, Any]]:
    global _FONT_CACHE
    if _FONT_CACHE is not None:
        return _FONT_CACHE
    dirs = [
        BUNDLED_FONTS_DIR,
        r"C:\Windows\Fonts",
        os.path.expandvars(r"%LOCALAPPDATA%\Microsoft\Windows\Fonts"),
        r"C:\Program Files\LibreOffice\share\fonts\truetype",
    ]
    out: list[dict[str, Any]] = []
    seen_full: set[str] = set()
    for d in dirs:
        if not os.path.exists(d):
            continue
        for fn in sorted(os.listdir(d)):
            ext = os.path.splitext(fn)[1].lower()
            if ext not in (".ttf", ".otf", ".ttc"):
                continue
            path = os.path.join(d, fn)
            try:
                tt = TTFont(path, lazy=True, fontNumber=0)
                names = {r.nameID: r.toUnicode() for r in tt["name"].names if r.nameID in (1, 2, 4, 6)}
                cmap = tt.getBestCmap() or {}
                tt.close()
                full = (names.get(4) or names.get(1) or fn).strip()
                if full.lower() in seen_full:
                    continue
                seen_full.add(full.lower())
                fam = (names.get(1) or full).strip()
                sub = (names.get(2) or "Regular").strip()
                ps = (names.get(6) or fn).strip()
                has_ar = sum(1 for cp in range(0x0627, 0x064B) if cp in cmap) >= 20
                has_ar_num = all(cp in cmap for cp in range(0x0660, 0x066A))
                has_lat = (0x41 in cmap and 0x61 in cmap)
                has_num = (0x30 in cmap and 0x39 in cmap)
                s_low = (sub + " " + full).lower()
                out.append({
                    "id": len(out),
                    "file": fn,
                    "path": path,
                    "ext": ext,
                    "family": fam,
                    "sub": sub,
                    "full": full,
                    "ps": ps,
                    "norm": _norm_font(full),
                    "normFam": _norm_font(fam),
                    "normPs": _norm_font(ps),
                    "ar": has_ar,
                    "arNum": has_ar_num,
                    "lat": has_lat,
                    "num": has_num,
                    "bold": any(k in s_low for k in ("bold", "black", "heavy", "semibold")),
                    "italic": any(k in s_low for k in ("italic", "oblique")),
                })
            except Exception:
                pass
    _FONT_CACHE = out
    return out


@app.get("/api/fonts/list")
def fonts_list():
    cat = get_font_catalog()
    public = [
        {k: f[k] for k in ("id", "family", "sub", "full", "ps", "ar", "arNum", "lat", "num", "bold", "italic")}
        for f in cat
    ]
    return {"count": len(public), "fonts": public}


@app.get("/api/fonts/match")
def fonts_match(name: str = "", bold: bool = False, italic: bool = False, needArabic: bool = False):
    cat = get_font_catalog()
    raw = re.sub(r"^[A-Z]{6}\+", "", name or "")
    n = _norm_font(raw)
    fam_key = re.sub(r"(bold|italic|oblique|regular|medium|light|black|heavy|semibold|demi|mt|psmt|ps)$", "", n)
    fam_key = FONT_ALIAS_MAP.get(fam_key, FONT_ALIAS_MAP.get(n, fam_key))

    best = None
    best_score = -1
    for f in cat:
        if needArabic and not f["ar"]:
            continue
        if not needArabic and not f["lat"]:
            continue
        score = 0
        if f["normPs"] == n or f["norm"] == n:
            score += 50
        elif fam_key and (f["normFam"] == fam_key or fam_key in f["normFam"] or f["normFam"] in fam_key):
            score += 30
        else:
            continue
        if f["bold"] == bold:
            score += 6
        if f["italic"] == italic:
            score += 5
        if not bold and not italic and "regular" in f["sub"].lower():
            score += 2
        if score > best_score:
            best_score = score
            best = f
    if not best:
        return {"found": False}
    return {
        "found": True,
        "font": {k: best[k] for k in ("id", "family", "sub", "full", "ps", "ar", "arNum", "lat", "num", "bold", "italic")},
    }


@app.get("/api/fonts/file/{font_id}")
def fonts_file(font_id: int):
    cat = get_font_catalog()
    if font_id < 0 or font_id >= len(cat):
        return JSONResponse({"error": "Font not found"}, status_code=404)
    f = cat[font_id]
    if f["ext"] == ".ttc":
        tt = TTFont(f["path"], fontNumber=0)
        buf = io.BytesIO()
        tt.save(buf)
        tt.close()
        return Response(content=buf.getvalue(), media_type="font/ttf")
    with open(f["path"], "rb") as fp:
        return Response(content=fp.read(), media_type="font/ttf")


@app.post("/api/clean-edit-prep")
async def clean_edit_prep(req: Request):
    """Physically removes old text glyphs in edited regions WITHOUT painting opaque boxes
    over table borders, gradients, or images (fill=False), AND optionally burns vector redactions."""
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    clean_rects = data.get("cleanRects", [])   # [{page, rect:{x,y,w,h}}] in PDF bottom-left coords
    redact_rects = data.get("redactRects", []) # [{page, rect:{x,y,w,h}}]

    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    by_page_clean: dict[int, list[dict[str, float]]] = {}
    for item in clean_rects:
        by_page_clean.setdefault(int(item["page"]), []).append(item["rect"])
    by_page_red: dict[int, list[dict[str, float]]] = {}
    for item in redact_rects:
        by_page_red.setdefault(int(item["page"]), []).append(item["rect"])

    for pno in sorted(set(by_page_clean.keys()) | set(by_page_red.keys())):
        if pno < 0 or pno >= len(doc):
            continue
        page = doc[pno]
        h = page.rect.height
        # 1) Transparent text-only removal for edited lines
        if pno in by_page_clean:
            for r in by_page_clean[pno]:
                # Convert PDF bottom-left (x, y, w, h) -> MuPDF top-left Rect
                fr = fitz.Rect(r["x"] - 0.5, h - (r["y"] + r["h"]) - 0.5, r["x"] + r["w"] + 0.5, h - r["y"] + 0.5)
                page.add_redact_annot(fr, fill=False)
            page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE, graphics=fitz.PDF_REDACT_LINE_ART_NONE)
        # 2) Permanent vector redaction (removes text + graphics + images under black box, keeps rest vector!)
        if pno in by_page_red:
            for r in by_page_red[pno]:
                fr = fitz.Rect(r["x"], h - (r["y"] + r["h"]), r["x"] + r["w"], h - r["y"])
                page.add_redact_annot(fr, fill=(0, 0, 0))
            page.apply_redactions()

    out = doc.tobytes(deflate=True, garbage=3)
    return {"pdf": b64_enc(out)}


@app.post("/api/inspect-spans")
async def inspect_spans(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    pno = int(data.get("page", 0))
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    if pno < 0 or pno >= len(doc):
        return {"spans": []}
    page = doc[pno]
    h = page.rect.height
    d = page.get_text("dict")
    spans = []
    for blk in d.get("blocks", []):
        for ln in blk.get("lines", []):
            for sp in ln.get("spans", []):
                c = sp.get("color", 0)
                hex_col = f"#{c:06x}"
                ox, oy = sp.get("origin", (0, 0))
                spans.append({
                    "text": sp.get("text", ""),
                    "font": sp.get("font", ""),
                    "size": sp.get("size", 12),
                    "color": hex_col,
                    "flags": sp.get("flags", 0),
                    "x": ox,
                    "y": h - oy,
                })
    return {"spans": spans}


@app.post("/api/convert/to-pdf")
async def convert_to_pdf(req: Request):
    data = await req.json()
    kind = data.get("kind", "auto")
    files = data.get("files", [])
    opts = data.get("options", {})

    with tempfile.TemporaryDirectory() as tmp:
        if kind == "images" or (kind == "auto" and files and all(
            os.path.splitext(f["name"])[1].lower() in (".jpg", ".jpeg", ".png", ".webp", ".bmp", ".tif", ".tiff", ".gif")
            for f in files
        )):
            page_size = opts.get("pageSize", "fit")  # fit | a4 | letter
            margin = float(opts.get("margin", 18))
            sizes = {"a4": (595.28, 841.89), "letter": (612.0, 792.0)}
            # Lossless zero-recompression image->PDF when pageSize == 'fit' using img2pdf!
            if page_size == "fit":
                img_streams = []
                for f in files:
                    raw = b64_dec(f["data"])
                    im = Image.open(io.BytesIO(raw))
                    if im.mode in ("RGBA", "LA", "P"):
                        bg = Image.new("RGB", im.size, (255, 255, 255))
                        if im.mode == "P":
                            im = im.convert("RGBA")
                        bg.paste(im, mask=im.split()[-1] if im.mode in ("RGBA", "LA") else None)
                        b = io.BytesIO()
                        bg.save(b, format="PNG")
                        img_streams.append(b.getvalue())
                    else:
                        img_streams.append(raw)
                return {"pdf": b64_enc(img2pdf.convert(img_streams)), "filename": "images-lossless.pdf"}
            out_doc = fitz.open()
            for f in files:
                raw = b64_dec(f["data"])
                im = Image.open(io.BytesIO(raw))
                if im.mode in ("RGBA", "LA", "P"):
                    bg = Image.new("RGB", im.size, (255, 255, 255))
                    if im.mode == "P":
                        im = im.convert("RGBA")
                    bg.paste(im, mask=im.split()[-1] if im.mode in ("RGBA", "LA") else None)
                    im = bg
                elif im.mode != "RGB":
                    im = im.convert("RGB")
                buf = io.BytesIO()
                im.save(buf, format="PNG")
                iw, ih = im.size
                if page_size in sizes:
                    pw, ph = sizes[page_size]
                    if opts.get("orientation") == "landscape" or (opts.get("orientation") == "auto" and iw > ih):
                        pw, ph = max(pw, ph), min(pw, ph)
                    page = out_doc.new_page(width=pw, height=ph)
                    avail_w, avail_h = max(20, pw - margin * 2), max(20, ph - margin * 2)
                    k = min(avail_w / iw, avail_h / ih)
                    rw, rh = iw * k, ih * k
                    rect = fitz.Rect((pw - rw) / 2, (ph - rh) / 2, (pw + rw) / 2, (ph + rh) / 2)
                    page.insert_image(rect, stream=buf.getvalue())
                else:
                    pw, ph = iw * 72 / 96, ih * 72 / 96
                    page = out_doc.new_page(width=pw, height=ph)
                    page.insert_image(fitz.Rect(0, 0, pw, ph), stream=buf.getvalue())
            return {"pdf": b64_enc(out_doc.tobytes(deflate=True)), "filename": "images-converted.pdf"}

        if kind in ("html", "markdown"):
            raw_text = data.get("text", "")
            if not raw_text and files:
                raw_text = b64_dec(files[0]["data"]).decode("utf-8", errors="replace")
            if kind == "markdown" or (files and files[0]["name"].lower().endswith(".md")):
                body_html = md_lib.markdown(raw_text, extensions=["tables", "fenced_code"])
                html_doc = f"""<!doctype html><html><head><meta charset="utf-8"><style>
                body{{font-family:'Segoe UI','Noto Sans Arabic',Arial,sans-serif;line-height:1.65;padding:28px;color:#0f172a;max-width:800px;margin:auto}}
                table{{border-collapse:collapse;width:100%;margin:12px 0}}th,td{{border:1px solid #cbd5e1;padding:6px 10px}}
                pre,code{{background:#f1f5f9;padding:2px 5px;border-radius:4px}}
                </style></head><body dir="auto">{body_html}</body></html>"""
            else:
                html_doc = raw_text
            out_pdf = os.path.join(tmp, "web.pdf")
            convert_html_with_chrome(html_doc, out_pdf)
            with open(out_pdf, "rb") as f:
                return {"pdf": b64_enc(f.read()), "filename": "html-converted.pdf"}

        # Office / generic files -> LibreOffice
        if not files:
            raise RuntimeError("No input files provided.")
        merged = fitz.open()
        for f in files:
            in_path = os.path.join(tmp, os.path.basename(f["name"]))
            with open(in_path, "wb") as fp:
                fp.write(b64_dec(f["data"]))
            ext = os.path.splitext(in_path)[1].lower()
            if ext == ".pdf":
                src = fitz.open(in_path)
            elif ext in (".html", ".htm") and CHROME:
                out_p = os.path.join(tmp, os.path.basename(in_path) + ".pdf")
                with open(in_path, "r", encoding="utf-8", errors="replace") as hf:
                    convert_html_with_chrome(hf.read(), out_p)
                src = fitz.open(out_p)
            else:
                out_p = convert_with_libreoffice(in_path, tmp, "pdf")
                src = fitz.open(out_p)
            merged.insert_pdf(src)
            src.close()
        base = os.path.splitext(files[0]["name"])[0]
        return {"pdf": b64_enc(merged.tobytes(deflate=True)), "filename": f"{base}.pdf"}


@app.post("/api/convert/from-pdf")
async def convert_from_pdf(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    target = data.get("target", "docx")  # docx | docx_visual | xlsx | pptx | png | jpg | webp | html | md | txt | svg
    name = os.path.splitext(data.get("name", "document.pdf"))[0]
    dpi = int(data.get("dpi", 200))

    doc = fitz.open(stream=pdf_bytes, filetype="pdf")

    if target == "docx_layout":
        with tempfile.TemporaryDirectory() as tmp:
            in_pdf = os.path.join(tmp, f"{name}.pdf")
            out_docx = os.path.join(tmp, f"{name}.docx")
            with open(in_pdf, "wb") as f:
                f.write(pdf_bytes)
            cv = pdf2docx.Converter(in_pdf)
            cv.convert(out_docx)
            cv.close()
            with open(out_docx, "rb") as f:
                return {"data": b64_enc(f.read()), "filename": f"{name}.docx", "mime": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"}

    if target == "docx_visual":
        with tempfile.TemporaryDirectory() as tmp:
            in_pdf = os.path.join(tmp, f"{name}.pdf")
            with open(in_pdf, "wb") as f:
                f.write(pdf_bytes)
            out_docx = convert_with_libreoffice(
                in_pdf, tmp, "docx", extra_args=["--infilter=writer_pdf_import"]
            )
            with open(out_docx, "rb") as f:
                return {"data": b64_enc(f.read()), "filename": f"{name}.docx", "mime": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"}

    if target == "docx":
        wdoc = docx.Document()
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as plumb:
            for pno, page in enumerate(doc):
                if pno > 0:
                    wdoc.add_page_break()
                # Extract text blocks sorted top->bottom
                pdict = page.get_text("dict")
                blocks = sorted(pdict.get("blocks", []), key=lambda b: (round(b["bbox"][1], 1), b["bbox"][0]))
                for blk in blocks:
                    if blk.get("type") == 0:
                        for ln in blk.get("lines", []):
                            para = wdoc.add_paragraph()
                            line_text = "".join(sp.get("text", "") for sp in ln.get("spans", []))
                            if has_rtl(line_text):
                                para.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                                para.paragraph_format.bidi = True
                            for sp in ln.get("spans", []):
                                txt = sp.get("text", "")
                                if not txt:
                                    continue
                                run = para.add_run(txt)
                                run.font.size = Pt(max(7, min(48, sp.get("size", 11))))
                                flags = sp.get("flags", 0)
                                run.bold = bool(flags & 16)
                                run.italic = bool(flags & 2)
                                c = sp.get("color", 0)
                                run.font.color.rgb = RGBColor((c >> 16) & 255, (c >> 8) & 255, c & 255)
                    elif blk.get("type") == 1 and blk.get("image"):
                        try:
                            im_stream = io.BytesIO(blk["image"])
                            w_in = max(0.5, min(6.2, (blk["bbox"][2] - blk["bbox"][0]) / 72.0))
                            wdoc.add_picture(im_stream, width=Inches(w_in))
                        except Exception:
                            pass
                # Append structured tables detected by pdfplumber
                try:
                    tables = plumb.pages[pno].extract_tables() or []
                    for tbl in tables:
                        if not tbl:
                            continue
                        cols = max(len(r) for r in tbl)
                        if cols == 0:
                            continue
                        dt = wdoc.add_table(rows=len(tbl), cols=cols)
                        dt.style = "Table Grid"
                        for ri, row in enumerate(tbl):
                            for ci, cell in enumerate(row):
                                dt.cell(ri, ci).text = (cell or "").strip()
                except Exception:
                    pass
        buf = io.BytesIO()
        wdoc.save(buf)
        return {"data": b64_enc(buf.getvalue()), "filename": f"{name}.docx", "mime": "application/vnd.openxmlformats-officedocument.wordprocessingml.document"}

    if target == "xlsx":
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        header_fill = PatternFill("solid", fgColor="1E293B")
        header_font = Font(bold=True, color="FFFFFF")
        with pdfplumber.open(io.BytesIO(pdf_bytes)) as plumb:
            for pno, ppage in enumerate(plumb.pages):
                tables = ppage.extract_tables() or []
                if tables:
                    for ti, tbl in enumerate(tables):
                        ws = wb.create_sheet(title=f"P{pno+1}_T{ti+1}"[:31])
                        for ri, row in enumerate(tbl, start=1):
                            for ci, val in enumerate(row, start=1):
                                cell = ws.cell(row=ri, column=ci, value=(val or "").strip())
                                if ri == 1:
                                    cell.fill = header_fill
                                    cell.font = header_font
                        for col in ws.columns:
                            w = max(len(str(c.value or "")) for c in col)
                            ws.column_dimensions[col[0].column_letter].width = min(48, max(10, w + 3))
                else:
                    ws = wb.create_sheet(title=f"Page_{pno+1}"[:31])
                    lines = (doc[pno].get_text("text") or "").splitlines()
                    for ri, ln in enumerate(lines, start=1):
                        parts = [p.strip() for p in ln.split("  ") if p.strip()] or [ln]
                        for ci, val in enumerate(parts, start=1):
                            ws.cell(row=ri, column=ci, value=val)
        if not wb.sheetnames:
            wb.create_sheet("Empty")
        buf = io.BytesIO()
        wb.save(buf)
        return {"data": b64_enc(buf.getvalue()), "filename": f"{name}.xlsx", "mime": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}

    if target == "pptx":
        prs = Presentation()
        prs.slide_width = PptxInches(13.333)
        prs.slide_height = PptxInches(7.5)
        blank_layout = prs.slide_layouts[6]
        for page in doc:
            slide = prs.slides.add_slide(blank_layout)
            pix = page.get_pixmap(dpi=min(220, dpi), alpha=False)
            im_bytes = pix.tobytes("png")
            sw, sh = prs.slide_width, prs.slide_height
            ratio = min(sw / pix.width, sh / pix.height)
            w, h = int(pix.width * ratio), int(pix.height * ratio)
            slide.shapes.add_picture(io.BytesIO(im_bytes), int((sw - w) / 2), int((sh - h) / 2), width=w, height=h)
            try:
                slide.notes_slide.notes_text_frame.text = page.get_text("text") or ""
            except Exception:
                pass
        buf = io.BytesIO()
        prs.save(buf)
        return {"data": b64_enc(buf.getvalue()), "filename": f"{name}.pptx", "mime": "application/vnd.openxmlformats-officedocument.presentationml.presentation"}

    if target in ("png", "jpg", "webp"):
        fmt = "JPEG" if target == "jpg" else target.upper()
        if len(doc) == 1:
            pix = doc[0].get_pixmap(dpi=dpi, alpha=False)
            im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            buf = io.BytesIO()
            im.save(buf, format=fmt, quality=92)
            return {"data": b64_enc(buf.getvalue()), "filename": f"{name}-page1.{target}", "mime": f"image/{'jpeg' if target == 'jpg' else target}"}
        zbuf = io.BytesIO()
        with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
            for i, page in enumerate(doc):
                pix = page.get_pixmap(dpi=dpi, alpha=False)
                im = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
                ib = io.BytesIO()
                im.save(ib, format=fmt, quality=90)
                zf.writestr(f"{name}-page-{i+1:03d}.{target}", ib.getvalue())
        return {"data": b64_enc(zbuf.getvalue()), "filename": f"{name}-{target}.zip", "mime": "application/zip"}

    if target == "html":
        parts = ["<!doctype html><html><head><meta charset='utf-8'><style>body{font-family:'Segoe UI','Noto Sans Arabic',sans-serif;background:#f8fafc;padding:24px}.pg{background:#fff;margin:16px auto;padding:24px;max-width:900px;box-shadow:0 2px 10px rgba(0,0,0,.08)}</style></head><body>"]
        for i, p in enumerate(doc):
            parts.append(f"<div class='pg'><h4>Page {i+1}</h4>{p.get_text('html')}</div>")
        parts.append("</body></html>")
        return {"data": b64_enc("\n".join(parts).encode("utf-8")), "filename": f"{name}.html", "mime": "text/html"}

    if target == "svg":
        zbuf = io.BytesIO()
        with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
            for i, p in enumerate(doc):
                zf.writestr(f"{name}-page-{i+1:03d}.svg", p.get_svg_image().encode("utf-8"))
        return {"data": b64_enc(zbuf.getvalue()), "filename": f"{name}-svg.zip", "mime": "application/zip"}

    # txt / md / pdfa
    if target == "pdfa":
        with tempfile.TemporaryDirectory() as tmp:
            in_pdf = os.path.join(tmp, f"{name}.pdf")
            with open(in_pdf, "wb") as f:
                f.write(pdf_bytes)
            if SOFFICE:
                try:
                    out_pdf = convert_with_libreoffice(in_pdf, tmp, "pdf:writer_pdf_Export")
                    with open(out_pdf, "rb") as f:
                        return {"data": b64_enc(f.read()), "filename": f"{name}-pdfa.pdf", "mime": "application/pdf"}
                except Exception:
                    pass
            # Fallback: clean normalized archival rebuild via PyMuPDF
            doc.scrub()
            return {"data": b64_enc(doc.tobytes(deflate=True, garbage=4, clean=True)), "filename": f"{name}-pdfa.pdf", "mime": "application/pdf"}

    txt = "\n\n".join(f"--- Page {i+1} ---\n{p.get_text('text')}" for i, p in enumerate(doc))
    ext = "md" if target == "md" else "txt"
    return {"data": b64_enc(txt.encode("utf-8")), "filename": f"{name}.{ext}", "mime": "text/plain"}


@app.post("/api/tools/merge")
async def tool_merge(req: Request):
    data = await req.json()
    files = data.get("files", [])
    out = fitz.open()
    for f in files:
        src = fitz.open(stream=b64_dec(f["data"]), filetype="pdf")
        pages = parse_ranges(f.get("pages", "all"), len(src))
        for pno in pages:
            out.insert_pdf(src, from_page=pno, to_page=pno)
        src.close()
    return {"pdf": b64_enc(out.tobytes(deflate=True, garbage=3)), "pages": len(out)}


@app.post("/api/tools/split")
async def tool_split(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    mode = data.get("mode", "individual")  # individual | fixed | range
    param = data.get("param", "1")
    name = os.path.splitext(data.get("name", "document.pdf"))[0]
    src = fitz.open(stream=pdf_bytes, filetype="pdf")
    total = len(src)

    if mode == "range":
        idxs = parse_ranges(param, total)
        out = fitz.open()
        for p in idxs:
            out.insert_pdf(src, from_page=p, to_page=p)
        return {"data": b64_enc(out.tobytes(deflate=True)), "filename": f"{name}-split.pdf", "mime": "application/pdf"}

    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
        if mode == "fixed":
            step = max(1, int(param) if str(param).isdigit() else 1)
            part = 1
            for start in range(0, total, step):
                out = fitz.open()
                out.insert_pdf(src, from_page=start, to_page=min(total - 1, start + step - 1))
                zf.writestr(f"{name}-part-{part:02d}.pdf", out.tobytes(deflate=True))
                part += 1
        else:
            for i in range(total):
                out = fitz.open()
                out.insert_pdf(src, from_page=i, to_page=i)
                zf.writestr(f"{name}-page-{i+1:03d}.pdf", out.tobytes(deflate=True))
    return {"data": b64_enc(zbuf.getvalue()), "filename": f"{name}-split.zip", "mime": "application/zip"}


@app.post("/api/tools/compress")
async def tool_compress(req: Request):
    """Smart vector-preserving compression: keeps text selectable and crisp!"""
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    level = data.get("level", "recommended")  # lossless | recommended | extreme
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")

    if level in ("recommended", "extreme"):
        max_dim = 1500 if level == "recommended" else 960
        quality = 75 if level == "recommended" else 50
        seen_xrefs = set()
        for page in doc:
            for img in page.get_images(full=True):
                xref = img[0]
                if xref in seen_xrefs:
                    continue
                seen_xrefs.add(xref)
                try:
                    base = doc.extract_image(xref)
                    im = Image.open(io.BytesIO(base["image"]))
                    if im.mode in ("RGBA", "LA", "P"):
                        continue  # preserve alpha images
                    if im.mode != "RGB":
                        im = im.convert("RGB")
                    if max(im.size) > max_dim:
                        im.thumbnail((max_dim, max_dim), Image.Resampling.LANCZOS)
                    buf = io.BytesIO()
                    im.save(buf, format="JPEG", quality=quality, optimize=True)
                    if len(buf.getvalue()) < len(base["image"]):
                        page.replace_image(xref, stream=buf.getvalue())
                except Exception:
                    pass

    try:
        doc.subset_fonts()
    except Exception:
        pass
    tmp_bytes = doc.tobytes(deflate=True, deflate_images=True, deflate_fonts=True, garbage=4, clean=True)
    try:
        with pikepdf.open(io.BytesIO(tmp_bytes)) as pk:
            buf = io.BytesIO()
            pk.save(buf, compress_streams=True, object_stream_mode=pikepdf.ObjectStreamMode.generate)
            out = buf.getvalue()
    except Exception:
        out = tmp_bytes
    return {"pdf": b64_enc(out), "before": len(pdf_bytes), "after": len(out)}


@app.post("/api/tools/protect")
async def tool_protect(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    user_pw = data.get("userPassword", "")
    owner_pw = data.get("ownerPassword") or user_pw or "owner"
    allow_print = bool(data.get("allowPrint", True))
    allow_copy = bool(data.get("allowCopy", False))
    allow_modify = bool(data.get("allowModify", False))

    from pypdf.constants import UserAccessPermissions as UAP
    perms = UAP(0)
    if allow_print:
        perms |= UAP.PRINT | UAP.PRINT_TO_REPRESENTATION
    if allow_copy:
        perms |= UAP.EXTRACT | UAP.EXTRACT_TEXT_AND_GRAPHICS
    if allow_modify:
        perms |= UAP.MODIFY | UAP.ADD_OR_MODIFY | UAP.FILL_FORM_FIELDS | UAP.ASSEMBLE_DOC

    reader = pypdf.PdfReader(io.BytesIO(pdf_bytes))
    writer = pypdf.PdfWriter()
    writer.append(reader)
    writer.encrypt(
        user_password=user_pw,
        owner_password=owner_pw,
        algorithm="AES-256",
        permissions_flag=perms,
    )
    buf = io.BytesIO()
    writer.write(buf)
    return {"pdf": b64_enc(buf.getvalue())}


@app.post("/api/tools/unlock")
async def tool_unlock(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    pw = data.get("password", "")
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    if doc.needs_pass:
        if not doc.authenticate(pw):
            return JSONResponse({"error": "Incorrect password."}, status_code=400)
    out = doc.tobytes(deflate=True, garbage=3)
    return {"pdf": b64_enc(out)}


@app.post("/api/tools/repair")
async def tool_repair(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    try:
        with pikepdf.open(io.BytesIO(pdf_bytes)) as pk:
            buf = io.BytesIO()
            pk.save(buf, linearize=True, compress_streams=True, object_stream_mode=pikepdf.ObjectStreamMode.generate)
            return {"pdf": b64_enc(buf.getvalue()), "pages": len(pk.pages)}
    except Exception:
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        out = doc.tobytes(deflate=True, garbage=4, clean=True)
        return {"pdf": b64_enc(out), "pages": len(doc)}


@app.post("/api/tools/compare")
async def tool_compare(req: Request):
    data = await req.json()
    b1 = b64_dec(data["pdf1"])
    b2 = b64_dec(data["pdf2"])
    d1 = fitz.open(stream=b1, filetype="pdf")
    d2 = fitz.open(stream=b2, filetype="pdf")
    n = max(len(d1), len(d2))
    pages_diff = []
    for i in range(min(n, 20)):
        t1 = (d1[i].get_text("text") if i < len(d1) else "").splitlines()
        t2 = (d2[i].get_text("text") if i < len(d2) else "").splitlines()
        diff_lines = list(difflib.unified_diff(t1, t2, lineterm="", n=2))

        if i < len(d1):
            p1 = d1[i].get_pixmap(dpi=110, alpha=False)
            im1 = Image.frombytes("RGB", (p1.width, p1.height), p1.samples)
        else:
            im1 = Image.new("RGB", (600, 800), (255, 255, 255))
        if i < len(d2):
            p2 = d2[i].get_pixmap(dpi=110, alpha=False)
            im2 = Image.frombytes("RGB", (p2.width, p2.height), p2.samples)
        else:
            im2 = Image.new("RGB", im1.size, (255, 255, 255))
        if im2.size != im1.size:
            im2 = im2.resize(im1.size)

        ch = ImageChops.difference(im1, im2).convert("L")
        mask = ch.point(lambda v: 255 if v > 18 else 0)
        changed_px = sum(1 for v in mask.getdata() if v)
        overlay = im2.copy()
        red = Image.new("RGB", im1.size, (239, 68, 68))
        blended = Image.blend(overlay, red, 0.55)
        overlay.paste(blended, mask=mask)
        buf = io.BytesIO()
        overlay.save(buf, format="PNG")
        pages_diff.append({
            "page": i + 1,
            "changedPixels": changed_px,
            "diffImage": "data:image/png;base64," + b64_enc(buf.getvalue()),
            "textDiff": "\n".join(diff_lines[:120]),
        })
    return {"pages": pages_diff, "total1": len(d1), "total2": len(d2)}


@app.post("/api/tools/extract-images")
async def tool_extract_images(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    name = os.path.splitext(data.get("name", "document.pdf"))[0]
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    zbuf = io.BytesIO()
    count = 0
    seen = set()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
        for pno, page in enumerate(doc):
            for info in page.get_images(full=True):
                xref = info[0]
                if xref in seen:
                    continue
                seen.add(xref)
                img = doc.extract_image(xref)
                ext = img.get("ext", "png")
                count += 1
                zf.writestr(f"{name}-p{pno+1}-img{count:03d}.{ext}", img["image"])
    return {"data": b64_enc(zbuf.getvalue()), "count": count, "filename": f"{name}-images.zip", "mime": "application/zip"}


@app.post("/api/tools/scan-enhance")
async def tool_scan_enhance(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    bw = bool(data.get("bw", False))
    dpi = int(data.get("dpi", 200))
    src = fitz.open(stream=pdf_bytes, filetype="pdf")
    out = fitz.open()
    for page in src:
        pix = page.get_pixmap(dpi=dpi, alpha=False)
        im = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
        im = ImageOps.autocontrast(im, cutoff=1)
        im = ImageEnhance.Contrast(im).enhance(1.28)
        im = ImageEnhance.Sharpness(im).enhance(1.4)
        if bw:
            im = im.convert("L").point(lambda x: 255 if x > 168 else 0, mode="1").convert("RGB")
        buf = io.BytesIO()
        im.save(buf, format="JPEG", quality=88)
        np = out.new_page(width=page.rect.width, height=page.rect.height)
        np.insert_image(np.rect, stream=buf.getvalue())
    return {"pdf": b64_enc(out.tobytes(deflate=True))}


# ---------------------------------------------------------------------------
# Windows Built-in WinRT OCR (Arabic ar-SA + English en-US) & Pro Suite Tools
# ---------------------------------------------------------------------------
def _reconstruct_ocr_line(words: list[dict[str, Any]]) -> str:
    if not words:
        return ""
    has_ar = any(any(0x0600 <= ord(c) <= 0x06FF for c in w["t"]) for w in words)
    if not has_ar:
        return " ".join(w["t"] for w in sorted(words, key=lambda x: x["x"]))
    # Sort right-to-left visually, then keep contiguous LTR/number segments left-to-right!
    rtl_words = sorted(words, key=lambda x: x["x"], reverse=True)
    out: list[str] = []
    ltr_buf: list[dict[str, Any]] = []
    is_ar_word = lambda s: any(0x0600 <= ord(c) <= 0x06FF for c in s)
    for w in rtl_words:
        if is_ar_word(w["t"]):
            if ltr_buf:
                out.extend(x["t"] for x in sorted(ltr_buf, key=lambda z: z["x"]))
                ltr_buf.clear()
            out.append(w["t"])
        else:
            ltr_buf.append(w)
    if ltr_buf:
        out.extend(x["t"] for x in sorted(ltr_buf, key=lambda z: z["x"]))
    return " ".join(out)


def run_win_ocr(img_bytes: bytes, lang_tag: str = "ar-SA") -> list[dict[str, Any]]:
    if os.name != "nt":
        # Cloud Linux fallback via Tesseract OCR (ara+eng)
        if not TESSERACT:
            return []
        with tempfile.TemporaryDirectory() as tmp:
            png_path = os.path.join(tmp, "ocr.png")
            im = Image.open(io.BytesIO(img_bytes)).convert("RGB")
            if im.height < 64 or im.width < 120:
                scale = max(2, int(90 / max(1, im.height)))
                im = im.resize((im.width * scale, im.height * scale), Image.Resampling.LANCZOS)
            ImageOps.expand(im, border=20, fill=(255, 255, 255)).save(png_path, format="PNG")
            t_lang = "ara+eng" if lang_tag.startswith("ar") else "eng"
            r = subprocess.run([TESSERACT, png_path, "stdout", "-l", t_lang], capture_output=True, text=True, encoding="utf-8", timeout=35)
            lines = []
            for ln in (r.stdout or "").splitlines():
                ln = ln.strip()
                if ln:
                    lines.append({"text": ln, "words": [{"t": ln, "x": 20.0, "y": 20.0, "w": 100.0, "h": 16.0}], "pad": 20})
            return lines
    with tempfile.TemporaryDirectory() as tmp:
        png_path = os.path.join(tmp, "ocr.png")
        im = Image.open(io.BytesIO(img_bytes)).convert("RGB")
        # Pad & upscale small crops so Windows OCR reads single lines cleanly
        if im.height < 64 or im.width < 120:
            scale = max(2, int(90 / max(1, im.height)))
            im = im.resize((im.width * scale, im.height * scale), Image.Resampling.LANCZOS)
        padded = ImageOps.expand(im, border=24, fill=(255, 255, 255))
        padded.save(png_path, format="PNG")
        ps_path = os.path.join(tmp, "run_ocr.ps1")
        ps_script = f"""
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {{ $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' }})[0]
function Await($WinRtTask, $ResultType) {{
    $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
    $netTask = $asTask.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    $netTask.Result
}}
[Windows.Storage.StorageFile, Windows.Storage, ContentType=WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.BitmapDecoder, Windows.Graphics.Imaging, ContentType=WindowsRuntime] | Out-Null
[Windows.Graphics.Imaging.SoftwareBitmap, Windows.Graphics.Imaging, ContentType=WindowsRuntime] | Out-Null
[Windows.Media.Ocr.OcrEngine, Windows.Media.Ocr, ContentType=WindowsRuntime] | Out-Null
[Windows.Globalization.Language, Windows.Globalization, ContentType=WindowsRuntime] | Out-Null

$file = Await ([Windows.Storage.StorageFile]::GetFileFromPathAsync("{png_path}")) ([Windows.Storage.StorageFile])
$stream = Await ($file.OpenAsync([Windows.Storage.FileAccessMode]::Read)) ([Windows.Storage.Streams.IRandomAccessStream])
$decoder = Await ([Windows.Graphics.Imaging.BitmapDecoder]::CreateAsync($stream)) ([Windows.Graphics.Imaging.BitmapDecoder])
$sb = Await ($decoder.GetSoftwareBitmapAsync()) ([Windows.Graphics.Imaging.SoftwareBitmap])
$langObj = New-Object Windows.Globalization.Language("{lang_tag}")
$engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromLanguage($langObj)
if (-not $engine) {{ $engine = [Windows.Media.Ocr.OcrEngine]::TryCreateFromUserProfileLanguages() }}
$res = Await ($engine.RecognizeAsync($sb)) ([Windows.Media.Ocr.OcrResult])
$linesOut = @()
foreach ($ln in $res.Lines) {{
    $words = @()
    foreach ($w in $ln.Words) {{
        $words += @{{ t = $w.Text; x = [double]$w.BoundingRect.X; y = [double]$w.BoundingRect.Y; w = [double]$w.BoundingRect.Width; h = [double]$w.BoundingRect.Height }}
    }}
    $linesOut += ,@{{ words = $words }}
}}
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$linesOut | ConvertTo-Json -Depth 4 -Compress
"""
        with open(ps_path, "w", encoding="utf-8") as f:
            f.write(ps_script)
        r = subprocess.run(
            ["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps_path],
            capture_output=True, text=True, encoding="utf-8", timeout=35,
        )
        raw = (r.stdout or "").strip()
        if not raw:
            return []
        parsed = json.loads(raw)
        if isinstance(parsed, dict):
            parsed = [parsed]
        lines = []
        for ln in parsed:
            words = ln.get("words", [])
            txt = _reconstruct_ocr_line(words)
            if txt:
                lines.append({"text": txt, "words": words, "pad": 24, "scale": im.width / max(1, Image.open(io.BytesIO(img_bytes)).width)})
        return lines


@app.post("/api/ocr-line")
async def ocr_line(req: Request):
    data = await req.json()
    img_bytes = b64_dec(data["image"])
    lang = data.get("lang", "ar-SA")
    lines = run_win_ocr(img_bytes, lang)
    text = "\n".join(ln["text"] for ln in lines).strip()
    return {"text": text, "lines": lines}


@app.post("/api/tools/ocr-pdf")
async def tool_ocr_pdf(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    lang = data.get("lang", "ar-SA")
    dpi = int(data.get("dpi", 220))
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    extracted_pages: list[str] = []

    for pno, page in enumerate(doc):
        pix = page.get_pixmap(dpi=dpi, alpha=False)
        img_bytes = pix.tobytes("png")
        lines = run_win_ocr(img_bytes, lang)
        page_lines: list[str] = []
        sx = page.rect.width / max(1, pix.width)
        sy = page.rect.height / max(1, pix.height)
        for ln in lines:
            page_lines.append(ln["text"])
            pad = ln.get("pad", 24)
            for w in ln["words"]:
                # Map OCR pixel box back to PDF points and insert invisible searchable text
                wx = max(0.0, (w["x"] - pad) * sx)
                wy = max(0.0, (w["y"] - pad) * sy)
                wh = max(6.0, w["h"] * sy)
                try:
                    page.insert_text(
                        (wx, wy + wh * 0.85),
                        w["t"],
                        fontsize=max(6.0, min(48.0, wh * 0.85)),
                        render_mode=3,  # invisible searchable layer
                    )
                except Exception:
                    pass
        extracted_pages.append(f"--- Page {pno + 1} ---\n" + "\n".join(page_lines))

    return {"pdf": b64_enc(doc.tobytes(deflate=True, garbage=3)), "text": "\n\n".join(extracted_pages)}


@app.post("/api/tools/nup")
async def tool_nup(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    per_sheet = int(data.get("perSheet", 2))  # 2, 4, 6, 9
    grid_map = {2: (2, 1), 4: (2, 2), 6: (3, 2), 9: (3, 3)}
    cols, rows = grid_map.get(per_sheet, (2, 1))
    src = fitz.open(stream=pdf_bytes, filetype="pdf")
    out = fitz.open()
    # Landscape for 2-up/6-up, Portrait for 4-up/9-up
    sw, sh = (841.89, 595.28) if per_sheet in (2, 6) else (595.28, 841.89)
    pad = 14
    cw = (sw - pad * (cols + 1)) / cols
    ch = (sh - pad * (rows + 1)) / rows
    total = len(src)
    for start in range(0, total, per_sheet):
        sheet = out.new_page(width=sw, height=sh)
        for idx in range(per_sheet):
            pno = start + idx
            if pno >= total:
                break
            r = idx // cols
            c = idx % cols
            x0 = pad + c * (cw + pad)
            y0 = pad + r * (ch + pad)
            box = fitz.Rect(x0, y0, x0 + cw, y0 + ch)
            sheet.show_pdf_page(box, src, pno)
            sheet.draw_rect(box, color=(0.82, 0.85, 0.9), width=0.5)
    return {"pdf": b64_enc(out.tobytes(deflate=True))}


@app.post("/api/tools/resize")
async def tool_resize(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    size_key = data.get("size", "a4")
    sizes = {
        "a4": (595.28, 841.89),
        "letter": (612.0, 792.0),
        "legal": (612.0, 1008.0),
        "a3": (841.89, 1190.55),
        "a5": (419.53, 595.28),
    }
    tw, th = sizes.get(size_key, (595.28, 841.89))
    src = fitz.open(stream=pdf_bytes, filetype="pdf")
    out = fitz.open()
    for pno, page in enumerate(src):
        w, h = (th, tw) if page.rect.width > page.rect.height else (tw, th)
        np = out.new_page(width=w, height=h)
        np.show_pdf_page(np.rect, src, pno)
    return {"pdf": b64_enc(out.tobytes(deflate=True))}


@app.post("/api/tools/bates")
async def tool_bates(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    prefix = data.get("prefix", "DOC-")
    start_num = int(data.get("start", 1))
    digits = int(data.get("digits", 5))
    pos = data.get("pos", "br")  # br, bl, tr, tl, bc
    col_hex = data.get("color", "#1e293b").lstrip("#")
    r, g, b = (int(col_hex[i:i+2], 16) / 255 for i in (0, 2, 4))
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    for idx, page in enumerate(doc):
        label = f"{prefix}{start_num + idx:0{digits}d}"
        w, h = page.rect.width, page.rect.height
        x = w - 120 if "r" in pos else (w / 2 - 45 if "c" in pos else 28)
        y = h - 22 if "b" in pos else 26
        page.insert_text((x, y), label, fontsize=10, color=(r, g, b))
    return {"pdf": b64_enc(doc.tobytes(deflate=True))}


@app.post("/api/tools/remove-blank")
async def tool_remove_blank(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    kept = []
    removed = 0
    for i, page in enumerate(doc):
        has_text = bool((page.get_text("text") or "").strip())
        has_imgs = bool(page.get_images())
        has_draw = bool(page.get_drawings())
        if has_text or has_imgs or has_draw:
            kept.append(i)
        else:
            removed += 1
    if not kept:
        kept = [0]
        removed = max(0, len(doc) - 1)
    out = fitz.open()
    for i in kept:
        out.insert_pdf(doc, from_page=i, to_page=i)
    return {"pdf": b64_enc(out.tobytes(deflate=True)), "removed": removed, "remaining": len(out)}


@app.post("/api/tools/interleave")
async def tool_interleave(req: Request):
    data = await req.json()
    odd_bytes = b64_dec(data["pdf1"])
    even_bytes = b64_dec(data["pdf2"])
    reverse_even = bool(data.get("reverseSecond", True))
    d1 = fitz.open(stream=odd_bytes, filetype="pdf")
    d2 = fitz.open(stream=even_bytes, filetype="pdf")
    even_indices = list(range(len(d2)))
    if reverse_even:
        even_indices.reverse()
    out = fitz.open()
    for i in range(max(len(d1), len(even_indices))):
        if i < len(d1):
            out.insert_pdf(d1, from_page=i, to_page=i)
        if i < len(even_indices):
            ei = even_indices[i]
            out.insert_pdf(d2, from_page=ei, to_page=ei)
    return {"pdf": b64_enc(out.tobytes(deflate=True)), "pages": len(out)}


@app.post("/api/tools/grayscale")
async def tool_grayscale(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    dpi = int(data.get("dpi", 180))
    src = fitz.open(stream=pdf_bytes, filetype="pdf")
    out = fitz.open()
    for page in src:
        pix = page.get_pixmap(dpi=dpi, colorspace=fitz.csGRAY, alpha=False)
        np = out.new_page(width=page.rect.width, height=page.rect.height)
        np.insert_image(np.rect, stream=pix.tobytes("png"))
    return {"pdf": b64_enc(out.tobytes(deflate=True))}


@app.post("/api/tools/invert")
async def tool_invert(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    dpi = int(data.get("dpi", 170))
    src = fitz.open(stream=pdf_bytes, filetype="pdf")
    out = fitz.open()
    for page in src:
        pix = page.get_pixmap(dpi=dpi, alpha=False)
        pix.invert_irect()
        np = out.new_page(width=page.rect.width, height=page.rect.height)
        np.insert_image(np.rect, stream=pix.tobytes("png"))
    return {"pdf": b64_enc(out.tobytes(deflate=True))}


@app.post("/api/tools/sanitize")
async def tool_sanitize(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    doc.set_metadata({})
    try:
        doc.del_xml_metadata()
    except Exception:
        pass
    try:
        doc.scrub()
    except Exception:
        pass
    clean_b = doc.tobytes(deflate=True, garbage=4, clean=True)
    try:
        with pikepdf.open(io.BytesIO(clean_b)) as pk:
            for k in ("/OpenAction", "/AA", "/Metadata"):
                if k in pk.Root:
                    del pk.Root[k]
            if "/Names" in pk.Root and "/JavaScript" in pk.Root["/Names"]:
                del pk.Root["/Names"]["/JavaScript"]
            buf = io.BytesIO()
            pk.save(buf, compress_streams=True)
            clean_b = buf.getvalue()
    except Exception:
        pass
    return {"pdf": b64_enc(clean_b)}


@app.post("/api/tools/find-redact")
async def tool_find_redact(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    query = data.get("query", "")
    is_regex = bool(data.get("regex", False))
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    hits = 0
    for page in doc:
        if is_regex:
            rx = re.compile(query)
            words = page.get_text("words")
            for w in words:
                if rx.search(w[4]):
                    page.add_redact_annot(fitz.Rect(w[0], w[1], w[2], w[3]), fill=(0, 0, 0))
                    hits += 1
        else:
            for r in page.search_for(query):
                page.add_redact_annot(r, fill=(0, 0, 0))
                hits += 1
        page.apply_redactions()
    return {"pdf": b64_enc(doc.tobytes(deflate=True, garbage=3)), "hits": hits}


@app.post("/api/tools/qr")
async def tool_qr(req: Request):
    data = await req.json()
    text = data.get("text", "https://pdfstudio.pro")
    q = qr.QrCodeWidget(text, barLevel="M")
    b = q.getBounds()
    d = Drawing(b[2] - b[0], b[3] - b[1])
    d.add(q)
    pdf_b = renderPDF.drawToString(d)
    qdoc = fitz.open(stream=pdf_b, filetype="pdf")
    pix = qdoc[0].get_pixmap(dpi=300, alpha=False)
    return {"data": b64_enc(pix.tobytes("png")), "mime": "image/png"}


# ---------------------------------------------------------------------------
# PDF & File Translator (Layout-Preserving PDF, Bilingual PDF, Word DOCX)
# ---------------------------------------------------------------------------
def _translate_single(text: str, sl: str, tl: str) -> str:
    t = (text or "").strip()
    if not t or len(t) <= 1 and not t.isalpha():
        return text
    # Skip pure numbers / punctuation
    if re.fullmatch(r"[\d\s.,:/\-+%$€£¥٠-٩()]+", t):
        return text
    try:
        url = "https://translate.googleapis.com/translate_a/single?" + urllib.parse.urlencode({
            "client": "gtx", "sl": sl or "auto", "tl": tl, "dt": "t", "q": t
        })
        req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
        with urllib.request.urlopen(req, timeout=18) as r:
            data = json.loads(r.read().decode("utf-8"))
        out = "".join(seg[0] for seg in data[0] if seg and seg[0])
        if out:
            return out
    except Exception:
        pass
    try:
        from deep_translator import GoogleTranslator, MyMemoryTranslator
        try:
            return GoogleTranslator(source=sl or "auto", target=tl).translate(t) or text
        except Exception:
            if sl == "auto":
                sl_mm = "ar" if has_rtl(t) else "en"
            else:
                sl_mm = sl
            return MyMemoryTranslator(source=sl_mm, target=tl).translate(t) or text
    except Exception:
        return text


def _translate_batch(texts: list[str], sl: str, tl: str) -> list[str]:
    if not texts:
        return []
    out = list(texts)
    # Group into chunks up to 1800 chars separated by unique marker
    MARKER = "\n[[[SEP99]]]\n"
    idx_groups: list[list[int]] = []
    cur: list[int] = []
    cur_len = 0
    for i, t in enumerate(texts):
        s = (t or "").strip()
        if not s or re.fullmatch(r"[\d\s.,:/\-+%$€£¥٠-٩()]+", s):
            continue
        if cur and cur_len + len(s) + len(MARKER) > 1800:
            idx_groups.append(cur)
            cur = []
            cur_len = 0
        cur.append(i)
        cur_len += len(s) + len(MARKER)
    if cur:
        idx_groups.append(cur)

    for grp in idx_groups:
        joined = MARKER.join(texts[i].strip() for i in grp)
        tr = _translate_single(joined, sl, tl)
        parts = re.split(r"\s*\[\[\[SEP99\]\]\]\s*", tr)
        if len(parts) == len(grp):
            for idx, p in zip(grp, parts):
                out[idx] = p.strip() or texts[idx]
        else:
            for idx in grp:
                out[idx] = _translate_single(texts[idx], sl, tl)
    return out


@app.post("/api/translate/text")
async def translate_text_api(req: Request):
    data = await req.json()
    text = data.get("text", "")
    sl = data.get("source", "auto")
    tl = data.get("target", "ar")
    translated = _translate_single(text, sl, tl)
    return {"translated": translated}


@app.post("/api/translate/pdf")
async def translate_pdf_api(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    sl = data.get("source", "auto")
    tl = data.get("target", "ar")
    mode = data.get("mode", "inplace")  # inplace | bilingual | docx | docx_bilingual
    pages_spec = data.get("pages", "all")
    name = os.path.splitext(data.get("name", "document.pdf"))[0]

    src_doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    page_indices = parse_ranges(pages_spec, len(src_doc))
    if not page_indices:
        page_indices = list(range(len(src_doc)))

    # Extract blocks per selected page
    page_blocks: dict[int, list[dict[str, Any]]] = {}
    all_texts: list[str] = []
    block_refs: list[tuple[int, int]] = []

    for pno in page_indices:
        page = src_doc[pno]
        pdict = page.get_text("dict")
        blks: list[dict[str, Any]] = []
        for blk in pdict.get("blocks", []):
            if blk.get("type") != 0:
                continue
            lines_txt = []
            sizes = []
            colors = []
            for ln in blk.get("lines", []):
                sp_txt = "".join(sp.get("text", "") for sp in ln.get("spans", []))
                if sp_txt.strip():
                    lines_txt.append(sp_txt.strip())
                for sp in ln.get("spans", []):
                    if sp.get("text", "").strip():
                        sizes.append(sp.get("size", 11))
                        colors.append(sp.get("color", 0))
            full_txt = " ".join(lines_txt).strip()
            if not full_txt:
                continue
            avg_sz = sum(sizes) / len(sizes) if sizes else 11.0
            col_int = colors[0] if colors else 0
            hex_col = f"#{col_int:06x}"
            b_idx = len(blks)
            blks.append({
                "bbox": fitz.Rect(blk["bbox"]),
                "text": full_txt,
                "size": max(6.5, min(36.0, avg_sz)),
                "color": hex_col,
                "translated": full_txt,
            })
            all_texts.append(full_txt)
            block_refs.append((pno, b_idx))
        page_blocks[pno] = blks

    translated_list = _translate_batch(all_texts, sl, tl)
    for (pno, b_idx), tr_txt in zip(block_refs, translated_list):
        page_blocks[pno][b_idx]["translated"] = tr_txt

    if mode in ("docx", "docx_bilingual"):
        wdoc = docx.Document()
        is_tl_rtl = tl in ("ar", "he", "fa", "ur")
        for idx, pno in enumerate(page_indices):
            if idx > 0:
                wdoc.add_page_break()
            for blk in page_blocks.get(pno, []):
                if mode == "docx_bilingual":
                    p0 = wdoc.add_paragraph()
                    if has_rtl(blk["text"]):
                        p0.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                        p0.paragraph_format.bidi = True
                    r0 = p0.add_run(blk["text"])
                    r0.font.size = Pt(max(8, min(20, blk["size"])))
                    r0.font.color.rgb = RGBColor(100, 116, 139)
                p1 = wdoc.add_paragraph()
                if is_tl_rtl or has_rtl(blk["translated"]):
                    p1.alignment = WD_ALIGN_PARAGRAPH.RIGHT
                    p1.paragraph_format.bidi = True
                r1 = p1.add_run(blk["translated"])
                r1.font.size = Pt(max(8, min(22, blk["size"])))
        buf = io.BytesIO()
        wdoc.save(buf)
        return {
            "data": b64_enc(buf.getvalue()),
            "filename": f"{name}-{tl}.docx",
            "mime": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            "blocksTranslated": len(all_texts),
        }

    # Build translated PDF (inplace or bilingual side-by-side)
    tr_doc = fitz.open()
    tr_doc.insert_pdf(src_doc)
    font_arch = fitz.Archive(BUNDLED_FONTS_DIR) if os.path.isdir(BUNDLED_FONTS_DIR) else None
    has_bundled_arial = font_arch is not None and os.path.exists(os.path.join(BUNDLED_FONTS_DIR, "arial.ttf"))
    css_font = "@font-face { font-family: 'TrFont'; src: url('arial.ttf'); } * { font-family: 'TrFont', sans-serif; line-height: 1.25; }" if has_bundled_arial else "* { font-family: sans-serif; line-height: 1.25; }"
    is_tl_rtl = tl in ("ar", "he", "fa", "ur")

    for pno in page_indices:
        page = tr_doc[pno]
        blks = page_blocks.get(pno, [])
        if not blks:
            continue
        for blk in blks:
            page.add_redact_annot(blk["bbox"], fill=False)
        page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE, graphics=fitz.PDF_REDACT_LINE_ART_NONE)

        for blk in blks:
            r = fitz.Rect(blk["bbox"])
            # Give slightly generous height/width if tight so translated text fits cleanly
            if r.height < blk["size"] * 1.4:
                r.y1 = min(page.rect.height, r.y0 + blk["size"] * 1.65)
            dir_attr = "rtl" if (is_tl_rtl or has_rtl(blk["translated"])) else "ltr"
            align = "right" if dir_attr == "rtl" else "left"
            safe_txt = html_mod.escape(blk["translated"])
            html_snip = f'<div dir="{dir_attr}" style="font-size:{blk["size"]:.1f}pt;color:{blk["color"]};text-align:{align}">{safe_txt}</div>'
            try:
                page.insert_htmlbox(r, html_snip, css=css_font, archive=font_arch)
            except Exception:
                page.insert_textbox(r, blk["translated"], fontsize=max(6, blk["size"] * 0.85))

    if mode == "bilingual":
        bi_doc = fitz.open()
        for pno in page_indices:
            op = src_doc[pno]
            tp = tr_doc[pno]
            pw, ph = op.rect.width, op.rect.height
            sheet = bi_doc.new_page(width=pw * 2 + 12, height=ph)
            sheet.show_pdf_page(fitz.Rect(0, 0, pw, ph), src_doc, pno)
            sheet.show_pdf_page(fitz.Rect(pw + 12, 0, pw * 2 + 12, ph), tr_doc, pno)
            sheet.draw_line((pw + 6, 12), (pw + 6, ph - 12), color=(0.75, 0.8, 0.88), width=1)
        out_bytes = bi_doc.tobytes(deflate=True, garbage=3)
        return {"pdf": b64_enc(out_bytes), "filename": f"{name}-bilingual-{tl}.pdf", "blocksTranslated": len(all_texts)}

    out_bytes = tr_doc.tobytes(deflate=True, garbage=3)
    return {"pdf": b64_enc(out_bytes), "filename": f"{name}-{tl}.pdf", "blocksTranslated": len(all_texts)}


# ---------------------------------------------------------------------------
# PDF Audiobook (Windows WinRT SpeechSynthesis -> WAV), Booklet, Auto-Crop, Tables, Audit
# ---------------------------------------------------------------------------
@app.post("/api/tools/tts-audio")
async def tool_tts_audio(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    pages_spec = data.get("pages", "all")
    voice_lang = data.get("lang", "auto")  # auto | ar | en
    name = os.path.splitext(data.get("name", "document.pdf"))[0]

    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    idxs = parse_ranges(pages_spec, len(doc))
    if not idxs:
        idxs = list(range(len(doc)))
    text = "\n".join((doc[i].get_text("text") or "").strip() for i in idxs).strip()
    if not text:
        return JSONResponse({"error": "No extractable text found in selected pages (run OCR first for scans)."}, status_code=400)
    # Limit single WAV synthesis size to keep generation snappy
    text = text[:18000]
    if voice_lang == "auto":
        voice_lang = "ar" if has_rtl(text) else "en"

    with tempfile.TemporaryDirectory() as tmp:
        txt_path = os.path.join(tmp, "speech.txt")
        wav_path = os.path.join(tmp, "audio.wav")
        ps_path = os.path.join(tmp, "tts.ps1")
        with open(txt_path, "w", encoding="utf-8") as f:
            f.write(text)
        ps = f"""
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$asTaskGeneric = ([System.WindowsRuntimeSystemExtensions].GetMethods() | Where-Object {{ $_.Name -eq 'AsTask' -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' }})[0]
function Await($WinRtTask, $ResultType) {{
    $asTask = $asTaskGeneric.MakeGenericMethod($ResultType)
    $netTask = $asTask.Invoke($null, @($WinRtTask))
    $netTask.Wait(-1) | Out-Null
    $netTask.Result
}}
[Windows.Media.SpeechSynthesis.SpeechSynthesizer, Windows.Media.SpeechSynthesis, ContentType=WindowsRuntime] | Out-Null
[Windows.Storage.Streams.DataReader, Windows.Storage.Streams, ContentType=WindowsRuntime] | Out-Null
$synth = New-Object Windows.Media.SpeechSynthesis.SpeechSynthesizer
$v = [Windows.Media.SpeechSynthesis.SpeechSynthesizer]::AllVoices | Where-Object {{ $_.Language -like '{voice_lang}*' }} | Select-Object -First 1
if ($v) {{ $synth.Voice = $v }}
$t = [System.IO.File]::ReadAllText("{txt_path}", [System.Text.Encoding]::UTF8)
$stream = Await ($synth.SynthesizeTextToStreamAsync($t)) ([Windows.Media.SpeechSynthesis.SpeechSynthesisStream])
$reader = New-Object Windows.Storage.Streams.DataReader($stream.GetInputStreamAt(0))
[void](Await ($reader.LoadAsync([uint32]$stream.Size)) ([uint32]))
$bytes = New-Object byte[] $stream.Size
$reader.ReadBytes($bytes)
[System.IO.File]::WriteAllBytes("{wav_path}", $bytes)
"""
        with open(ps_path, "w", encoding="utf-8-sig") as f:
            f.write(ps)
        subprocess.run(["powershell", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", ps_path], capture_output=True, timeout=90)
        if not os.path.exists(wav_path):
            raise RuntimeError("Windows TTS audio synthesis failed.")
        with open(wav_path, "rb") as f:
            return {"data": b64_enc(f.read()), "filename": f"{name}-audio.wav", "mime": "audio/wav", "chars": len(text)}


@app.post("/api/tools/booklet")
async def tool_booklet(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    src = fitz.open(stream=pdf_bytes, filetype="pdf")
    n = len(src)
    # Pad to multiple of 4
    total = ((n + 3) // 4) * 4
    out = fitz.open()
    sw, sh = 841.89, 595.28  # A4 Landscape
    hw = sw / 2
    left_box = fitz.Rect(8, 8, hw - 4, sh - 8)
    right_box = fitz.Rect(hw + 4, 8, sw - 8, sh - 8)

    # Saddle-stitch sheet pairing
    lo, hi = 0, total - 1
    front = True
    while lo < hi:
        sheet = out.new_page(width=sw, height=sh)
        l_idx, r_idx = (hi, lo) if front else (lo, hi)
        if l_idx < n:
            sheet.show_pdf_page(left_box, src, l_idx)
        if r_idx < n:
            sheet.show_pdf_page(right_box, src, r_idx)
        lo += 1
        hi -= 1
        front = not front
    return {"pdf": b64_enc(out.tobytes(deflate=True)), "sheets": len(out), "paddedPages": total}


@app.post("/api/tools/autocrop")
async def tool_autocrop(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    margin = float(data.get("margin", 14))
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    cropped = 0
    for page in doc:
        union = fitz.Rect()
        for blk in page.get_text("blocks"):
            union |= fitz.Rect(blk[:4])
        for drw in page.get_drawings():
            if drw.get("rect"):
                union |= fitz.Rect(drw["rect"])
        for img in page.get_images(full=True):
            for r in page.get_image_rects(img[0]):
                union |= r
        if not union.is_empty and union.width > 20 and union.height > 20:
            crop = fitz.Rect(
                max(page.rect.x0, union.x0 - margin),
                max(page.rect.y0, union.y0 - margin),
                min(page.rect.x1, union.x1 + margin),
                min(page.rect.y1, union.y1 + margin),
            )
            if crop.width > 40 and crop.height > 40:
                page.set_cropbox(crop)
                cropped += 1
    return {"pdf": b64_enc(doc.tobytes(deflate=True)), "cropped": cropped}


@app.post("/api/tools/reverse")
async def tool_reverse(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    doc.select(list(range(len(doc) - 1, -1, -1)))
    return {"pdf": b64_enc(doc.tobytes(deflate=True))}


@app.post("/api/tools/background")
async def tool_background(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    mode = data.get("mode", "color")  # color | pdf
    col_hex = data.get("color", "#fef9c3").lstrip("#")
    bg_pdf_b64 = data.get("bgPdf")

    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    if mode == "pdf" and bg_pdf_b64:
        bg_doc = fitz.open(stream=b64_dec(bg_pdf_b64), filetype="pdf")
        out = fitz.open()
        for pno, page in enumerate(doc):
            np = out.new_page(width=page.rect.width, height=page.rect.height)
            np.show_pdf_page(np.rect, bg_doc, 0)
            np.show_pdf_page(np.rect, doc, pno)
        return {"pdf": b64_enc(out.tobytes(deflate=True))}

    r, g, b = (int(col_hex[i:i+2], 16) / 255 for i in (0, 2, 4))
    for page in doc:
        page.draw_rect(page.rect, color=None, fill=(r, g, b), overlay=False)
    return {"pdf": b64_enc(doc.tobytes(deflate=True))}


@app.post("/api/tools/extract-tables")
async def tool_extract_tables(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    fmt = data.get("format", "csv")  # csv | json
    name = os.path.splitext(data.get("name", "document.pdf"))[0]

    extracted: list[dict[str, Any]] = []
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as plumb:
        for pno, page in enumerate(plumb.pages):
            for ti, tbl in enumerate(page.extract_tables() or []):
                cleaned = [[(c or "").strip() for c in row] for row in tbl]
                extracted.append({"page": pno + 1, "table": ti + 1, "rows": cleaned})

    if fmt == "json":
        jb = json.dumps(extracted, ensure_ascii=False, indent=2).encode("utf-8")
        return {"data": b64_enc(jb), "count": len(extracted), "filename": f"{name}-tables.json", "mime": "application/json"}

    if len(extracted) == 1:
        sbuf = io.StringIO()
        w = csv.writer(sbuf)
        w.writerows(extracted[0]["rows"])
        return {"data": b64_enc(sbuf.getvalue().encode("utf-8-sig")), "count": 1, "filename": f"{name}-table1.csv", "mime": "text/csv"}

    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
        for item in extracted:
            sbuf = io.StringIO()
            w = csv.writer(sbuf)
            w.writerows(item["rows"])
            zf.writestr(f"{name}-p{item['page']}-t{item['table']}.csv", sbuf.getvalue().encode("utf-8-sig"))
    return {"data": b64_enc(zbuf.getvalue()), "count": len(extracted), "filename": f"{name}-tables.zip", "mime": "application/zip"}


@app.post("/api/tools/inspect-doc")
async def tool_inspect_doc(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    sha256 = hashlib.sha256(pdf_bytes).hexdigest()
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    links = []
    fonts_used = set()
    images_count = 0
    for pno, page in enumerate(doc):
        images_count += len(page.get_images(full=True))
        for f in page.get_fonts(full=True):
            fonts_used.add(f[3] or f[4] or "unnamed")
        for lk in page.get_links():
            if lk.get("uri"):
                links.append({"page": pno + 1, "uri": lk["uri"]})
    attachments = []
    try:
        for nm in doc.embfile_names():
            info = doc.embfile_info(nm)
            attachments.append({"name": nm, "size": info.get("size", 0)})
    except Exception:
        pass
    return {
        "sha256": sha256,
        "size": len(pdf_bytes),
        "pages": len(doc),
        "metadata": doc.metadata or {},
        "isEncrypted": bool(doc.is_encrypted),
        "imagesCount": images_count,
        "fonts": sorted(fonts_used),
        "links": links,
        "attachments": attachments,
        "toc": doc.get_toc(),
    }


@app.post("/api/tools/extract-attachments")
async def tool_extract_attachments(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    name = os.path.splitext(data.get("name", "document.pdf"))[0]
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    names = doc.embfile_names()
    if not names:
        return {"count": 0}
    zbuf = io.BytesIO()
    with zipfile.ZipFile(zbuf, "w", zipfile.ZIP_DEFLATED) as zf:
        for nm in names:
            zf.writestr(nm, doc.embfile_get(nm))
    return {"count": len(names), "data": b64_enc(zbuf.getvalue()), "filename": f"{name}-attachments.zip", "mime": "application/zip"}


@app.post("/api/tools/add-bookmark")
async def tool_add_bookmark(req: Request):
    data = await req.json()
    pdf_bytes = b64_dec(data["pdf"])
    title = (data.get("title") or "Bookmark").strip()
    page_num = int(data.get("page", 1))
    level = max(1, min(4, int(data.get("level", 1))))
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    toc = doc.get_toc() or []
    toc.append([level, title, max(1, min(len(doc), page_num))])
    doc.set_toc(toc)
    return {"pdf": b64_enc(doc.tobytes(deflate=True)), "tocCount": len(toc)}


def open_browser_later(url: str):
    def _open():
        if CHROME:
            try:
                subprocess.Popen([CHROME, f"--app={url}"], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                return
            except Exception:
                pass
        webbrowser.open(url)
    threading.Timer(0.9, _open).start()


if __name__ == "__main__":
    port = int(os.environ.get("PORT") or os.environ.get("PDF_STUDIO_PORT") or "8765")
    is_cloud = bool(os.environ.get("PORT"))
    host = "0.0.0.0" if is_cloud else "127.0.0.1"
    if not is_cloud and "--no-browser" not in sys.argv:
        open_browser_later(f"http://127.0.0.1:{port}/")
    uvicorn.run(app, host=host, port=port, log_level="warning")
