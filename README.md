---
title: PDF Studio Pro
emoji: 📄
colorFrom: blue
colorTo: indigo
sdk: docker
app_port: 8765
pinned: false
---

# PDF Studio Pro — All-in-One Offline & Cloud PDF Editor & Converter

A complete, 100% offline, high-precision PDF editor and converter combining **PDF-Studio.html** (browser engine with `pdf.js` + `pdf-lib` + `fontkit` + `bidi-js`) and **pdf_engine.py** (local FastAPI server powered by `PyMuPDF`, `pikepdf`, `pypdf`, `pdfplumber`, `pdf2docx`, `python-docx`, `openpyxl`, `python-pptx`, `reportlab`, `img2pdf`, `fontTools`, Windows Arabic/English OCR, LibreOffice, and Chrome).

## Quick Start
1. Double-click **`PDF Studio Pro.bat`** (or run `python pdf_engine.py`).
   - First-time launch on a fresh PC automatically checks/installs any missing binary packages via `requirements.txt`.
   - Pure-Python PDF libraries are pre-bundled inside **`libs/`**, and **188 Arabic, English & Numeral fonts** are pre-bundled inside **`fonts/`**.
2. Or open **`PDF-Studio.html`** directly in Chrome/Edge for instant standalone browser editing.

## Online Cloud Hosting (Use from Any Phone, Tablet, or PC)
You can host **PDF Studio Pro** online in minutes:

### Option A — Full 44-Tool Suite (Docker on Render / Railway / Fly.io / Koyeb / VPS)
1. Push this entire folder to a **GitHub** repository.
2. Create a new Web Service on **Render.com** (uses `render.yaml` + `Dockerfile` automatically), **Railway.app**, or **Koyeb**.
3. The Docker container installs LibreOffice, Chromium, Arabic/English Tesseract OCR, and all Python PDF libraries, and automatically serves both `PDF-Studio.html` and all `/api/*` endpoints on HTTPS (`$PORT`).

### Option B — Static Frontend Only (GitHub Pages / Cloudflare Pages / Netlify)
- Rename or link `PDF-Studio.html` as `index.html` for free static hosting of the browser editor (client-side editing, annotations, forms, signatures, merge/split/export).

## Monetization & Ads (Google AdSense / Adsterra / Custom)
1. Open **`ads-config.js`** and set `enabled: true`.
2. Add your Google AdSense Publisher ID (`adsenseClient: "ca-pub-..."`) and ad unit slot IDs (`sideSlot`, `bottomSlot`), or paste your Adsterra/custom banner HTML in `sideHtml` / `bottomHtml`.
3. Update **`ads.txt`** with your publisher ID (automatically served at `https://your-domain.com/ads.txt`, alongside `/robots.txt` and a built-in **Privacy Policy** dialog).

## Folder Contents
- `PDF-Studio.html` — Single-file frontend studio (works standalone or connected to Pro Engine)
- `pdf_engine.py` — Local Python PDF engine & 44-tool converter/translator backend
- `PDF Studio Pro.bat` — One-click Windows launcher
- `fonts/` — 188 bundled Arabic, English, and Arabic/English numeral fonts (`.ttf` / `.otf`)
- `libs/` — Bundled pure-Python PDF & Office conversion libraries
- `requirements.txt` — Python dependencies list for fresh environments

## Key Features
- **Exact Text Editing**: Extracts real RGB colors & tracking from PDF operators, recovers broken/subset fonts, normalizes Arabic presentation forms, and auto-recovers garbled Arabic text (`ABCDEE+Arial`) via local Windows Arabic OCR (`ar-SA`).
- **Transparent Vector Replacement**: Removes original text cleanly without painting ugly opaque boxes over tables, borders, or gradients.
- **574+ Font Studio**: Browse & search bundled + system Arabic (`عربي`), Arabic numerals (`١٢٣`), and English fonts. Includes a 1-click `١٢٣ ⇄ 123` numeral converter.
- **44 All-in-One Tools (Translate + Audio + iLovePDF + Acrobat + Smallpdf)**:
  - **Translate PDF & Files**: Layout-preserving in-place PDF translation, Bilingual Side-by-Side PDF, Translated/Bilingual Word (`.docx`), plus 1-click inline line translation (`🌐`).
  - **Read Aloud & Audiobook**: Live page speech + local Windows Arabic/English `.wav` audiobook export.
  - **To PDF**: Word, Excel, PowerPoint, Images (lossless `img2pdf`), HTML/Markdown, plus ready-made Templates (Lined, Grid, Invoice, Letterhead).
  - **From PDF**: PDF to Word (`pdf2docx` layout, Smart RTL+Tables, LibreOffice), Excel, CSV/JSON Tables, PowerPoint, PNG/JPG/SVG, HTML/TXT/MD, PDF/A.
  - **OCR & Organize**: Arabic/English searchable OCR PDF, Merge, Split, Visual Page Organizer, Odd/Even Interleave, Reverse Pages, Booklet Maker, N-Up (2/4/6/9), Auto-Crop Margins, Resize, Page Background/Letterhead, Bates Numbering, Bookmark/Outline Adder, Remove Blank Pages, Crop, Header/Footer, QR Code Stamper.
  - **Optimize, Markup & Security**: Vector Compress (`pikepdf` + `PyMuPDF`), AES-256 Protect & Unlock, Find & Regex Redact, Sanitize Metadata, Forensic Audit (SHA-256, Links, Attachments), Visual+Text Compare, Extract Images, Enhance Scan, Grayscale, Invert, Repair, Signatures, Stamps, Vector Pen, Shapes, Highlights & Sticky Notes.
