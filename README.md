# DWG/PDF → Editable DTP Export Tool

Convert engineering drawings (DWG, DXF, PDF) into editable files for translation and DTP workflows.

Built for translation teams who need **separate deliverables**: drawing images without text, editable tables (BOM), and plain text for translators.

---

## Quick start

```bash
cd dtp-export-tool
python -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
uvicorn main:app --reload --port 8000
```

Open [http://localhost:8000](http://localhost:8000) in your browser.

---

## Output options

| Option | Format | Input | Best for |
|--------|--------|-------|----------|
| **1 — Drawing images** | `.zip` (PNG) | PDF | Reference layout with text removed |
| **2 — Tables** | `.xlsx` | PDF | BOM, title block, tolerance grids |
| **3 — Text only** | `.docx` | PDF | Translators — Source \| Translation table |
| **Word — Full layout** | `.docx` | DWG, DXF, PDF | DTP in Microsoft Word (positioned text boxes) |
| **PDF** | `.pdf` | DWG, DXF, PDF | Full layout with editable text overlay |

### Translator workflow (recommended)

1. **Option 3** — extract all text into a simple Word table for translation.
2. **Option 2** — extract BOM / parts list into Excel if the drawing has tables.
3. **Option 1** — download text-free images for visual reference while translating.

> **Important:** Options 1–3 need a **vector PDF** (real text layer). Scanned or “print to PDF” files may export images only, with no editable text.

> **Full layout Word** must be opened in **Microsoft Word** — Google Docs shows a flat image only.

---

## Tools & libraries used

### Conversion (DWG / PDF → DOC)

| Tool | Package | Role |
|------|---------|------|
| **python-docx** | `python-docx` | Build `.docx` — tables, positioned text boxes, page layout |
| **PyMuPDF** | `PyMuPDF` (`fitz`) | Read PDF — text, bounding boxes, fonts, rasterize pages |
| **pdfplumber** | `pdfplumber` | Detect and extract tables from PDF |
| **ezdxf** | `ezdxf` | Read **DXF** — geometry, TEXT/MTEXT, blocks |
| **Pillow** | `Pillow` | Images — PNG crops, resize, redact text from drawings |
| **matplotlib** | `matplotlib` | Render DXF geometry as background images |
| **lxml** | `lxml` | Word XML (anchored images, text boxes) |
| **OpenCV** | `opencv-python-headless` | Detect drawing regions on PDF pages |
| **NumPy** | `numpy` | Array/image processing |
| **openpyxl** | `openpyxl` | Build `.xlsx` for table export |

### Web app

| Tool | Package | Role |
|------|---------|------|
| **FastAPI** | `fastapi` | REST API (`/convert`, file upload/download) |
| **Uvicorn** | `uvicorn` | ASGI server |
| **python-multipart** | `python-multipart` | Multipart file uploads |

### External (optional, not pip)

| Tool | Role |
|------|------|
| **ODA File Converter** | Converts binary **`.dwg` → `.dxf`** for ezdxf. [Download](https://www.opendesign.com/guestfiles/oda_file_converter) (free). Install on Mac/Windows, then restart the server. |

### Not used

- AutoCAD / pyautocad
- Aspose.CAD
- OCR (Tesseract) — scanned PDFs are not supported for text export

---

## Input → output pipeline

```
PDF  →  PyMuPDF + pdfplumber + OpenCV + Pillow  →  python-docx / openpyxl
DXF  →  ezdxf + matplotlib + Pillow             →  python-docx
DWG  →  ODA File Converter → DXF → ezdxf → …    →  python-docx
```

---

## Project structure

| File | Purpose |
|------|---------|
| `main.py` | FastAPI backend |
| `converter.py` | DWG/DXF/PDF → Word/PDF (full layout) |
| `technical_drawing.py` | PDF → images / tables / text-only exports |
| `static/index.html` | Upload UI |
| `requirements.txt` | Python dependencies |

---

## API endpoints

| Method | Path | Description |
|--------|------|-------------|
| `GET` | `/` | Web UI |
| `GET` | `/health` | Status; `dwg_supported` if ODA is installed |
| `POST` | `/convert` | General convert — `output_format`: `docx` or `pdf` |
| `POST` | `/convert/technical-drawing` | PDF only — `export_type`: `images`, `tables`, or `text` |

---

## DWG support

- **DXF** — works out of the box (`ezdxf`).
- **Binary DWG** — requires **ODA File Converter** installed, or upload **DXF** exported from AutoCAD/EPLAN.

Check DWG support:

```bash
curl http://localhost:8000/health
```

---

## Known limitations

| Issue | Cause | Workaround |
|-------|--------|------------|
| No text in export | Flattened/scanned PDF | Ask client for vector PDF or CAD export |
| Missing logos/images | DXF references external paths (`C:\...`) | Bundle image files with DXF or embed in CAD |
| Blank DXF pages | Geometry inside INSERT blocks | Fixed for many EPLAN files; varies by export |
| Google Docs shows image only | Positioned text boxes unsupported | Use Option 3 (plain text) or Microsoft Word |
| DWG fails on Mac | ODA not installed | Install ODA or use DXF |

---

## Docker

```bash
docker build -t dtp-export-tool .
docker run -p 8000:8000 dtp-export-tool
```

Note: ODA File Converter is not included in Docker by default; prefer DXF uploads in container deployments.

---

## License

Internal / project use — adjust as needed for your organization.
