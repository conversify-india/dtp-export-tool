"""
Technical Drawing PDF → 3-Output Conversion Pipeline.

Produces:
  Output 1 — cropped drawing-region PNGs + annotated thumbnail
  Output 2 — editable XLSX tables
  Output 3 — full-layout DOCX (inset drawing images + real text boxes, no full-page raster)
"""

from __future__ import annotations

import io
import json
import logging
import re
import zipfile
from dataclasses import asdict, dataclass, field
from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Tuple

import cv2
import fitz  # PyMuPDF
import numpy as np
import pdfplumber
from docx import Document
from docx.shared import Inches, Pt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from PIL import Image, ImageDraw, ImageFont

from converter import (
    ConversionError,
    TextElement,
    _add_positioned_image,
    _append_textbox,
    _set_section_size,
    _zero_paragraph_spacing,
    normalize_font_name,
    parse_color,
)

logger = logging.getLogger(__name__)

TechnicalExportType = Literal["images", "tables", "text"]

DPI = 300
POINTS_PER_INCH = 72.0
CROP_PAD_PX = 10
MIN_DRAWING_AREA_RATIO = 0.008


def px_to_pt(px: float) -> float:
    return px * POINTS_PER_INCH / DPI


def pt_to_px(pt: float) -> float:
    return pt * DPI / POINTS_PER_INCH


def _bbox_center(bbox: Tuple[float, float, float, float]) -> Tuple[float, float]:
    x0, y0, x1, y1 = bbox
    return (x0 + x1) / 2, (y0 + y1) / 2


def _bbox_intersects(a: Tuple[float, float, float, float], b: Tuple[float, float, float, float]) -> bool:
    return not (a[2] <= b[0] or b[2] <= a[0] or a[3] <= b[1] or b[3] <= a[1])


def _center_in_bbox(center: Tuple[float, float], bbox: Tuple[float, float, float, float]) -> bool:
    cx, cy = center
    x0, y0, x1, y1 = bbox
    return x0 <= cx <= x1 and y0 <= cy <= y1


def _merge_overlapping_boxes(
    boxes: List[Tuple[int, int, int, int]], overlap_thresh: float = 0.25
) -> List[Tuple[int, int, int, int]]:
    if not boxes:
        return []
    merged = True
    result = list(boxes)
    while merged:
        merged = False
        out: List[Tuple[int, int, int, int]] = []
        used = [False] * len(result)
        for i, a in enumerate(result):
            if used[i]:
                continue
            x0, y0, x1, y1 = a
            for j in range(i + 1, len(result)):
                if used[j]:
                    continue
                b = result[j]
                if _bbox_intersects((x0, y0, x1, y1), b):
                    bx0, by0, bx1, by1 = b
                    inter_x0 = max(x0, bx0)
                    inter_y0 = max(y0, by0)
                    inter_x1 = min(x1, bx1)
                    inter_y1 = min(y1, by1)
                    if inter_x1 > inter_x0 and inter_y1 > inter_y0:
                        inter_area = (inter_x1 - inter_x0) * (inter_y1 - inter_y0)
                        area_a = (x1 - x0) * (y1 - y0)
                        area_b = (bx1 - bx0) * (by1 - by0)
                        if inter_area / max(min(area_a, area_b), 1) >= overlap_thresh:
                            x0, y0, x1, y1 = min(x0, bx0), min(y0, by0), max(x1, bx1), max(y1, by1)
                            used[j] = True
                            merged = True
            out.append((x0, y0, x1, y1))
            used[i] = True
        result = out
    return result


@dataclass
class TextSpan:
    text: str
    bbox_px: Tuple[float, float, float, float]
    font_size: float
    bold: bool = False
    italic: bool = False
    color: Tuple[int, int, int] = (0, 0, 0)
    font_name: str = "Arial"


@dataclass
class EmbeddedText:
    text: str
    bbox: List[float]
    type: str = "label"


@dataclass
class DrawingRegion:
    id: str
    bbox: List[int]
    label: str
    filename: str
    embedded_text: List[EmbeddedText] = field(default_factory=list)
    image_png: bytes = b""


@dataclass
class TableRegion:
    id: str
    bbox: List[float]
    label: str
    headers: List[str]
    rows: List[List[str]]
    merged_cells: List[Dict[str, int]] = field(default_factory=list)
    source_location: str = ""
    cell_positions: List[Dict[str, Any]] = field(default_factory=list)


@dataclass
class FreeTextRegion:
    id: str
    bbox: List[float]
    text: str
    font_size_estimate: float
    bold: bool = False
    color: str = "#000000"
    font_name: str = "Arial"


@dataclass
class PageAnalysis:
    page_index: int
    page_name: str
    width_pt: float
    height_pt: float
    page_size_px: Tuple[int, int]
    text_spans: List[TextSpan]
    drawing_regions: List[DrawingRegion]
    tables: List[TableRegion]
    free_texts: List[FreeTextRegion]

    def to_manifest(self) -> PageManifest:
        return PageManifest(
            page=self.page_name,
            dpi=DPI,
            page_size_px=[self.page_size_px[0], self.page_size_px[1]],
            page_size_pt=[self.width_pt, self.height_pt],
            drawing_regions=[
                {
                    "id": r.id,
                    "bbox": r.bbox,
                    "label": r.label,
                    "filename": r.filename,
                    "embedded_text": [asdict(e) for e in r.embedded_text],
                }
                for r in self.drawing_regions
            ],
            table_regions=[
                {
                    "id": t.id,
                    "bbox": t.bbox,
                    "label": t.label,
                    "headers": t.headers,
                    "rows": t.rows,
                    "merged_cells": t.merged_cells,
                    "source_location": t.source_location,
                }
                for t in self.tables
            ],
            free_text_regions=[asdict(ft) for ft in self.free_texts],
        )


@dataclass
class PageManifest:
    page: str
    dpi: int
    page_size_px: List[int]
    page_size_pt: List[float]
    drawing_regions: List[Dict[str, Any]] = field(default_factory=list)
    table_regions: List[Dict[str, Any]] = field(default_factory=list)
    free_text_regions: List[Dict[str, Any]] = field(default_factory=list)

    def to_dict(self) -> Dict[str, Any]:
        return asdict(self)


def _extract_text_spans(fitz_page: fitz.Page, zoom: float) -> List[TextSpan]:
    spans: List[TextSpan] = []
    blocks = fitz_page.get_text("dict", flags=fitz.TEXT_PRESERVE_WHITESPACE).get("blocks", [])
    for block in blocks:
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                text = span.get("text", "")
                if not text.strip():
                    continue
                x0, y0, x1, y1 = span["bbox"]
                flags = int(span.get("flags", 0))
                spans.append(
                    TextSpan(
                        text=text,
                        bbox_px=(x0 * zoom, y0 * zoom, x1 * zoom, y1 * zoom),
                        font_size=float(span.get("size", 10)),
                        bold=bool(flags & 2**4),
                        italic=bool(flags & 2**1),
                        color=parse_color(span.get("color")),
                        font_name=normalize_font_name(span.get("font", "Arial")),
                    )
                )
    return spans


def _plumber_bbox_to_px(bbox: Tuple[float, float, float, float], zoom: float) -> Tuple[int, int, int, int]:
    """pdfplumber table bbox → pixel coords (top-left origin)."""
    x0, top, x1, bottom = bbox
    return int(x0 * zoom), int(top * zoom), int(x1 * zoom), int(bottom * zoom)


def _detect_tables(plumber_page: pdfplumber.page.Page, zoom: float, page_label: str) -> List[TableRegion]:
    tables: List[TableRegion] = []
    for idx, table in enumerate(plumber_page.find_tables() or []):
        try:
            data = table.extract() or []
        except Exception as exc:
            logger.warning("Table extract failed: %s", exc)
            continue
        if not data:
            continue

        headers = [str(c or "").strip() for c in data[0]]
        rows = [[str(c or "").strip() for c in row] for row in data[1:]]
        if not any(headers) and rows:
            headers = [f"Col {i+1}" for i in range(len(rows[0]))]
            rows = [[str(c or "").strip() for c in row] for row in data]

        label = headers[0] if headers and headers[0] else f"Table {idx + 1}"
        if any(h.upper() in {"ITEM", "QTY", "MATERIAL", "REMARKS"} for h in headers):
            label = "Bill of Materials"
        elif any(h.upper() in {"PREPARED", "CHECKED", "APPROVED"} for h in headers):
            label = "Signature Block"
        elif any(h.upper() in {"OVER", "UPTO", "TOL"} for h in headers):
            label = "Tolerance Grid"

        bbox_px = _plumber_bbox_to_px(table.bbox, zoom)
        cell_positions: List[Dict[str, Any]] = []
        for row_idx, row in enumerate(table.rows):
            for col_idx, cell in enumerate(row.cells):
                if cell is None:
                    continue
                cx0, ctop, cx1, cbottom = cell
                cell_bbox = (int(cx0 * zoom), int(ctop * zoom), int(cx1 * zoom), int(cbottom * zoom))
                cell_text = ""
                if row_idx < len(data) and col_idx < len(data[row_idx]):
                    cell_text = str(data[row_idx][col_idx] or "").strip()
                if not cell_text:
                    continue
                cell_positions.append(
                    {
                        "row": row_idx,
                        "col": col_idx,
                        "text": cell_text,
                        "bbox": list(cell_bbox),
                    }
                )

        tables.append(
            TableRegion(
                id=f"table_{idx + 1}",
                bbox=[float(v) for v in bbox_px],
                label=label,
                headers=headers,
                rows=rows,
                source_location=f"{page_label}, bbox {bbox_px}",
                cell_positions=cell_positions,
            )
        )
    return tables


def _detect_drawing_regions(
    page_rgb: np.ndarray,
    table_boxes: List[Tuple[int, int, int, int]],
    text_spans: List[TextSpan],
) -> List[Tuple[int, int, int, int]]:
    h, w = page_rgb.shape[:2]
    gray = cv2.cvtColor(page_rgb, cv2.COLOR_RGB2GRAY)
    mask = np.ones((h, w), dtype=np.uint8) * 255

    for x0, y0, x1, y1 in table_boxes:
        cv2.rectangle(mask, (x0, y0), (x1, y1), 0, -1)

    for span in text_spans:
        x0, y0, x1, y1 = [int(v) for v in span.bbox_px]
        pad = 3
        cv2.rectangle(mask, (max(0, x0 - pad), max(0, y0 - pad)), (min(w, x1 + pad), min(h, y1 + pad)), 0, -1)

    _, binary = cv2.threshold(gray, 245, 255, cv2.THRESH_BINARY_INV)
    binary = cv2.bitwise_and(binary, binary, mask=mask)
    kernel = cv2.getStructuringElement(cv2.MORPH_RECT, (12, 12))
    binary = cv2.morphologyEx(binary, cv2.MORPH_CLOSE, kernel)

    contours, _ = cv2.findContours(binary, cv2.RETR_EXTERNAL, cv2.CHAIN_APPROX_SIMPLE)
    min_area = w * h * MIN_DRAWING_AREA_RATIO
    boxes: List[Tuple[int, int, int, int]] = []
    for cnt in contours:
        if cv2.contourArea(cnt) < min_area:
            continue
        x, y, bw, bh = cv2.boundingRect(cnt)
        x0 = max(0, x - CROP_PAD_PX)
        y0 = max(0, y - CROP_PAD_PX)
        x1 = min(w, x + bw + CROP_PAD_PX)
        y1 = min(h, y + bh + CROP_PAD_PX)
        if (x1 - x0) > 40 and (y1 - y0) > 40:
            boxes.append((x0, y0, x1, y1))

    boxes = _merge_overlapping_boxes(boxes)
    if not boxes:
        # Fallback: whole page minus tables
        x0, y0, x1, y1 = 0, 0, w, h
        for tx0, ty0, tx1, ty1 in table_boxes:
            if tx0 < w * 0.55:
                x1 = min(x1, tx0 - CROP_PAD_PX)
        if x1 - x0 > 80 and y1 - y0 > 80:
            boxes.append((x0, y0, x1, y1))
    return boxes


def _is_free_text(span: TextSpan) -> bool:
    t = span.text.strip()
    if len(t) > 28:
        return True
    if span.font_size >= 11.5:
        return True
    if re.match(r"^SECTION\s+", t, re.I):
        return True
    if "SCALE" in t.upper() and len(t) < 40:
        return True
    if t.isupper() and len(t) > 18:
        return True
    return False


def _slugify(text: str, max_len: int = 40) -> str:
    slug = re.sub(r"[^a-zA-Z0-9]+", "_", text.strip().lower()).strip("_")
    return (slug or "region")[:max_len]


def _redact_text_on_crop(crop: Image.Image, spans: List[TextSpan], crop_bbox: Tuple[int, int, int, int]) -> Image.Image:
    img = crop.convert("RGB")
    draw = ImageDraw.Draw(img)
    cx0, cy0, _, _ = crop_bbox
    for span in spans:
        sx0, sy0, sx1, sy1 = span.bbox_px
        pad = 2
        rx0 = int(sx0 - cx0) - pad
        ry0 = int(sy0 - cy0) - pad
        rx1 = int(sx1 - cx0) + pad
        ry1 = int(sy1 - cy0) + pad
        draw.rectangle([rx0, ry0, rx1, ry1], fill=(255, 255, 255))
    return img


def _classify_page(
    page_rgb: np.ndarray,
    text_spans: List[TextSpan],
    tables: List[TableRegion],
    page_name: str,
) -> Tuple[List[DrawingRegion], List[FreeTextRegion]]:
    table_boxes = [tuple(int(v) for v in t.bbox) for t in tables]  # type: ignore[misc]
    drawing_boxes = _detect_drawing_regions(page_rgb, table_boxes, text_spans)

    assigned_span_ids: set[int] = set()
    table_span_ids: set[int] = set()
    for i, span in enumerate(text_spans):
        center = _bbox_center(span.bbox_px)
        for tbox in table_boxes:
            if _center_in_bbox(center, tbox):
                table_span_ids.add(i)

    free_texts: List[FreeTextRegion] = []
    drawing_regions: List[DrawingRegion] = []

    for ft_idx, span in enumerate(text_spans):
        if ft_idx in table_span_ids:
            continue
        center = _bbox_center(span.bbox_px)
        in_drawing = False
        for dbox in drawing_boxes:
            if _center_in_bbox(center, dbox):
                in_drawing = True
                break
        if not in_drawing or _is_free_text(span):
            free_texts.append(
                FreeTextRegion(
                    id=f"text_{len(free_texts) + 1}",
                    bbox=list(span.bbox_px),
                    text=span.text.strip(),
                    font_size_estimate=span.font_size,
                    bold=span.bold,
                    color=f"#{span.color[0]:02X}{span.color[1]:02X}{span.color[2]:02X}",
                    font_name=span.font_name,
                )
            )
            assigned_span_ids.add(ft_idx)

    pil_page = Image.fromarray(page_rgb)
    for d_idx, dbox in enumerate(drawing_boxes):
        x0, y0, x1, y1 = dbox
        crop = pil_page.crop((x0, y0, x1, y1))
        embedded: List[EmbeddedText] = []
        redact_spans: List[TextSpan] = []
        for i, span in enumerate(text_spans):
            if i in assigned_span_ids or i in table_span_ids:
                continue
            center = _bbox_center(span.bbox_px)
            if _center_in_bbox(center, dbox):
                embedded.append(
                    EmbeddedText(
                        text=span.text.strip(),
                        bbox=list(span.bbox_px),
                        type="balloon_number" if len(span.text.strip()) <= 4 else "section_label",
                    )
                )
                redact_spans.append(span)
                assigned_span_ids.add(i)

        label = f"drawing view {d_idx + 1}"
        if embedded:
            sample = next((e.text for e in embedded if len(e.text) > 4), "")
            if sample:
                label = sample[:50]
        filename = f"region_{d_idx + 1:02d}_{_slugify(label)}.png"
        clean_crop = _redact_text_on_crop(crop, redact_spans, dbox)
        buf = io.BytesIO()
        clean_crop.save(buf, format="PNG", optimize=True)
        drawing_regions.append(
            DrawingRegion(
                id=f"region_{d_idx + 1}",
                bbox=[x0, y0, x1, y1],
                label=label,
                filename=filename,
                embedded_text=embedded,
                image_png=buf.getvalue(),
            )
        )

    # Any remaining non-table text → free text
    for i, span in enumerate(text_spans):
        if i in assigned_span_ids or i in table_span_ids:
            continue
        free_texts.append(
            FreeTextRegion(
                id=f"text_{len(free_texts) + 1}",
                bbox=list(span.bbox_px),
                text=span.text.strip(),
                font_size_estimate=span.font_size,
                bold=span.bold,
                color=f"#{span.color[0]:02X}{span.color[1]:02X}{span.color[2]:02X}",
                font_name=span.font_name,
            )
        )

    return drawing_regions, free_texts


def _span_to_text_element(span: TextSpan | FreeTextRegion, bbox: Tuple[float, float, float, float]) -> TextElement:
    if isinstance(span, FreeTextRegion):
        x0, y0, x1, y1 = bbox
        color = (0, 0, 0)
        if span.color.startswith("#") and len(span.color) == 7:
            color = (int(span.color[1:3], 16), int(span.color[3:5], 16), int(span.color[5:7], 16))
        return TextElement(
            text=span.text,
            x=px_to_pt(x0),
            y=px_to_pt(y0),
            width=px_to_pt(max(x1 - x0, 8)),
            height=px_to_pt(max(y1 - y0, span.font_size_estimate * 1.2)),
            font_name=span.font_name,
            font_size=span.font_size_estimate,
            bold=span.bold,
            color=color,
        )
    x0, y0, x1, y1 = bbox
    return TextElement(
        text=span.text,
        x=px_to_pt(x0),
        y=px_to_pt(y0),
        width=px_to_pt(max(x1 - x0, 8)),
        height=px_to_pt(max(y1 - y0, span.font_size * 1.2)),
        font_name=span.font_name,
        font_size=span.font_size,
        bold=span.bold,
        italic=span.italic,
        color=span.color,
    )


def _build_annotated_thumbnail(
    page_rgb: np.ndarray,
    drawing_regions: List[DrawingRegion],
    tables: List[TableRegion],
    free_texts: List[FreeTextRegion],
) -> bytes:
    thumb = Image.fromarray(page_rgb).copy()
    thumb.thumbnail((1400, 1000), Image.Resampling.LANCZOS)
    scale_x = thumb.width / page_rgb.shape[1]
    scale_y = thumb.height / page_rgb.shape[0]
    draw = ImageDraw.Draw(thumb)
    try:
        font = ImageFont.truetype("/System/Library/Fonts/Supplemental/Arial.ttf", 14)
    except Exception:
        font = ImageFont.load_default()

    for region in drawing_regions:
        x0, y0, x1, y1 = region.bbox
        rx0, ry0 = int(x0 * scale_x), int(y0 * scale_y)
        rx1, ry1 = int(x1 * scale_x), int(y1 * scale_y)
        draw.rectangle([rx0, ry0, rx1, ry1], outline=(0, 120, 255), width=2)
        draw.text((rx0 + 4, ry0 + 4), region.filename, fill=(0, 80, 200), font=font)

    for table in tables:
        x0, y0, x1, y1 = table.bbox
        rx0, ry0 = int(x0 * scale_x), int(y0 * scale_y)
        rx1, ry1 = int(x1 * scale_x), int(y1 * scale_y)
        draw.rectangle([rx0, ry0, rx1, ry1], outline=(0, 180, 0), width=2)
        draw.text((rx0 + 4, ry0 + 4), table.label, fill=(0, 120, 0), font=font)

    for ft in free_texts[:30]:
        x0, y0, x1, y1 = ft.bbox
        rx0, ry0 = int(x0 * scale_x), int(y0 * scale_y)
        rx1, ry1 = int(x1 * scale_x), int(y1 * scale_y)
        draw.rectangle([rx0, ry0, rx1, ry1], outline=(220, 120, 0), width=1)

    buf = io.BytesIO()
    thumb.save(buf, format="PNG", optimize=True)
    return buf.getvalue()


def _build_tables_xlsx(tables: List[TableRegion]) -> bytes:
    wb = Workbook()
    default = wb.active
    wb.remove(default)
    if not tables:
        ws = wb.create_sheet("No tables detected")
        ws.append(["No tabular regions were detected on this page."])
    else:
        for table in tables:
            title = re.sub(r"[^A-Za-z0-9 _-]", "", table.label)[:28] or table.id
            ws = wb.create_sheet(title=title[:31])
            ws.append([f"Source: {table.source_location}"])
            ws.append(table.headers)
            for row in table.rows:
                ws.append(row)
            for cell in ws[2]:
                cell.font = Font(bold=True)
                cell.fill = PatternFill("solid", fgColor="D9E1F2")
            ws.column_dimensions["A"].width = 8
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def _build_layout_docx(
    width_pt: float,
    height_pt: float,
    drawing_regions: List[DrawingRegion],
    tables: List[TableRegion],
    free_texts: List[FreeTextRegion],
    text_spans: List[TextSpan],
) -> bytes:
    document = Document()
    if document.paragraphs:
        p = document.paragraphs[0]._element  # noqa: SLF001
        p.getparent().remove(p)

    section = document.sections[0]
    _set_section_size(section, width_pt, height_pt)

    img_paragraph = document.add_paragraph()
    _zero_paragraph_spacing(img_paragraph)
    for img_id, region in enumerate(drawing_regions, start=1):
        x0, y0, x1, y1 = region.bbox
        _add_positioned_image(
            img_paragraph,
            region.image_png,
            px_to_pt(x0),
            px_to_pt(y0),
            px_to_pt(x1 - x0),
            px_to_pt(y1 - y0),
            image_id=img_id,
            behind_doc=True,
            locked=True,
        )

    text_paragraph = document.add_paragraph()
    _zero_paragraph_spacing(text_paragraph)
    box_id = len(drawing_regions) + 1

    span_by_text_bbox: Dict[Tuple[str, Tuple[float, float, float, float]], TextSpan] = {}
    for span in text_spans:
        key = (span.text.strip(), tuple(round(v, 1) for v in span.bbox_px))
        span_by_text_bbox[key] = span

    for region in drawing_regions:
        for emb in region.embedded_text:
            bbox = tuple(emb.bbox)  # type: ignore[assignment]
            key = (emb.text, tuple(round(v, 1) for v in bbox))
            span = span_by_text_bbox.get(key)
            if span:
                el = _span_to_text_element(span, bbox)
            else:
                el = TextElement(
                    text=emb.text,
                    x=px_to_pt(bbox[0]),
                    y=px_to_pt(bbox[1]),
                    width=px_to_pt(max(bbox[2] - bbox[0], 8)),
                    height=px_to_pt(max(bbox[3] - bbox[1], 8)),
                    font_size=8,
                )
            run = text_paragraph.add_run()
            _append_textbox(run, el, box_id, knockout=False)
            box_id += 1

    for table in tables:
        for cell in table.cell_positions:
            bbox = tuple(cell["bbox"])
            el = TextElement(
                text=cell["text"],
                x=px_to_pt(bbox[0]),
                y=px_to_pt(bbox[1]),
                width=px_to_pt(max(bbox[2] - bbox[0], 8)),
                height=px_to_pt(max(bbox[3] - bbox[1], 8)),
                font_size=8,
            )
            run = text_paragraph.add_run()
            _append_textbox(run, el, box_id, knockout=False)
            box_id += 1

    for ft in free_texts:
        bbox = tuple(ft.bbox)  # type: ignore[assignment]
        el = _span_to_text_element(ft, bbox)
        run = text_paragraph.add_run()
        _append_textbox(run, el, box_id, knockout=False)
        box_id += 1

    buf = io.BytesIO()
    document.save(buf)
    return buf.getvalue()


def _full_page_drawing_region(page_rgb: np.ndarray, text_spans: List[TextSpan]) -> DrawingRegion:
    """Fallback: entire page as one text-free layout image."""
    h, w = page_rgb.shape[:2]
    pil = Image.fromarray(page_rgb)
    clean = _redact_text_on_crop(pil, text_spans, (0, 0, w, h))
    buf = io.BytesIO()
    clean.save(buf, format="PNG", optimize=True)
    return DrawingRegion(
        id="region_1",
        bbox=[0, 0, w, h],
        label="full page layout",
        filename="full_page_layout.png",
        image_png=buf.getvalue(),
    )


def _collect_translatable_rows(page: PageAnalysis) -> List[Tuple[str, str, str]]:
    """Return (type, context, source_text) rows for the translation workbook."""
    rows: List[Tuple[str, str, str]] = []
    seen: set[str] = set()

    def add(kind: str, context: str, text: str) -> None:
        t = text.strip()
        if not t or t in seen:
            return
        seen.add(t)
        rows.append((kind, context, t))

    for table in page.tables:
        for row in table.rows:
            for col_idx, cell in enumerate(row):
                header = table.headers[col_idx] if col_idx < len(table.headers) else f"Col {col_idx + 1}"
                add("Table", f"{table.label} — {header}", cell)

    for ft in page.free_texts:
        add("Label / Note", page.page_name, ft.text)

    for region in page.drawing_regions:
        for emb in region.embedded_text:
            add("Callout", region.label, emb.text)

    # Include any remaining PDF text spans not already captured above
    for span in page.text_spans:
        add("Text", page.page_name, span.text)

    return rows


def _build_text_only_docx(pages: List[PageAnalysis]) -> bytes:
    """Plain translation workbook — no layout, no images, real editable text only."""
    document = Document()
    section = document.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.left_margin = Pt(36)
    section.right_margin = Pt(36)
    section.top_margin = Pt(36)
    section.bottom_margin = Pt(36)

    document.add_heading("Translation Extract — Text Only", level=1)
    document.add_paragraph(
        "All translatable text from the drawing, without layout or images. "
        "Type your translation in the Translation column. Works in Word, Excel paste, or Google Docs."
    )

    row_num = 1
    master = document.add_table(rows=1, cols=4)
    master.style = "Table Grid"
    hdr = master.rows[0].cells
    hdr[0].text = "#"
    hdr[1].text = "Type"
    hdr[2].text = "Source Text"
    hdr[3].text = "Translation"

    for page in pages:
        for kind, context, source in _collect_translatable_rows(page):
            row = master.add_row().cells
            row[0].text = str(row_num)
            row[1].text = f"{kind} ({context})" if context else kind
            row[2].text = source
            row[3].text = ""
            row_num += 1

        for table in page.tables:
            document.add_heading(f"{page.page_name} — {table.label}", level=2)
            document.add_paragraph(table.source_location)
            cols = len(table.headers) + 1
            wt = document.add_table(rows=1, cols=cols)
            wt.style = "Table Grid"
            wh = wt.rows[0].cells
            for i, h in enumerate(table.headers):
                wh[i].text = h
            wh[-1].text = "Translation"
            for data_row in table.rows:
                cells = wt.add_row().cells
                for i, val in enumerate(data_row):
                    if i < len(table.headers):
                        cells[i].text = val
                cells[-1].text = ""

    if row_num == 1:
        raise ConversionError("No text found in the PDF to export.")

    buf = io.BytesIO()
    document.save(buf)
    return buf.getvalue()


def _build_images_zip(pages: List[PageAnalysis]) -> bytes:
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for page in pages:
            prefix = f"page_{page.page_index + 1}"
            if not page.drawing_regions:
                continue
            for region in page.drawing_regions:
                zf.writestr(f"{prefix}/{region.filename}", region.image_png)
            # Re-render thumbnail needs page_rgb — skip if not stored; use simple readme per page
            zf.writestr(
                f"{prefix}/README.txt",
                (
                    f"Page: {page.page_name}\n"
                    f"Drawing regions: {len(page.drawing_regions)}\n"
                    "Images are text-free layout crops for DTP reference.\n"
                ).encode("utf-8"),
            )
        zf.writestr(
            "README.txt",
            (
                "Drawing Images Export (text-free layout)\n"
                "========================================\n\n"
                "Each PNG is a drawing region with all text removed.\n"
                "Drop into Word/InDesign as reference or alongside translated text.\n"
            ).encode("utf-8"),
        )
    return zip_buf.getvalue()


def _build_all_tables_xlsx(pages: List[PageAnalysis]) -> bytes:
    all_tables: List[TableRegion] = []
    for page in pages:
        all_tables.extend(page.tables)
    return _build_tables_xlsx(all_tables)


def _analyze_pdf_pages(pdf_bytes: bytes, stem: str) -> List[PageAnalysis]:
    fitz_doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    plumber_doc = pdfplumber.open(io.BytesIO(pdf_bytes))

    if len(fitz_doc) == 0:
        fitz_doc.close()
        plumber_doc.close()
        raise ConversionError("PDF has no pages.")

    results: List[PageAnalysis] = []
    try:
        for page_index in range(len(fitz_doc)):
            zoom = DPI / POINTS_PER_INCH
            fitz_page = fitz_doc[page_index]
            pix = fitz_page.get_pixmap(matrix=fitz.Matrix(zoom, zoom), alpha=False)
            page_rgb = np.frombuffer(pix.samples, dtype=np.uint8).reshape(pix.height, pix.width, pix.n)
            if pix.n == 4:
                page_rgb = cv2.cvtColor(page_rgb, cv2.COLOR_RGBA2RGB)

            page_name = f"{stem}_page{page_index + 1}"
            text_spans = _extract_text_spans(fitz_page, zoom)
            tables = _detect_tables(plumber_doc.pages[page_index], zoom, page_name)
            drawing_regions, free_texts = _classify_page(
                page_rgb, text_spans, tables, page_name
            )
            if not drawing_regions:
                drawing_regions = [_full_page_drawing_region(page_rgb, text_spans)]

            results.append(
                PageAnalysis(
                    page_index=page_index,
                    page_name=page_name,
                    width_pt=fitz_page.rect.width,
                    height_pt=fitz_page.rect.height,
                    page_size_px=(pix.width, pix.height),
                    text_spans=text_spans,
                    drawing_regions=drawing_regions,
                    tables=tables,
                    free_texts=free_texts,
                )
            )
    finally:
        fitz_doc.close()
        plumber_doc.close()
    return results


def process_drawing_images_export(pdf_bytes: bytes, filename: str) -> Tuple[bytes, str]:
    """Output 1: text-free drawing layout images as ZIP."""
    stem = Path(filename).stem
    pages = _analyze_pdf_pages(pdf_bytes, stem)
    if not any(p.drawing_regions for p in pages):
        raise ConversionError("No drawing regions detected in the PDF.")
    return _build_images_zip(pages), f"{stem}_images.zip"


def process_drawing_tables_export(pdf_bytes: bytes, filename: str) -> Tuple[bytes, str]:
    """Output 2: editable Excel tables."""
    stem = Path(filename).stem
    pages = _analyze_pdf_pages(pdf_bytes, stem)
    tables = [t for p in pages for t in p.tables]
    if not tables:
        raise ConversionError(
            "No tables detected in the PDF. Try the Text Only export for labels and notes."
        )
    return _build_all_tables_xlsx(pages), f"{stem}_tables.xlsx"


def process_drawing_text_export(pdf_bytes: bytes, filename: str) -> Tuple[bytes, str]:
    """Output 3: plain editable text workbook — no layout, no images."""
    stem = Path(filename).stem
    pages = _analyze_pdf_pages(pdf_bytes, stem)
    return _build_text_only_docx(pages), f"{stem}_text.docx"


def process_technical_drawing_pdf(pdf_bytes: bytes, filename: str) -> Tuple[bytes, str]:
    """Legacy combined ZIP (all 3 outputs). Prefer separate export functions."""
    stem = Path(filename).stem
    pages = _analyze_pdf_pages(pdf_bytes, stem)
    all_files: Dict[str, bytes] = {}
    for page in pages:
        prefix = f"page_{page.page_index + 1}"
        for region in page.drawing_regions:
            all_files[f"{prefix}/output_1_images/{region.filename}"] = region.image_png
        all_files[f"{prefix}/output_2_tables/tables.xlsx"] = _build_tables_xlsx(page.tables)
        all_files[f"{prefix}/output_3_text/text_only.docx"] = _build_text_only_docx([page])
        all_files[f"{prefix}/page_manifest.json"] = json.dumps(
            page.to_manifest().to_dict(), indent=2
        ).encode("utf-8")
    all_files["README.txt"] = b"See output_1_images, output_2_tables, output_3_text folders per page.\n"
    zip_buf = io.BytesIO()
    with zipfile.ZipFile(zip_buf, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for arcname, data in sorted(all_files.items()):
            zf.writestr(arcname, data)
    return zip_buf.getvalue(), f"{stem}_technical_drawing.zip"
