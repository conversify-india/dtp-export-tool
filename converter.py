"""
DWG/PDF → Editable DTP Export Tool — core conversion pipeline.

Extracts text with spatial metadata, renders a locked visual background,
and overlays editable text layers in DOCX or PDF output.
"""

from __future__ import annotations

import io
import logging
import re
import tempfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import List, Literal, Optional, Tuple
from xml.sax.saxutils import escape

import fitz  # PyMuPDF
from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import qn
from docx.shared import Emu, Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont

TEXT_ENTITY_TYPES = frozenset({"TEXT", "MTEXT", "ATTRIB", "ATTDEF"})

OutputFormat = Literal["pdf", "docx"]
DPI = 300
POINTS_PER_INCH = 72.0
MM_PER_INCH = 25.4
EMU_PER_INCH = 914400
EMU_PER_POINT = 12700
# Scale large engineering sheets to fit a typical Word window (avoids "half page" clipping)
WORD_MAX_PAGE_WIDTH_PT = 10 * POINTS_PER_INCH

FONT_FALLBACKS = {
    "arial": "Arial",
    "helvetica": "Arial",
    "helv": "Arial",
    "swiss": "Arial",
    "times": "Times New Roman",
    "timesnewroman": "Times New Roman",
    "times new roman": "Times New Roman",
    "times-roman": "Times New Roman",
    "courier": "Courier New",
    "couriernew": "Courier New",
    "courier new": "Courier New",
    "calibri": "Calibri",
    "verdana": "Verdana",
    "tahoma": "Tahoma",
    "georgia": "Georgia",
    "trebuchet": "Trebuchet MS",
    "comicsans": "Comic Sans MS",
    "symbol": "Symbol",
    "zapfdingbats": "Zapf Dingbats",
    "simplex": "Arial",
    "romans": "Times New Roman",
    "romand": "Arial",
    "romanc": "Courier New",
    "txt": "Courier New",
    "isocp": "Courier New",
    "isocpeur": "Courier New",
    "standard": "Arial",
}


@dataclass
class TextElement:
    text: str
    x: float  # points from left edge
    y: float  # points from top edge
    width: float
    height: float
    font_name: str = "Arial"
    font_size: float = 10.0
    bold: bool = False
    italic: bool = False
    color: Tuple[int, int, int] = (0, 0, 0)
    rotation: float = 0.0
    alignment: str = "left"


@dataclass
class PageContent:
    width_pt: float
    height_pt: float
    background_png: bytes
    text_elements: List[TextElement] = field(default_factory=list)
    visual_background_png: Optional[bytes] = None

    @property
    def docx_background(self) -> bytes:
        """Full-fidelity page image for Word (geometry, images, and all visuals)."""
        return self.visual_background_png or self.background_png


class ConversionError(Exception):
    """Raised when a file cannot be converted."""


def normalize_font_name(font_name: str) -> str:
    if not font_name:
        return "Arial"
    cleaned = re.sub(r"[^a-zA-Z0-9 ]+", "", font_name).strip().lower()
    if cleaned in FONT_FALLBACKS:
        return FONT_FALLBACKS[cleaned]
    for key, value in FONT_FALLBACKS.items():
        if key in cleaned or cleaned in key:
            return value
    base = font_name.split("+")[-1].split(",")[0].strip()
    if base:
        return base
    return "Arial"


def parse_color(value) -> Tuple[int, int, int]:
    if value is None:
        return (0, 0, 0)
    if isinstance(value, (list, tuple)) and len(value) >= 3:
        parts = value[:3]
        if all(0 <= p <= 1 for p in parts):
            return tuple(int(p * 255) for p in parts)  # type: ignore[return-value]
        return tuple(int(p) for p in parts)  # type: ignore[return-value]
    if isinstance(value, int):
        return ((value >> 16) & 255, (value >> 8) & 255, value & 255)
    return (0, 0, 0)


def detect_file_type(filename: str, content: bytes) -> str:
    ext = Path(filename).suffix.lower()
    if ext in {".dwg", ".dxf"}:
        return ext.lstrip(".")
    if ext == ".pdf":
        return "pdf"
    if content[:4] == b"%PDF":
        return "pdf"
    if content[:22] == b"AutoCAD Binary DXF\r\n\x1a":
        return "dxf"
    # DWG magic varies by version; common signatures
    if len(content) >= 6 and content[:6] in {b"AC1015", b"AC1018", b"AC1021", b"AC1024", b"AC1027", b"AC1032"}:
        return "dwg"
    if content.startswith(b"  0\nSECTION") or content.startswith(b"  0\r\nSECTION"):
        return "dxf"
    raise ConversionError(f"Unsupported file type: {ext or 'unknown'}")


def is_dwg_supported() -> bool:
    """Return True when ODA File Converter is available for binary DWG files."""
    try:
        from ezdxf.addons import odafc

        return odafc.is_installed()
    except Exception:
        return False


def convert_dwg_to_dxf(dwg_path: Path) -> Path:
    """Convert binary DWG to DXF using ODA File Converter when available."""
    try:
        from ezdxf.addons import odafc
    except ImportError as exc:
        raise ConversionError("DWG support requires ezdxf with the ODA addon.") from exc

    if not odafc.is_installed():
        raise ConversionError(
            "Binary DWG files require ODA File Converter (free). "
            "Install from https://www.opendesign.com/guestfiles/oda_file_converter "
            "— choose the macOS Apple Silicon or Intel build, drag the app to Applications, "
            "then restart the server. Alternatively, upload a DXF export from AutoCAD."
        )

    out_dir = dwg_path.parent / "oda_out"
    out_dir.mkdir(exist_ok=True)
    try:
        odafc.convert(str(dwg_path), str(out_dir), version="R2018", fmt="DXF")
    except Exception as exc:
        raise ConversionError(f"ODA conversion failed: {exc}") from exc

    dxf_path = out_dir / f"{dwg_path.stem}.dxf"
    if not dxf_path.exists():
        matches = list(out_dir.glob("*.dxf"))
        if not matches:
            raise ConversionError("ODA File Converter did not produce a DXF output.")
        dxf_path = matches[0]
    return dxf_path


def clean_mtext(text: str) -> str:
    """Strip common MTEXT control codes."""
    if not text:
        return ""
    text = text.replace("\\P", "\n").replace("\\p", "\n")
    text = re.sub(r"\\[fF]\s*[^;]+;", "", text)
    text = re.sub(r"\\[cC]\d+;", "", text)
    text = re.sub(r"\\[lL]\d+;", "", text)
    text = re.sub(r"\\[Hh]\d+(?:\.\d+)?x\d+(?:\.\d+)?;", "", text)
    text = re.sub(r"\\[Ww]\d+(?:\.\d+)?;", "", text)
    text = re.sub(r"\\[Qq]\d+;", "", text)
    text = re.sub(r"\\[Tt]\d+(?:\.\d+)?;", "", text)
    text = re.sub(r"\\[Aa]\d+;", "", text)
    text = re.sub(r"\\[Oo]\d+;", "", text)
    text = re.sub(r"\\[Ss]\d+;", "", text)
    text = re.sub(r"\\[Uu]\d+;", "", text)
    text = re.sub(r"\\~", " ", text)
    text = text.replace("%%d", "°").replace("%%p", "±").replace("%%c", "Ø")
    text = re.sub(r"\\[{}\\]", "", text)
    return text.strip()


def _entity_color(entity, doc) -> Tuple[int, int, int]:
    try:
        aci = entity.dxf.color
        if aci == 256:  # BYLAYER
            layer = doc.layers.get(entity.dxf.layer)
            aci = layer.color if layer else 7
        if aci == 0:  # BYBLOCK
            aci = 7
        if aci < 0:
            aci = abs(aci)
        # ACI 7 is black-on-paper in CAD viewers; ezdxf returns white RGB.
        if aci == 7:
            return (0, 0, 0)
        from ezdxf.colors import aci2rgb

        rgb = aci2rgb(aci)
        return (rgb.r, rgb.g, rgb.b)
    except Exception:
        return (0, 0, 0)


def mm_to_pt(mm: float) -> float:
    return mm * POINTS_PER_INCH / MM_PER_INCH


def _scale_page_content(page: PageContent, scale: float) -> PageContent:
    if scale == 1.0:
        return page
    scaled_text = [
        TextElement(
            text=el.text,
            x=el.x * scale,
            y=el.y * scale,
            width=el.width * scale,
            height=el.height * scale,
            font_name=el.font_name,
            font_size=el.font_size * scale,
            bold=el.bold,
            italic=el.italic,
            color=el.color,
            rotation=el.rotation,
            alignment=el.alignment,
        )
        for el in page.text_elements
    ]
    def _resize_png_bytes(png_bytes: bytes) -> bytes:
        img = Image.open(io.BytesIO(png_bytes))
        new_w = max(int(img.width * scale), 1)
        new_h = max(int(img.height * scale), 1)
        resized = img.resize((new_w, new_h), Image.Resampling.LANCZOS)
        out = io.BytesIO()
        resized.save(out, format="PNG", optimize=True)
        return out.getvalue()

    visual = page.visual_background_png
    return PageContent(
        width_pt=page.width_pt * scale,
        height_pt=page.height_pt * scale,
        background_png=_resize_png_bytes(page.background_png),
        text_elements=scaled_text,
        visual_background_png=_resize_png_bytes(visual) if visual else None,
    )


def _fit_page_for_word(page: PageContent) -> PageContent:
    if page.width_pt <= WORD_MAX_PAGE_WIDTH_PT:
        return page
    return _scale_page_content(page, WORD_MAX_PAGE_WIDTH_PT / page.width_pt)


def _entity_font_style(entity, doc) -> Tuple[str, bool, bool]:
    style_name = getattr(entity.dxf, "style", None) or "Standard"
    font_name = "Arial"
    bold = False
    italic = False
    try:
        style = doc.styles.get(style_name)
        if style:
            font_name = style.dxf.font or font_name
            if style.dxf.flags & 2:
                italic = True
    except Exception:
        pass
    return normalize_font_name(font_name), bold, italic


def _iter_dxf_entities(layout_entities) -> List:
    """Expand INSERT blocks so nested geometry and text are included."""
    expanded = []
    for entity in layout_entities:
        if entity.dxftype() == "INSERT":
            try:
                expanded.extend(entity.virtual_entities())
            except Exception as exc:
                logger.warning("Could not expand INSERT %s: %s", entity.dxf.name, exc)
        else:
            expanded.append(entity)
    return expanded


def _matplotlib_color(entity, doc) -> Tuple[float, float, float]:
    r, g, b = _entity_color(entity, doc)
    return (r / 255.0, g / 255.0, b / 255.0)


def _plot_dxf_entity(ax, entity, doc) -> None:
    """Plot a single non-text DXF entity with matplotlib."""
    import matplotlib.pyplot as plt
    import matplotlib.patches as mpatches

    dxftype = entity.dxftype()
    color = _matplotlib_color(entity, doc)
    lw = 0.35
    try:
        if dxftype == "LINE":
            ax.plot(
                [entity.dxf.start.x, entity.dxf.end.x],
                [entity.dxf.start.y, entity.dxf.end.y],
                color=color,
                linewidth=lw,
                solid_capstyle="round",
            )
        elif dxftype == "LWPOLYLINE":
            points = list(entity.get_points("xy"))
            if len(points) >= 2:
                if entity.closed:
                    points = points + [points[0]]
                xs, ys = zip(*points)
                ax.plot(xs, ys, color=color, linewidth=lw)
        elif dxftype == "CIRCLE":
            circle = plt.Circle(
                (entity.dxf.center.x, entity.dxf.center.y),
                entity.dxf.radius,
                fill=False,
                edgecolor=color,
                linewidth=lw,
            )
            ax.add_patch(circle)
        elif dxftype == "ARC":
            arc = mpatches.Arc(
                (entity.dxf.center.x, entity.dxf.center.y),
                entity.dxf.radius * 2,
                entity.dxf.radius * 2,
                angle=0,
                theta1=entity.dxf.start_angle,
                theta2=entity.dxf.end_angle,
                edgecolor=color,
                linewidth=lw,
            )
            ax.add_patch(arc)
        elif dxftype == "ELLIPSE":
            ellipse = mpatches.Ellipse(
                (entity.dxf.center.x, entity.dxf.center.y),
                entity.dxf.major_axis.magnitude * 2,
                entity.dxf.major_axis.magnitude * 2 * entity.dxf.ratio,
                angle=entity.dxf.major_axis.angle_degrees,
                fill=False,
                edgecolor=color,
                linewidth=lw,
            )
            ax.add_patch(ellipse)
        elif dxftype == "POLYLINE":
            points = [(v.dxf.location.x, v.dxf.location.y) for v in entity.vertices()]
            if len(points) >= 2:
                if entity.is_closed:
                    points = points + [points[0]]
                xs, ys = zip(*points)
                ax.plot(xs, ys, color=color, linewidth=lw)
        elif dxftype == "SOLID":
            pts = [
                (entity.dxf.vtx0.x, entity.dxf.vtx0.y),
                (entity.dxf.vtx1.x, entity.dxf.vtx1.y),
                (entity.dxf.vtx2.x, entity.dxf.vtx2.y),
            ]
            if hasattr(entity.dxf, "vtx3"):
                pts.append((entity.dxf.vtx3.x, entity.dxf.vtx3.y))
            if len(pts) >= 3:
                poly = mpatches.Polygon(pts, closed=True, facecolor=color, edgecolor=color, linewidth=0.2)
                ax.add_patch(poly)
    except Exception as exc:
        logger.warning("Could not plot %s entity: %s", dxftype, exc)


def _dxf_mm_to_img_px(
    x: float,
    y: float,
    min_x: float,
    min_y: float,
    max_x: float,
    max_y: float,
    pad_frac: float,
    img_w: int,
    img_h: int,
) -> Tuple[float, float]:
    dxf_w = max(max_x - min_x, 1e-6)
    dxf_h = max(max_y - min_y, 1e-6)
    pad_x = dxf_w * pad_frac
    pad_y = dxf_h * pad_frac
    xmin, xmax = min_x - pad_x, max_x + pad_x
    ymin, ymax = min_y - pad_y, max_y + pad_y
    px = (x - xmin) / max(xmax - xmin, 1e-6) * img_w
    py = (ymax - y) / max(ymax - ymin, 1e-6) * img_h
    return px, py


def _try_load_dxf_image(entity, dxf_path: Path) -> Optional[Image.Image]:
    try:
        idef = entity.image_def
        raw_path = str(idef.dxf.filename)
        dxf_dir = dxf_path.parent
        candidates = [
            Path(raw_path),
            dxf_dir / raw_path,
            dxf_dir / Path(raw_path).name,
        ]
        for candidate in candidates:
            if candidate.is_file():
                return Image.open(candidate).convert("RGBA")
    except Exception as exc:
        logger.warning("Could not load DXF image %s: %s", getattr(entity.dxf, "handle", "?"), exc)
    return None


def _composite_dxf_images_on_background(
    background_png: bytes,
    entities: List,
    dxf_path: Path,
    min_x: float,
    min_y: float,
    max_x: float,
    max_y: float,
    pad_frac: float = 0.02,
) -> bytes:
    base = Image.open(io.BytesIO(background_png)).convert("RGBA")
    img_w, img_h = base.size

    for entity in entities:
        if entity.dxftype() != "IMAGE":
            continue
        overlay = _try_load_dxf_image(entity, dxf_path)
        if overlay is None:
            continue
        try:
            insert = entity.dxf.insert
            u = entity.dxf.u_pixel
            v = entity.dxf.v_pixel
            iw = float(entity.dxf.image_size[0])
            ih = float(entity.dxf.image_size[1])
            x0, y0 = _dxf_mm_to_img_px(insert.x, insert.y, min_x, min_y, max_x, max_y, pad_frac, img_w, img_h)
            x1, y1 = _dxf_mm_to_img_px(
                insert.x + u.x * iw,
                insert.y + u.y * iw,
                min_x,
                min_y,
                max_x,
                max_y,
                pad_frac,
                img_w,
                img_h,
            )
            x2, y2 = _dxf_mm_to_img_px(
                insert.x + v.x * ih,
                insert.y + v.y * ih,
                min_x,
                min_y,
                max_x,
                max_y,
                pad_frac,
                img_w,
                img_h,
            )
            target_w = max(int(((x1 - x0) ** 2 + (y1 - y0) ** 2) ** 0.5), 1)
            target_h = max(int(((x2 - x0) ** 2 + (y2 - y0) ** 2) ** 0.5), 1)
            resized = overlay.resize((target_w, target_h), Image.Resampling.LANCZOS)
            base.alpha_composite(resized, (int(min(x0, x1)), int(min(y0, y2))))
        except Exception as exc:
            logger.warning("Could not composite DXF image: %s", exc)

    out = io.BytesIO()
    base.convert("RGB").save(out, format="PNG", optimize=True)
    return out.getvalue()


def _render_dxf_geometry_background(
    doc,
    entities: List,
    min_x: float,
    min_y: float,
    max_x: float,
    max_y: float,
    pad_frac: float = 0.02,
    render_dpi: int = DPI,
) -> Tuple[bytes, float, float]:
    """
    Render DXF geometry to PNG using matplotlib directly.

    EPLAN and similar exports often place geometry inside INSERT blocks.
    ezdxf's matplotlib Frontend frequently renders those as a blank image,
    so we plot LINE / LWPOLYLINE / ARC / CIRCLE entities ourselves.
    """
    import matplotlib

    matplotlib.use("Agg")
    import matplotlib.pyplot as plt

    dxf_w = max(max_x - min_x, 1e-6)
    dxf_h = max(max_y - min_y, 1e-6)
    pad_x = dxf_w * pad_frac
    pad_y = dxf_h * pad_frac
    width_pt, height_pt = _page_size_from_extents(min_x, min_y, max_x, max_y, pad_frac)
    fig_w_in = width_pt / POINTS_PER_INCH
    fig_h_in = height_pt / POINTS_PER_INCH
    render_dpi = render_dpi

    fig = plt.figure(figsize=(fig_w_in, fig_h_in), dpi=render_dpi)
    ax = fig.add_axes([0, 0, 1, 1])
    ax.set_aspect("equal")
    ax.set_xlim(min_x - pad_x, max_x + pad_x)
    ax.set_ylim(min_y - pad_y, max_y + pad_y)

    for entity in entities:
        if entity.dxftype() in TEXT_ENTITY_TYPES:
            continue
        _plot_dxf_entity(ax, entity, doc)

    ax.axis("off")
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=render_dpi, facecolor="white", pad_inches=0)
    plt.close(fig)

    return buf.getvalue(), width_pt, height_pt


def _page_size_from_extents(min_x: float, min_y: float, max_x: float, max_y: float, pad_frac: float = 0.02) -> Tuple[float, float]:
    """Page size in points from DXF extents (mm) with a small uniform margin."""
    dxf_w = max(max_x - min_x, 1e-6)
    dxf_h = max(max_y - min_y, 1e-6)
    return mm_to_pt(dxf_w * (1 + 2 * pad_frac)), mm_to_pt(dxf_h * (1 + 2 * pad_frac))


def _estimate_text_width_pt(text: str, font_size_pt: float) -> float:
    return max(len(text) * font_size_pt * 0.58, font_size_pt * 2.5)


def _deduplicate_text_elements(elements: List[TextElement], tolerance: float = 4.0) -> List[TextElement]:
    """Remove duplicate or colocated overlapping labels extracted from the source file."""
    kept: List[TextElement] = []
    for el in elements:
        text = el.text.strip()
        if not text:
            continue
        replaced = False
        for i, existing in enumerate(kept):
            dx = abs(el.x - existing.x)
            dy = abs(el.y - existing.y)
            if dx >= tolerance or dy >= tolerance:
                continue
            et = existing.text.strip()
            if text == et or text in et or et in text:
                if len(text) >= len(et):
                    kept[i] = el
                replaced = True
                break
        if not replaced:
            kept.append(el)
    return kept


def _finalize_text_elements(elements: List[TextElement]) -> List[TextElement]:
    """Widen boxes and drop duplicates so Word does not render doubled/garbled text."""
    cleaned = _deduplicate_text_elements(elements)
    finalized: List[TextElement] = []
    for el in cleaned:
        font_size = max(el.font_size, 5.0)
        width = max(el.width, _estimate_text_width_pt(el.text, font_size))
        height = max(el.height, font_size * 1.25)
        finalized.append(
            TextElement(
                text=el.text,
                x=el.x,
                y=el.y,
                width=width,
                height=height,
                font_name=el.font_name,
                font_size=font_size,
                bold=el.bold,
                italic=el.italic,
                color=el.color,
                rotation=el.rotation,
                alignment=el.alignment,
            )
        )
    return finalized


def _map_dxf_text_to_page(
    text_elements: List[TextElement],
    min_x: float,
    min_y: float,
    max_x: float,
    max_y: float,
    width_pt: float,
    height_pt: float,
    pad_frac: float = 0.02,
) -> List[TextElement]:
    """Map DXF mm coordinates to page points — must match the matplotlib background axes."""
    dxf_w = max(max_x - min_x, 1e-6)
    dxf_h = max(max_y - min_y, 1e-6)
    pad_x = dxf_w * pad_frac
    pad_y = dxf_h * pad_frac
    xmin = min_x - pad_x
    xmax = max_x + pad_x
    ymin = min_y - pad_y
    ymax = max_y + pad_y
    span_x = xmax - xmin
    span_y = ymax - ymin
    scale_x = width_pt / span_x
    scale_y = height_pt / span_y

    mapped: List[TextElement] = []
    for el in text_elements:
        px = (el.x - xmin) * scale_x
        py = (ymax - el.y) * scale_y - el.height * scale_y
        mapped.append(
            TextElement(
                text=el.text,
                x=px,
                y=max(py, 0),
                width=max(el.width * scale_x, 8),
                height=max(el.height * scale_y, 6),
                font_name=el.font_name,
                font_size=max(el.font_size * scale_y, 4),
                bold=el.bold,
                italic=el.italic,
                color=el.color,
                rotation=el.rotation,
                alignment=el.alignment,
            )
        )
    return _finalize_text_elements(mapped)


def extract_dxf_pages(dxf_path: Path) -> List[PageContent]:
    import ezdxf
    from ezdxf.bbox import extents

    try:
        doc = ezdxf.readfile(str(dxf_path))
    except ezdxf.DXFStructureError as exc:
        raise ConversionError(f"Invalid DXF structure: {exc}") from exc

    msp = doc.modelspace()
    all_entities = _iter_dxf_entities(msp)
    text_elements: List[TextElement] = []

    def add_text(text: str, insert, height: float, rotation: float, entity) -> None:
        if not text or not str(text).strip():
            return
        font_name, bold, italic = _entity_font_style(entity, doc)
        color = _entity_color(entity, doc)
        h = max(float(height or 2.5), 1.0)
        w = max(len(text) * h * 0.55, h * 2)
        text_elements.append(
            TextElement(
                text=str(text).strip(),
                x=float(insert[0]),
                y=float(insert[1]),
                width=w,
                height=h * 1.4,
                font_name=font_name,
                font_size=h,
                bold=bold,
                italic=italic,
                color=color,
                rotation=float(rotation or 0),
            )
        )

    for entity in all_entities:
        dxftype = entity.dxftype()
        try:
            if dxftype == "TEXT":
                add_text(
                    entity.dxf.text,
                    entity.dxf.insert,
                    entity.dxf.height,
                    getattr(entity.dxf, "rotation", 0),
                    entity,
                )
            elif dxftype == "MTEXT":
                add_text(
                    clean_mtext(entity.text),
                    entity.dxf.insert,
                    entity.dxf.char_height,
                    getattr(entity.dxf, "rotation", 0),
                    entity,
                )
            elif dxftype in {"ATTRIB", "ATTDEF"}:
                add_text(
                    entity.dxf.text,
                    entity.dxf.insert,
                    entity.dxf.height,
                    getattr(entity.dxf, "rotation", 0),
                    entity,
                )
            elif dxftype == "DIMENSION":
                dim_text = ""
                if entity.dxf.hasattr("text") and entity.dxf.text:
                    dim_text = entity.dxf.text
                else:
                    try:
                        dim_text = entity.get_measurement()
                    except Exception:
                        dim_text = ""
                if dim_text:
                    insert = getattr(entity.dxf, "text_midpoint", None) or entity.dxf.defpoint
                    add_text(
                        str(dim_text),
                        insert,
                        getattr(entity.dxf, "dimtxt", 2.5) or 2.5,
                        0,
                        entity,
                    )
        except Exception as exc:
            logger.warning("Skipping entity %s: %s", dxftype, exc)

    ext = extents(all_entities)
    min_x, min_y = ext.extmin.x, ext.extmin.y
    max_x, max_y = ext.extmax.x, ext.extmax.y

    background_png, width_pt, height_pt = _render_dxf_geometry_background(
        doc, all_entities, min_x, min_y, max_x, max_y, render_dpi=DPI // 2
    )
    visual_background_png = _render_dxf_geometry_background(
        doc, all_entities, min_x, min_y, max_x, max_y, render_dpi=DPI
    )[0]
    visual_background_png = _composite_dxf_images_on_background(
        visual_background_png,
        all_entities,
        dxf_path,
        min_x,
        min_y,
        max_x,
        max_y,
    )
    text_elements = _map_dxf_text_to_page(
        text_elements, min_x, min_y, max_x, max_y, width_pt, height_pt
    )

    return [
        PageContent(
            width_pt=width_pt,
            height_pt=height_pt,
            background_png=background_png,
            visual_background_png=visual_background_png,
            text_elements=text_elements,
        )
    ]


def _render_pdf_background_without_text(page: fitz.Page, mat: fitz.Matrix) -> bytes:
    """Render page graphics without text so overlays don't appear doubled."""
    src_doc = page.parent
    page_idx = page.number

    bg_doc = fitz.open()
    bg_doc.insert_pdf(src_doc, from_page=page_idx, to_page=page_idx)
    bg_page = bg_doc[0]

    for block in bg_page.get_text("dict", flags=fitz.TEXT_PRESERVE_WHITESPACE).get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            for span in line.get("spans", []):
                bbox = fitz.Rect(span["bbox"])
                bg_page.add_redact_annot(bbox, fill=(1, 1, 1))

    bg_page.apply_redactions(images=fitz.PDF_REDACT_IMAGE_NONE)
    pix = bg_page.get_pixmap(matrix=mat, alpha=False)
    background_png = pix.tobytes("png")
    bg_doc.close()
    return background_png


def extract_pdf_pages(pdf_bytes: bytes) -> List[PageContent]:
    doc = fitz.open(stream=pdf_bytes, filetype="pdf")
    pages: List[PageContent] = []

    zoom = DPI / POINTS_PER_INCH
    mat = fitz.Matrix(zoom, zoom)

    for page in doc:
        rect = page.rect
        width_pt = rect.width
        height_pt = rect.height

        text_elements: List[TextElement] = []
        blocks = page.get_text("dict", flags=fitz.TEXT_PRESERVE_WHITESPACE).get("blocks", [])
        for block in blocks:
            if block.get("type") != 0:
                continue
            for line in block.get("lines", []):
                for span in line.get("spans", []):
                    text = span.get("text", "")
                    if not text.strip():
                        continue
                    x0, y0, x1, y1 = span["bbox"]
                    font_name = normalize_font_name(span.get("font", "Arial"))
                    font_size = float(span.get("size", 10))
                    flags = int(span.get("flags", 0))
                    bold = bool(flags & 2**4)
                    italic = bool(flags & 2**1)
                    color = parse_color(span.get("color"))
                    text_elements.append(
                        TextElement(
                            text=text,
                            x=x0,
                            y=y0,
                            width=max(x1 - x0, _estimate_text_width_pt(text, font_size)),
                            height=max(y1 - y0, font_size * 1.25),
                            font_name=font_name,
                            font_size=font_size,
                            bold=bold,
                            italic=italic,
                            color=color,
                        )
                    )

        text_elements = _finalize_text_elements(text_elements)

        visual_background_png = page.get_pixmap(matrix=mat, alpha=False).tobytes("png")
        background_png = _render_pdf_background_without_text(page, mat)

        pages.append(
            PageContent(
                width_pt=width_pt,
                height_pt=height_pt,
                background_png=background_png,
                visual_background_png=visual_background_png,
                text_elements=text_elements,
            )
        )

    doc.close()
    return pages


def _set_section_size(section, width_pt: float, height_pt: float) -> None:
    if width_pt > height_pt:
        section.orientation = WD_ORIENT.LANDSCAPE
    else:
        section.orientation = WD_ORIENT.PORTRAIT
    section.page_width = Emu(int(width_pt * EMU_PER_POINT))
    section.page_height = Emu(int(height_pt * EMU_PER_POINT))
    section.left_margin = Pt(0)
    section.right_margin = Pt(0)
    section.top_margin = Pt(0)
    section.bottom_margin = Pt(0)
    section.header_distance = Pt(0)
    section.footer_distance = Pt(0)
    pg_sz = section._sectPr.find(qn("w:pgSz"))  # noqa: SLF001
    if pg_sz is not None and width_pt > height_pt:
        pg_sz.set(qn("w:orient"), "landscape")


def _zero_paragraph_spacing(paragraph) -> None:
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing_rule = WD_LINE_SPACING.EXACTLY
    pf.line_spacing = Pt(1)


def _alignment_to_wd(alignment: str):
    mapping = {
        "left": WD_ALIGN_PARAGRAPH.LEFT,
        "center": WD_ALIGN_PARAGRAPH.CENTER,
        "right": WD_ALIGN_PARAGRAPH.RIGHT,
        "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
    }
    return mapping.get(alignment, WD_ALIGN_PARAGRAPH.LEFT)


def _get_pil_font(font_name: str, size: int, bold: bool = False, italic: bool = False):
    """Best-effort system font lookup for burning text into preview images."""
    candidates = [
        "/System/Library/Fonts/Supplemental/Arial.ttf",
        "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
        "/Library/Fonts/Arial.ttf",
        "/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf",
        "/usr/share/fonts/TTF/DejaVuSans.ttf",
    ]
    if bold:
        candidates = [
            "/System/Library/Fonts/Supplemental/Arial Bold.ttf",
            "/System/Library/Fonts/Supplemental/Arial.ttf",
        ] + candidates
    for path in candidates:
        if Path(path).exists():
            try:
                return ImageFont.truetype(path, size)
            except Exception:
                continue
    return ImageFont.load_default()


def _burn_text_into_image(
    background_png: bytes,
    text_elements: List[TextElement],
    width_pt: float,
    height_pt: float,
) -> bytes:
    """Draw text labels onto the geometry image so all viewers see content."""
    img = Image.open(io.BytesIO(background_png)).convert("RGB")
    draw = ImageDraw.Draw(img)
    px_per_pt_x = img.width / max(width_pt, 1)
    px_per_pt_y = img.height / max(height_pt, 1)

    for el in text_elements:
        if not el.text.strip():
            continue
        font_size = max(int(el.font_size * px_per_pt_y * 0.82), 7)
        font = _get_pil_font(el.font_name, font_size, el.bold, el.italic)
        x = int(el.x * px_per_pt_x)
        y = int(el.y * px_per_pt_y)
        draw.text((x, y), el.text, fill=el.color, font=font)

    out = io.BytesIO()
    img.save(out, format="PNG", optimize=True)
    return out.getvalue()


def _add_background_image(paragraph, image_bytes: bytes, width_emu: int, height_emu: int) -> None:
    """Full-page geometry image locked behind all text (Word/LibreOffice editable mode)."""
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1

    run = paragraph.add_run()
    picture = run.add_picture(io.BytesIO(image_bytes), width=Emu(width_emu), height=Emu(height_emu))
    inline = picture._inline  # noqa: SLF001
    graphic = inline.graphic

    anchor = OxmlElement("wp:anchor")
    anchor.set("distT", "0")
    anchor.set("distB", "0")
    anchor.set("distL", "0")
    anchor.set("distR", "0")
    anchor.set("simplePos", "0")
    anchor.set("relativeHeight", "1")
    anchor.set("behindDoc", "1")
    anchor.set("locked", "1")
    anchor.set("layoutInCell", "0")
    anchor.set("allowOverlap", "1")

    simple_pos = OxmlElement("wp:simplePos")
    simple_pos.set("x", "0")
    simple_pos.set("y", "0")
    anchor.append(simple_pos)

    pos_h = OxmlElement("wp:positionH")
    pos_h.set("relativeFrom", "page")
    pos_offset_h = OxmlElement("wp:posOffset")
    pos_offset_h.text = "0"
    pos_h.append(pos_offset_h)
    anchor.append(pos_h)

    pos_v = OxmlElement("wp:positionV")
    pos_v.set("relativeFrom", "page")
    pos_offset_v = OxmlElement("wp:posOffset")
    pos_offset_v.text = "0"
    pos_v.append(pos_offset_v)
    anchor.append(pos_v)

    extent = OxmlElement("wp:extent")
    extent.set("cx", str(width_emu))
    extent.set("cy", str(height_emu))
    anchor.append(extent)

    effect_extent = OxmlElement("wp:effectExtent")
    effect_extent.set("l", "0")
    effect_extent.set("t", "0")
    effect_extent.set("r", "0")
    effect_extent.set("b", "0")
    anchor.append(effect_extent)

    wrap_none = OxmlElement("wp:wrapNone")
    anchor.append(wrap_none)

    doc_pr = OxmlElement("wp:docPr")
    doc_pr.set("id", "1")
    doc_pr.set("name", "Background")
    anchor.append(doc_pr)

    c_nv_graphic_frame_pr = OxmlElement("wp:cNvGraphicFramePr")
    anchor.append(c_nv_graphic_frame_pr)
    anchor.append(graphic)
    inline.getparent().replace(inline, anchor)


def _add_positioned_image(
    paragraph,
    image_bytes: bytes,
    x_pt: float,
    y_pt: float,
    width_pt: float,
    height_pt: float,
    *,
    image_id: int = 1,
    behind_doc: bool = True,
    locked: bool = True,
) -> None:
    """Place a locked image at an absolute page position (for inset drawing regions)."""
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1

    width_emu = int(width_pt * EMU_PER_POINT)
    height_emu = int(height_pt * EMU_PER_POINT)
    left_emu = int(x_pt * EMU_PER_POINT)
    top_emu = int(y_pt * EMU_PER_POINT)

    run = paragraph.add_run()
    picture = run.add_picture(io.BytesIO(image_bytes), width=Emu(width_emu), height=Emu(height_emu))
    inline = picture._inline  # noqa: SLF001
    graphic = inline.graphic

    anchor = OxmlElement("wp:anchor")
    anchor.set("distT", "0")
    anchor.set("distB", "0")
    anchor.set("distL", "0")
    anchor.set("distR", "0")
    anchor.set("simplePos", "0")
    anchor.set("relativeHeight", str(max(image_id, 1)))
    anchor.set("behindDoc", "1" if behind_doc else "0")
    anchor.set("locked", "1" if locked else "0")
    anchor.set("layoutInCell", "0")
    anchor.set("allowOverlap", "1")

    simple_pos = OxmlElement("wp:simplePos")
    simple_pos.set("x", "0")
    simple_pos.set("y", "0")
    anchor.append(simple_pos)

    pos_h = OxmlElement("wp:positionH")
    pos_h.set("relativeFrom", "page")
    pos_offset_h = OxmlElement("wp:posOffset")
    pos_offset_h.text = str(left_emu)
    pos_h.append(pos_offset_h)
    anchor.append(pos_h)

    pos_v = OxmlElement("wp:positionV")
    pos_v.set("relativeFrom", "page")
    pos_offset_v = OxmlElement("wp:posOffset")
    pos_offset_v.text = str(top_emu)
    pos_v.append(pos_offset_v)
    anchor.append(pos_v)

    extent = OxmlElement("wp:extent")
    extent.set("cx", str(width_emu))
    extent.set("cy", str(height_emu))
    anchor.append(extent)

    effect_extent = OxmlElement("wp:effectExtent")
    effect_extent.set("l", "0")
    effect_extent.set("t", "0")
    effect_extent.set("r", "0")
    effect_extent.set("b", "0")
    anchor.append(effect_extent)

    wrap_none = OxmlElement("wp:wrapNone")
    anchor.append(wrap_none)

    doc_pr = OxmlElement("wp:docPr")
    doc_pr.set("id", str(image_id))
    doc_pr.set("name", f"Drawing {image_id}")
    anchor.append(doc_pr)

    c_nv_graphic_frame_pr = OxmlElement("wp:cNvGraphicFramePr")
    anchor.append(c_nv_graphic_frame_pr)
    anchor.append(graphic)
    inline.getparent().replace(inline, anchor)


def _add_inline_page_image(paragraph, image_bytes: bytes, width_emu: int, height_emu: int) -> None:
    """Insert a full-page inline image (works in Word, Google Docs, LibreOffice)."""
    pf = paragraph.paragraph_format
    pf.space_before = Pt(0)
    pf.space_after = Pt(0)
    pf.line_spacing = 1
    run = paragraph.add_run()
    run.add_picture(io.BytesIO(image_bytes), width=Emu(width_emu), height=Emu(height_emu))


def _append_textbox(run, element: TextElement, box_id: int, *, knockout: bool = False) -> None:
    left_emu = int(element.x * EMU_PER_POINT)
    top_emu = int(element.y * EMU_PER_POINT)
    width_emu = int(max(element.width, 6) * EMU_PER_POINT)
    height_emu = int(max(element.height, 6) * EMU_PER_POINT)

    safe_text = escape(element.text)
    safe_font = escape(element.font_name)
    color_hex = f"{element.color[0]:02X}{element.color[1]:02X}{element.color[2]:02X}"
    font_size_half_pts = int(max(element.font_size, 4) * 2)
    bold_xml = "<w:b/>" if element.bold else ""
    italic_xml = "<w:i/>" if element.italic else ""
    align_val = element.alignment if element.alignment in {"left", "center", "right", "both"} else "left"
    fill_xml = (
        '<a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill>'
        if knockout
        else "<a:noFill/>"
    )

    drawing_xml = f"""
    <w:drawing
      xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
      xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
      xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
      xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
      <wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0"
        relativeHeight="{251658240 + box_id}" behindDoc="0" locked="0"
        layoutInCell="0" allowOverlap="1">
        <wp:simplePos x="0" y="0"/>
        <wp:positionH relativeFrom="page">
          <wp:posOffset>{left_emu}</wp:posOffset>
        </wp:positionH>
        <wp:positionV relativeFrom="page">
          <wp:posOffset>{top_emu}</wp:posOffset>
        </wp:positionV>
        <wp:extent cx="{width_emu}" cy="{height_emu}"/>
        <wp:effectExtent l="0" t="0" r="0" b="0"/>
        <wp:wrapNone/>
        <wp:docPr id="{box_id}" name="TextBox {box_id}"/>
        <wp:cNvGraphicFramePr/>
        <a:graphic>
          <a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
            <wps:wsp>
              <wps:cNvSpPr txBox="1">
                <a:spLocks noChangeAspect="1"/>
              </wps:cNvSpPr>
              <wps:spPr>
                <a:xfrm>
                  <a:off x="0" y="0"/>
                  <a:ext cx="{width_emu}" cy="{height_emu}"/>
                </a:xfrm>
                <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
                {fill_xml}
                <a:ln><a:noFill/></a:ln>
              </wps:spPr>
              <wps:txbx>
                <w:txbxContent>
                  <w:p>
                    <w:pPr><w:jc w:val="{align_val}"/></w:pPr>
                    <w:r>
                      <w:rPr>
                        <w:rFonts w:ascii="{safe_font}" w:hAnsi="{safe_font}"/>
                        <w:sz w:val="{font_size_half_pts}"/>
                        <w:szCs w:val="{font_size_half_pts}"/>
                        {bold_xml}
                        {italic_xml}
                        <w:color w:val="{color_hex}"/>
                      </w:rPr>
                      <w:t xml:space="preserve">{safe_text}</w:t>
                    </w:r>
                  </w:p>
                </w:txbxContent>
              </wps:txbx>
              <wps:bodyPr wrap="none" anchor="t" lIns="0" tIns="0" rIns="0" bIns="0">
                <a:noAutofit/>
              </wps:bodyPr>
            </wps:wsp>
          </a:graphicData>
        </a:graphic>
      </wp:anchor>
    </w:drawing>
    """
    drawing = parse_xml(drawing_xml)
    run._r.append(drawing)  # noqa: SLF001


def _resize_png(png_bytes: bytes, max_width: int = 1600) -> bytes:
    """Downscale large page images so cloud viewers (e.g. Google Docs) open faster."""
    img = Image.open(io.BytesIO(png_bytes))
    if img.width <= max_width:
        out = io.BytesIO()
        img.save(out, format="PNG", optimize=True)
        return out.getvalue()
    ratio = max_width / img.width
    resized = img.resize((max_width, int(img.height * ratio)), Image.Resampling.LANCZOS)
    out = io.BytesIO()
    resized.save(out, format="PNG", optimize=True)
    return out.getvalue()


def build_docx(pages: List[PageContent]) -> bytes:
    """
    Full DTP Word export: locked visual background + positioned editable text boxes.

    Open in Microsoft Word (not Google Docs) to edit text in place.
    """
    if not pages:
        raise ConversionError("No pages to export.")

    document = Document()
    if document.paragraphs:
        p = document.paragraphs[0]._element  # noqa: SLF001
        p.getparent().remove(p)

    for idx, page in enumerate(pages):
        if idx == 0:
            section = document.sections[0]
        else:
            section = document.add_section()
        _set_section_size(section, page.width_pt, page.height_pt)

        width_emu = int(page.width_pt * EMU_PER_POINT)
        height_emu = int(page.height_pt * EMU_PER_POINT)
        text_elements = _finalize_text_elements(page.text_elements)

        bg_paragraph = document.add_paragraph()
        _zero_paragraph_spacing(bg_paragraph)
        _add_background_image(bg_paragraph, page.docx_background, width_emu, height_emu)

        overlay_paragraph = document.add_paragraph()
        _zero_paragraph_spacing(overlay_paragraph)
        for box_id, element in enumerate(text_elements, start=2):
            run = overlay_paragraph.add_run()
            _append_textbox(run, element, box_id, knockout=True)

        if idx < len(pages) - 1:
            document.add_page_break()

    buf = io.BytesIO()
    document.save(buf)
    return buf.getvalue()


def build_docx_plain(pages: List[PageContent]) -> bytes:
    """
    Plain editable Word document — no images, no floating shapes.
    Works in Google Docs, Word, and LibreOffice.
    """
    if not pages:
        raise ConversionError("No pages to export.")

    document = Document()
    section = document.sections[0]
    section.page_width = Inches(8.5)
    section.page_height = Inches(11)
    section.left_margin = Pt(36)
    section.right_margin = Pt(36)
    section.top_margin = Pt(36)
    section.bottom_margin = Pt(36)

    document.add_heading("Translation Extract", level=1)
    document.add_paragraph(
        "All labels from the drawing are listed below as normal editable text. "
        "Type your translation in the Translation column. This file contains no images."
    )

    table = document.add_table(rows=1, cols=3)
    table.style = "Table Grid"
    headers = table.rows[0].cells
    headers[0].text = "#"
    headers[1].text = "Source Text"
    headers[2].text = "Translation"

    row_num = 1
    for page_idx, page in enumerate(pages, start=1):
        for element in _finalize_text_elements(page.text_elements):
            row = table.add_row().cells
            row[0].text = str(row_num)
            row[1].text = element.text
            row[2].text = ""
            row_num += 1

    if row_num == 1:
        raise ConversionError("No text found in the file to export.")

    buf = io.BytesIO()
    document.save(buf)
    return buf.getvalue()


def build_pdf(pages: List[PageContent]) -> bytes:
    if not pages:
        raise ConversionError("No pages to export.")

    out = fitz.open()
    for page_content in pages:
        page = out.new_page(width=page_content.width_pt, height=page_content.height_pt)

        # Locked background image (geometry only)
        page.insert_image(page.rect, stream=page_content.background_png, keep_proportion=False)

        # Editable text on geometry-only background (no doubling because bg has no labels)
        for element in page_content.text_elements:
            if not element.text.strip():
                continue
            rect = fitz.Rect(
                element.x,
                element.y,
                element.x + max(element.width, 4),
                element.y + max(element.height, 4),
            )
            fontname = "helv"
            lower = element.font_name.lower()
            if "times" in lower:
                fontname = "times"
            elif "courier" in lower:
                fontname = "cour"

            color = tuple(c / 255 for c in element.color)
            try:
                page.insert_textbox(
                    rect,
                    element.text,
                    fontname=fontname,
                    fontsize=element.font_size,
                    color=color,
                    align=0,
                )
            except Exception:
                try:
                    page.insert_text(
                        (element.x, element.y + element.font_size),
                        element.text,
                        fontsize=element.font_size,
                        color=color,
                    )
                except Exception as exc:
                    logger.warning("Could not place text overlay: %s", exc)

    result = out.tobytes()
    out.close()
    return result


def process_file(
    filename: str,
    content: bytes,
    output_format: OutputFormat = "docx",
) -> Tuple[bytes, str]:
    file_type = detect_file_type(filename, content)
    pages: List[PageContent]

    if file_type == "pdf":
        pages = extract_pdf_pages(content)
    elif file_type == "dxf":
        with tempfile.TemporaryDirectory() as tmp:
            dxf_path = Path(tmp) / (Path(filename).stem + ".dxf")
            dxf_path.write_bytes(content)
            pages = extract_dxf_pages(dxf_path)
    elif file_type == "dwg":
        with tempfile.TemporaryDirectory() as tmp:
            dwg_path = Path(tmp) / (Path(filename).stem + ".dwg")
            dwg_path.write_bytes(content)
            dxf_path = convert_dwg_to_dxf(dwg_path)
            pages = extract_dxf_pages(dxf_path)
    else:
        raise ConversionError(f"Unsupported file type: {file_type}")

    if output_format == "pdf":
        return build_pdf(pages), f"{Path(filename).stem}_editable.pdf"
    if output_format == "docx":
        return build_docx(pages), f"{Path(filename).stem}_editable.docx"
    raise ConversionError(f"Unsupported output format: {output_format}")
