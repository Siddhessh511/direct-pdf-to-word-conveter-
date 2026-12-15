"""Exact-layout editable PDF-to-DOCX engine with chunked batch OCR and parallel encoding.

Optimized for sub-second small/medium PDFs and fast 150+ page / 100 MB PDFs:
- Strips visible text in-memory without cloning single-page PDFs repeatedly.
- Encodes raster-image pages directly as high-quality JPEG and vector-only pages as fast
  PNG, in parallel across CPU cores (skipping blank white backgrounds).
- Parses one combined DrawingML XML run per page instead of one XML parse per line.
- Splits wide horizontal gaps inside a line into separate positioned textboxes so
  multi-column and table cells stay locked to their exact PDF x-coordinates.
- Handles scanned / pre-OCR'd (alpha=0) pages via batched Windows OCR + OpenCV cleanup.
"""

from __future__ import annotations

import atexit
import io
import json
import math
import os
import re
import shutil
import subprocess
import tempfile
import threading
from concurrent.futures import ThreadPoolExecutor
from pathlib import Path
from typing import Any, Callable
from xml.sax.saxutils import escape

import cv2
import docx
import numpy as np
import pymupdf
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.oxml import parse_xml
from docx.shared import Inches, Pt

from security import MAX_RENDER_PIXELS

EMU_PER_PT = 12700
CHUNK_SIZE = 20
MAX_WORKERS = min(8, os.cpu_count() or 4)
CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
BASE_DIR = Path(__file__).resolve().parent
OCR_SCRIPT = BASE_DIR / "ocr_image.ps1"

_ocr_server_proc: subprocess.Popen[str] | None = None
_ocr_lock = threading.Lock()

_INVALID_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\x7f]")
_SUBSET_PREFIX_RE = re.compile(r"^[A-Z]{6}\+")
_MEASURE_FONT = pymupdf.Font("helv")
_TEXT_EXTRACT_FLAGS = pymupdf.TEXT_PRESERVE_WHITESPACE | pymupdf.TEXT_MEDIABOX_CLIP

_FONT_ALIASES = {
    "helvetica": "Arial",
    "arialmt": "Arial",
    "times": "Times New Roman",
    "timesnewroman": "Times New Roman",
    "timesnewromanps": "Times New Roman",
    "timesnewromanpsmt": "Times New Roman",
    "courier": "Courier New",
    "couriernewpsmt": "Courier New",
    "symbol": "Symbol",
    "zapfdingbats": "Segoe UI Symbol",
}


def _choose_dpi(page_count: int) -> int:
    if page_count <= 20:
        return 180
    if page_count <= 60:
        return 150
    return 135


def _choose_ocr_dpi(page_count: int) -> int:
    return 150 if page_count <= 60 else 125


def _safe_dpi_for_page(width_pt: float, height_pt: float, desired_dpi: int) -> int:
    """Clamp DPI so oversized poster PDFs cannot trigger a memory-bomb raster render."""
    w_in = max(0.1, width_pt / 72.0)
    h_in = max(0.1, height_pt / 72.0)
    pixels = (w_in * desired_dpi) * (h_in * desired_dpi)
    if pixels <= MAX_RENDER_PIXELS:
        return desired_dpi
    scale = math.sqrt(MAX_RENDER_PIXELS / pixels)
    return max(36, int(desired_dpi * scale))


def _clean_xml_text(text: str) -> str:
    return escape(_INVALID_XML_RE.sub("", text), {'"': "&quot;", "'": "&apos;"})


def _normalize_font_name(raw_font: str) -> tuple[str, bool, bool]:
    """Strip PDF subset/style suffixes and infer bold/italic hints."""
    name = _SUBSET_PREFIX_RE.sub("", raw_font or "").strip()
    lower = name.lower()
    is_bold = any(tok in lower for tok in ("bold", "black", "heavy", "semibold", "demi"))
    is_italic = any(tok in lower for tok in ("italic", "oblique", "slant"))

    base = re.split(r"[-,_]", name, maxsplit=1)[0]
    base_clean = re.sub(r"(PSMT|MT|PS)$", "", base, flags=re.IGNORECASE).strip()
    mapped = _FONT_ALIASES.get(base_clean.lower(), base_clean or "Calibri")
    return mapped, is_bold, is_italic


def _encode_background_bgr(bgr: np.ndarray, prefer_jpeg: bool = False) -> bytes | None:
    """Fast-encode background as JPEG (for photos/large docs) or PNG (for flat graphics)."""
    if np.min(bgr) >= 253:
        return None

    if prefer_jpeg:
        ok_jpg, jpg_buf = cv2.imencode(".jpg", bgr, [cv2.IMWRITE_JPEG_QUALITY, 90])
        if ok_jpg:
            return jpg_buf.tobytes()

    ok_png, png_buf = cv2.imencode(".png", bgr, [cv2.IMWRITE_PNG_COMPRESSION, 1])
    if not ok_png:
        raise RuntimeError("Failed to encode background PNG.")
    png_bytes = png_buf.tobytes()

    if len(png_bytes) > 150_000:
        ok_jpg, jpg_buf = cv2.imencode(".jpg", bgr, [cv2.IMWRITE_JPEG_QUALITY, 90])
        if ok_jpg and len(jpg_buf) < len(png_bytes) * 0.75:
            return jpg_buf.tobytes()

    return png_bytes


def _encode_raw_rgb_samples(
    samples: bytes, width: int, height: int, channels: int, prefer_jpeg: bool
) -> bytes | None:
    arr = np.frombuffer(samples, dtype=np.uint8).reshape(height, width, channels)
    if np.min(arr) >= 253:
        return None
    bgr = cv2.cvtColor(arr, cv2.COLOR_RGB2BGR) if channels >= 3 else arr
    return _encode_background_bgr(bgr, prefer_jpeg=prefer_jpeg)


def _make_bg_drawing_xml(r_id: str, doc_pr_id: int, w_emu: int, h_emu: int) -> str:
    return (
        "<w:drawing>"
        f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" '
        f'behindDoc="1" locked="0" layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        '<wp:positionH relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionH>'
        '<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{w_emu}" cy="{h_emu}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        '<wp:wrapNone/>'
        f'<wp:docPr id="{doc_pr_id}" name="PageBg{doc_pr_id}"/>'
        '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture">'
        '<pic:pic><pic:nvPicPr>'
        f'<pic:cNvPr id="{doc_pr_id}" name="PageBg{doc_pr_id}.img"/><pic:cNvPicPr/>'
        '</pic:nvPicPr><pic:blipFill>'
        f'<a:blip r:embed="{r_id}"/><a:stretch><a:fillRect/></a:stretch>'
        '</pic:blipFill><pic:spPr>'
        f'<a:xfrm><a:off x="0" y="0"/><a:ext cx="{w_emu}" cy="{h_emu}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '</pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing>'
    )


def _build_run_xml(
    text: str,
    font_name: str,
    font_pt: float,
    bold: bool,
    italic: bool,
    color_hex: str,
    width_scale_pct: int = 100,
) -> str:
    sz = max(2, int(round(font_pt * 2)))
    safe_font = _clean_xml_text(font_name)
    safe_text = _clean_xml_text(text)
    bold_xml = "<w:b/>" if bold else ""
    italic_xml = "<w:i/>" if italic else ""
    scale_xml = f'<w:w w:val="{width_scale_pct}"/>' if width_scale_pct < 100 else ""
    return (
        "<w:r><w:rPr>"
        f'<w:rFonts w:ascii="{safe_font}" w:hAnsi="{safe_font}" w:cs="{safe_font}"/>'
        f"{bold_xml}{italic_xml}"
        f'<w:color w:val="{color_hex}"/>'
        f"{scale_xml}"
        f'<w:sz w:val="{sz}"/><w:szCs w:val="{sz}"/>'
        "</w:rPr>"
        f'<w:t xml:space="preserve">{safe_text}</w:t></w:r>'
    )


def _make_textbox_drawing_xml(
    doc_pr_id: int,
    x_emu: int,
    y_emu: int,
    w_emu: int,
    h_emu: int,
    runs_xml: str,
    rot_60k: int = 0,
) -> str:
    rot_attr = f' rot="{rot_60k}"' if rot_60k else ""
    return (
        "<w:drawing>"
        f'<wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" '
        f'relativeHeight="{251658240 + doc_pr_id}" behindDoc="0" locked="0" '
        'layoutInCell="1" allowOverlap="1">'
        '<wp:simplePos x="0" y="0"/>'
        f'<wp:positionH relativeFrom="page"><wp:posOffset>{x_emu}</wp:posOffset></wp:positionH>'
        f'<wp:positionV relativeFrom="page"><wp:posOffset>{y_emu}</wp:posOffset></wp:positionV>'
        f'<wp:extent cx="{w_emu}" cy="{h_emu}"/>'
        '<wp:effectExtent l="0" t="0" r="0" b="0"/>'
        '<wp:wrapNone/>'
        f'<wp:docPr id="{doc_pr_id}" name="TextBox{doc_pr_id}"/>'
        '<wp:cNvGraphicFramePr/>'
        '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
        '<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr>'
        f'<a:xfrm{rot_attr}><a:off x="0" y="0"/><a:ext cx="{w_emu}" cy="{h_emu}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln>'
        '</wps:spPr><wps:txbx><w:txbxContent><w:p>'
        '<w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>'
        f"{runs_xml}"
        '</w:p></w:txbxContent></wps:txbx>'
        '<wps:bodyPr rot="0" vert="horz" wrap="none" lIns="0" tIns="0" rIns="0" bIns="0" anchor="t">'
        '<a:noAutofit/></wps:bodyPr></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>'
    )


def _get_ocr_server() -> subprocess.Popen[str]:
    global _ocr_server_proc
    if _ocr_server_proc is not None and _ocr_server_proc.poll() is None:
        return _ocr_server_proc
    if not OCR_SCRIPT.exists():
        raise FileNotFoundError(f"OCR helper script not found: {OCR_SCRIPT}")
    _ocr_server_proc = subprocess.Popen(
        [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(OCR_SCRIPT),
            "-ServerMode",
        ],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        creationflags=CREATE_NO_WINDOW,
    )
    return _ocr_server_proc


def _run_windows_ocr_batch(image_paths: list[Path]) -> dict[str, dict[str, Any]]:
    """Run Windows OCR across a chunk of page BMPs via persistent hidden PowerShell."""
    if not image_paths:
        return {}

    with _ocr_lock:
        proc = _get_ocr_server()
        assert proc.stdin is not None and proc.stdout is not None
        results: dict[str, dict[str, Any]] = {}

        for p in image_paths:
            proc.stdin.write(f"{p}\n")
        proc.stdin.flush()

        for _ in image_paths:
            raw_line = proc.stdout.readline()
            if not raw_line:
                global _ocr_server_proc
                err = proc.stderr.read() if proc.stderr else ""
                _ocr_server_proc = None
                raise RuntimeError(f"OCR server exited unexpectedly: {err.strip()}")
            item = json.loads(raw_line.strip())
            if item.get("error"):
                raise RuntimeError(f"OCR failed: {item['error']}")
            results[item["path"]] = item

        return results


def _run_tesseract_ocr_batch(image_paths: list[Path]) -> dict[str, dict[str, Any]]:
    """Run local Tesseract OCR (TSV bounding boxes) on Linux/POSIX."""
    tesseract_bin = shutil.which("tesseract")
    if not tesseract_bin:
        raise RuntimeError(
            "Scanned PDF page detected, but Tesseract OCR is not installed. "
            "Install it with: sudo apt install tesseract-ocr"
        )

    results: dict[str, dict[str, Any]] = {}
    for img_path in image_paths:
        img = cv2.imread(str(img_path), cv2.IMREAD_COLOR)
        img_h, img_w = (img.shape[0], img.shape[1]) if img is not None else (0, 0)
        proc = subprocess.run(
            [tesseract_bin, str(img_path), "stdout", "--psm", "6", "tsv"],
            capture_output=True,
            text=True,
            timeout=60,
        )
        if proc.returncode != 0:
            raise RuntimeError(f"Tesseract OCR failed: {proc.stderr.strip()}")

        grouped: dict[tuple[str, str, str, str], list[dict[str, Any]]] = {}
        rows = proc.stdout.splitlines()
        for row in rows[1:]:
            cols = row.split("\t")
            if len(cols) < 12:
                continue
            level, page_n, block_n, par_n, line_n = cols[0], cols[1], cols[2], cols[3], cols[4]
            text = cols[11].strip()
            if level != "5" or not text:
                continue
            try:
                x, y, w, h = float(cols[6]), float(cols[7]), float(cols[8]), float(cols[9])
            except ValueError:
                continue
            if w <= 0 or h <= 0:
                continue
            key = (page_n, block_n, par_n, line_n)
            grouped.setdefault(key, []).append(
                {"text": text, "x": x, "y": y, "w": w, "h": h}
            )

        lines_out = []
        for words in grouped.values():
            lines_out.append(
                {
                    "text": " ".join(w["text"] for w in words),
                    "x0": min(w["x"] for w in words),
                    "y0": min(w["y"] for w in words),
                    "x1": max(w["x"] + w["w"] for w in words),
                    "y1": max(w["y"] + w["h"] for w in words),
                    "words": words,
                }
            )
        results[str(img_path)] = {
            "path": str(img_path),
            "width": img_w,
            "height": img_h,
            "lines": lines_out,
        }
    return results


def _run_ocr_batch(image_paths: list[Path]) -> dict[str, dict[str, Any]]:
    if not image_paths:
        return {}
    if os.name == "nt":
        return _run_windows_ocr_batch(image_paths)
    return _run_tesseract_ocr_batch(image_paths)


@atexit.register
def _shutdown_ocr_server() -> None:
    global _ocr_server_proc
    if _ocr_server_proc is not None and _ocr_server_proc.poll() is None:
        try:
            if _ocr_server_proc.stdin:
                _ocr_server_proc.stdin.write("__EXIT__\n")
                _ocr_server_proc.stdin.flush()
            _ocr_server_proc.wait(timeout=2)
        except Exception:
            _ocr_server_proc.kill()
        _ocr_server_proc = None


def _clean_scanned_background_and_sample_colors(
    img_bgr: np.ndarray, ocr_lines: list[dict[str, Any]]
) -> tuple[bytes | None, list[str]]:
    """Replace OCR text pixels with local background color and sample ink color per line."""
    h_px, w_px = img_bgr.shape[:2]
    cleaned = img_bgr.copy()
    line_colors: list[str] = []
    gray = cv2.cvtColor(img_bgr, cv2.COLOR_BGR2GRAY)
    kernel = np.ones((3, 3), np.uint8)

    for line in ocr_lines:
        ink_samples = []
        for w in line.get("words", []):
            x0 = max(0, int(math.floor(w["x"])) - 2)
            y0 = max(0, int(math.floor(w["y"])) - 2)
            x1 = min(w_px, int(math.ceil(w["x"] + w["w"])) + 2)
            y1 = min(h_px, int(math.ceil(w["y"] + w["h"])) + 2)
            if x1 <= x0 or y1 <= y0:
                continue

            roi_gray = gray[y0:y1, x0:x1]
            roi_bgr = img_bgr[y0:y1, x0:x1]
            bg_luma = float(np.median(roi_gray))
            dark_mask = roi_gray < max(30.0, bg_luma - 28.0)

            if np.any(dark_mask):
                ink_samples.append(roi_bgr[dark_mask])
                fg_dilated = cv2.dilate(dark_mask.astype(np.uint8), kernel, iterations=1).astype(bool)
                bg_pixels = roi_bgr[~fg_dilated]
                fill_bgr = (
                    np.mean(bg_pixels, axis=0).astype(np.uint8)
                    if len(bg_pixels) > 0
                    else np.mean(roi_bgr, axis=(0, 1)).astype(np.uint8)
                )
                cleaned[y0:y1, x0:x1][fg_dilated] = fill_bgr
            else:
                cleaned[y0:y1, x0:x1] = np.mean(roi_bgr, axis=(0, 1)).astype(np.uint8)

        if ink_samples:
            all_ink = np.vstack(ink_samples)
            b_m, g_m, r_m = np.mean(all_ink, axis=0).astype(int)
            line_colors.append(f"{int(r_m):02X}{int(g_m):02X}{int(b_m):02X}")
        else:
            line_colors.append("000000")

    return _encode_background_bgr(cleaned, prefer_jpeg=True), line_colors


def _compute_width_scale(text: str, font_pt: float, target_w_pt: float) -> int:
    if target_w_pt <= 4.0 or not text.strip():
        return 100
    est_w = _MEASURE_FONT.text_length(text, fontsize=max(1.0, font_pt))
    if est_w <= target_w_pt * 1.04:
        return 100
    ratio = int(round((target_w_pt / est_w) * 100))
    return max(70, min(98, ratio))


def _split_line_segments(
    visible_spans: list[dict[str, Any]], line_dir: tuple[float, float]
) -> list[list[dict[str, Any]]]:
    """Split a PDF line into separate segments when there is a large horizontal gap."""
    if len(visible_spans) <= 1:
        return [visible_spans]
    dx, dy = line_dir
    if abs(dx - 1.0) > 0.1 or abs(dy) > 0.1:
        return [visible_spans]

    segments: list[list[dict[str, Any]]] = [[visible_spans[0]]]
    for sp in visible_spans[1:]:
        prev = segments[-1][-1]
        prev_x1 = float(prev["bbox"][2])
        curr_x0 = float(sp["bbox"][0])
        gap_threshold = max(14.0, float(sp.get("size", 10.0)) * 2.5)
        if (curr_x0 - prev_x1) > gap_threshold:
            segments.append([sp])
        else:
            segments[-1].append(sp)
    return segments


def _extract_digital_page_raw(
    page: pymupdf.Page, dpi: int
) -> tuple[tuple[bytes, int, int, int, bool] | None, list[dict[str, Any]], bool]:
    """Extract visible text lines and raw background pixmap samples in-memory."""
    ox, oy = float(page.rect.x0), float(page.rect.y0)
    text_dict = page.get_text("dict", flags=_TEXT_EXTRACT_FLAGS)

    lines_out: list[dict[str, Any]] = []
    redact_rects: list[pymupdf.Rect] = []
    has_visible_text = False

    for block in text_dict.get("blocks", []):
        if block.get("type") != 0:
            continue
        for line in block.get("lines", []):
            visible_spans = [
                s
                for s in line.get("spans", [])
                if s.get("alpha", 255) > 0 and s.get("text", "")
            ]
            if not any(s.get("text", "").strip() for s in visible_spans):
                continue

            has_visible_text = True
            line_dir = line.get("dir", (1.0, 0.0))
            dx, dy = line_dir
            angle_deg = math.degrees(math.atan2(dy, dx))
            rot_60k = int(round(angle_deg * 60000)) if abs(angle_deg) >= 1.0 else 0

            for seg in _split_line_segments(visible_spans, line_dir):
                non_empty = [s for s in seg if s.get("text", "").strip()]
                if not non_empty:
                    continue

                sx0 = min(float(s["bbox"][0]) for s in non_empty)
                sy0 = min(float(s["bbox"][1]) for s in non_empty)
                sx1 = max(float(s["bbox"][2]) for s in non_empty)
                sy1 = max(float(s["bbox"][3]) for s in non_empty)
                redact_rects.append(pymupdf.Rect(sx0, sy0, sx1, sy1))

                seg_text = "".join(sp.get("text", "") for sp in seg)
                avg_font_pt = sum(float(sp.get("size", 10.0)) for sp in seg) / len(seg)
                scale_pct = _compute_width_scale(seg_text, avg_font_pt, max(1.0, sx1 - sx0))

                run_specs = []
                max_font_pt = 8.0
                for sp in seg:
                    txt = sp.get("text", "")
                    if not txt:
                        continue
                    font_pt = float(sp.get("size", 10.0))
                    max_font_pt = max(max_font_pt, font_pt)
                    font_name, name_bold, name_italic = _normalize_font_name(sp.get("font", ""))
                    flags = int(sp.get("flags", 0))
                    bold = name_bold or bool(flags & 16)
                    italic = name_italic or bool(flags & 2)
                    color_int = int(sp.get("color", 0)) & 0xFFFFFF
                    run_specs.append(
                        {
                            "text": txt,
                            "font": font_name,
                            "size": font_pt,
                            "bold": bold,
                            "italic": italic,
                            "color": f"{color_int:06X}",
                            "scale": scale_pct,
                        }
                    )

                if run_specs:
                    lines_out.append(
                        {
                            "x0": sx0 - ox,
                            "y0": sy0 - oy,
                            "w": max(16.0, (sx1 - sx0) + max(24.0, max_font_pt * 1.6)),
                            "h": max(10.0, (sy1 - sy0) + max(6.0, max_font_pt * 0.45)),
                            "rot_60k": rot_60k,
                            "runs": run_specs,
                        }
                    )

    if not has_visible_text:
        return None, [], False

    has_images = bool(page.get_images(full=False))
    has_drawings = bool(page.get_drawings())
    if not has_images and not has_drawings:
        return None, lines_out, True

    for rect in redact_rects:
        page.add_redact_annot(rect, fill=False)
    if redact_rects:
        page.apply_redactions(
            images=pymupdf.PDF_REDACT_IMAGE_NONE,
            graphics=pymupdf.PDF_REDACT_LINE_ART_NONE,
        )
    pix = page.get_pixmap(dpi=dpi, alpha=False)
    return (pix.samples, pix.width, pix.height, pix.n, has_images), lines_out, True


def _build_scanned_page_lines(
    ocr_data: dict[str, Any],
    img_bgr: np.ndarray,
    width_pt: float,
    height_pt: float,
) -> tuple[bytes | None, list[dict[str, Any]]]:
    ocr_lines = ocr_data.get("lines", [])
    if not ocr_lines:
        return _encode_background_bgr(img_bgr, prefer_jpeg=True), []

    img_w = float(ocr_data.get("width") or img_bgr.shape[1])
    img_h = float(ocr_data.get("height") or img_bgr.shape[0])
    sx = width_pt / img_w
    sy = height_pt / img_h

    clean_bg_bytes, line_colors = _clean_scanned_background_and_sample_colors(img_bgr, ocr_lines)

    lines_out: list[dict[str, Any]] = []
    for line, color_hex in zip(ocr_lines, line_colors):
        text = (line.get("text") or "").strip()
        if not text:
            continue
        x0_pt = float(line["x0"]) * sx
        y0_pt = float(line["y0"]) * sy
        x1_pt = float(line["x1"]) * sx
        y1_pt = float(line["y1"]) * sy
        h_pt = max(6.0, y1_pt - y0_pt)
        font_pt = max(7.0, round(h_pt * 0.78, 1))
        scale_pct = _compute_width_scale(text, font_pt, max(1.0, x1_pt - x0_pt))
        lines_out.append(
            {
                "x0": x0_pt,
                "y0": y0_pt,
                "w": max(16.0, (x1_pt - x0_pt) + max(24.0, font_pt * 1.6)),
                "h": max(10.0, h_pt + max(6.0, font_pt * 0.45)),
                "rot_60k": 0,
                "runs": [
                    {
                        "text": text,
                        "font": "Calibri",
                        "size": font_pt,
                        "bold": False,
                        "italic": False,
                        "color": color_hex,
                        "scale": scale_pct,
                    }
                ],
            }
        )

    return clean_bg_bytes, lines_out


def _append_page_to_docx(
    word_doc: docx.Document,
    pos: int,
    width_pt: float,
    height_pt: float,
    bg_bytes: bytes | None,
    line_specs: list[dict[str, Any]],
    doc_pr_id: int,
) -> int:
    section = word_doc.sections[0] if pos == 0 else word_doc.add_section(WD_SECTION.NEW_PAGE)
    section.orientation = WD_ORIENT.LANDSCAPE if width_pt > height_pt else WD_ORIENT.PORTRAIT
    section.page_width = Pt(width_pt)
    section.page_height = Pt(height_pt)
    section.top_margin = Inches(0)
    section.bottom_margin = Inches(0)
    section.left_margin = Inches(0)
    section.right_margin = Inches(0)
    section.header_distance = Inches(0)
    section.footer_distance = Inches(0)

    para = word_doc.add_paragraph()
    para.paragraph_format.space_before = Pt(0)
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    drawing_parts: list[str] = []
    if bg_bytes:
        image_part = word_doc.part.package.get_or_add_image_part(io.BytesIO(bg_bytes))
        r_id = word_doc.part.relate_to(
            image_part,
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image",
        )
        w_emu = max(1, int(round(width_pt * EMU_PER_PT)))
        h_emu = max(1, int(round(height_pt * EMU_PER_PT)))
        drawing_parts.append(_make_bg_drawing_xml(r_id, doc_pr_id, w_emu, h_emu))
        doc_pr_id += 1

    for line in line_specs:
        x_emu = max(0, int(round(line["x0"] * EMU_PER_PT)))
        y_emu = max(0, int(round(line["y0"] * EMU_PER_PT)))
        box_w_emu = max(1, int(round(line["w"] * EMU_PER_PT)))
        box_h_emu = max(1, int(round(line["h"] * EMU_PER_PT)))
        runs_xml = "".join(
            _build_run_xml(
                r["text"],
                r["font"],
                r["size"],
                r["bold"],
                r["italic"],
                r["color"],
                width_scale_pct=r.get("scale", 100),
            )
            for r in line["runs"]
        )
        drawing_parts.append(
            _make_textbox_drawing_xml(
                doc_pr_id,
                x_emu,
                y_emu,
                box_w_emu,
                box_h_emu,
                runs_xml,
                rot_60k=line.get("rot_60k", 0),
            )
        )
        doc_pr_id += 1

    if drawing_parts:
        run_xml = (
            '<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" '
            'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" '
            'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
            'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
            'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">'
            + "".join(drawing_parts)
            + "</w:r>"
        )
        para._p.append(parse_xml(run_xml))

    return doc_pr_id


def convert_exact_editable(
    src: Path,
    dst: Path,
    start_idx: int = 0,
    end_idx: int | None = None,
    progress_cb: Callable[[int, int], None] | None = None,
) -> bool:
    """Convert a PDF into an exact-layout, editable .docx with parallel encoding & chunked OCR."""
    word_doc = docx.Document()
    doc_pr_id = 1
    used_ocr = False

    with (
        pymupdf.open(src) as pdf_doc,
        ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool,
    ):
        stop = end_idx if end_idx is not None else len(pdf_doc)
        total_to_convert = max(0, stop - start_idx)
        dpi = _choose_dpi(total_to_convert)
        ocr_dpi = _choose_ocr_dpi(total_to_convert)

        page_indices = list(range(start_idx, stop))
        for chunk_start in range(0, len(page_indices), CHUNK_SIZE):
            chunk_indices = page_indices[chunk_start : chunk_start + CHUNK_SIZE]
            chunk_entries: list[dict[str, Any]] = []
            encode_futures: list[tuple[int, Any]] = []
            ocr_paths: list[Path] = []
            ocr_slots: list[int] = []

            with tempfile.TemporaryDirectory() as ocr_tmp:
                ocr_dir = Path(ocr_tmp)
                for offset, page_idx in enumerate(chunk_indices):
                    pos = chunk_start + offset
                    page = pdf_doc[page_idx]
                    width_pt = float(page.rect.width)
                    height_pt = float(page.rect.height)
                    safe_dpi = _safe_dpi_for_page(width_pt, height_pt, dpi)
                    safe_ocr_dpi = _safe_dpi_for_page(width_pt, height_pt, ocr_dpi)

                    raw_pix, line_specs, has_visible = _extract_digital_page_raw(page, dpi=safe_dpi)
                    if has_visible:
                        slot = len(chunk_entries)
                        chunk_entries.append(
                            {
                                "pos": pos,
                                "width_pt": width_pt,
                                "height_pt": height_pt,
                                "bg_bytes": None,
                                "lines": line_specs,
                                "ocr_img": None,
                            }
                        )
                        if raw_pix is not None:
                            samples, pw, ph, pn, prefer_jpeg = raw_pix
                            fut = pool.submit(
                                _encode_raw_rgb_samples, samples, pw, ph, pn, prefer_jpeg
                            )
                            encode_futures.append((slot, fut))
                    else:
                        img_path = ocr_dir / f"scan_{pos:05d}.bmp"
                        pix = page.get_pixmap(dpi=safe_ocr_dpi, alpha=False)
                        arr = np.frombuffer(pix.samples, dtype=np.uint8).reshape(
                            pix.height, pix.width, pix.n
                        )
                        img_bgr = (
                            cv2.cvtColor(arr, cv2.COLOR_RGB2BGR)
                            if pix.n >= 3
                            else cv2.cvtColor(arr, cv2.COLOR_GRAY2BGR)
                        )
                        cv2.imwrite(str(img_path), img_bgr)
                        ocr_paths.append(img_path)
                        ocr_slots.append(len(chunk_entries))
                        chunk_entries.append(
                            {
                                "pos": pos,
                                "width_pt": width_pt,
                                "height_pt": height_pt,
                                "bg_bytes": None,
                                "lines": [],
                                "ocr_img": img_path,
                                "ocr_bgr": img_bgr,
                            }
                        )

                for slot, fut in encode_futures:
                    chunk_entries[slot]["bg_bytes"] = fut.result()

                if ocr_paths:
                    used_ocr = True
                    ocr_results = _run_ocr_batch(ocr_paths)
                    scan_futures = []
                    for slot in ocr_slots:
                        entry = chunk_entries[slot]
                        img_path = entry["ocr_img"]
                        ocr_data = ocr_results.get(str(img_path), {"lines": []})
                        fut = pool.submit(
                            _build_scanned_page_lines,
                            ocr_data,
                            entry["ocr_bgr"],
                            entry["width_pt"],
                            entry["height_pt"],
                        )
                        scan_futures.append((slot, fut))
                    for slot, fut in scan_futures:
                        bg_bytes, line_specs = fut.result()
                        chunk_entries[slot]["bg_bytes"] = bg_bytes
                        chunk_entries[slot]["lines"] = line_specs
                        chunk_entries[slot]["ocr_bgr"] = None

            for entry in chunk_entries:
                doc_pr_id = _append_page_to_docx(
                    word_doc,
                    entry["pos"],
                    entry["width_pt"],
                    entry["height_pt"],
                    entry["bg_bytes"],
                    entry["lines"],
                    doc_pr_id,
                )
                entry["bg_bytes"] = None
                if progress_cb:
                    progress_cb(entry["pos"] + 1, total_to_convert)

    word_doc.save(str(dst))
    return used_ocr
