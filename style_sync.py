"""Post-process converted .docx files against source PDF ground-truth styling.

Restores bold, italic, font size, RGB color, page dimensions, and clean font names
when Word COM or pdf2docx drops or alters formatting (e.g. due to PDF subset fonts),
without disturbing whole-document structure, tables, or flowing paragraphs.
"""

from __future__ import annotations

import copy
import re
from dataclasses import dataclass
from pathlib import Path
from typing import Iterator

import docx
import pymupdf
from docx.enum.section import WD_ORIENT
from docx.oxml.ns import qn
from docx.shared import Pt, RGBColor
from docx.table import Table
from docx.text.paragraph import Paragraph
from docx.text.run import Run

_SUBSET_PREFIX_RE = re.compile(r"^[A-Z]{6}\+")
_WHITESPACE_RE = re.compile(r"\s+")

_FONT_ALIASES = {
    "helvetica": "Arial",
    "arialmt": "Arial",
    "times": "Times New Roman",
    "timesnewroman": "Times New Roman",
    "timesnewromanps": "Times New Roman",
    "timesnewromanpsmt": "Times New Roman",
    "courier": "Courier New",
    "couriernewpsmt": "Courier New",
}


@dataclass
class PdfSpanStyle:
    text: str
    norm: str
    bold: bool
    italic: bool
    color_int: int
    size_pt: float
    font_name: str


def _norm(s: str) -> str:
    return _WHITESPACE_RE.sub(" ", s).strip()


def _normalize_font(raw_font: str) -> tuple[str, bool, bool]:
    name = _SUBSET_PREFIX_RE.sub("", raw_font or "").strip()
    lower = name.lower()
    is_bold = any(
        tok in lower
        for tok in ("bold", "semibold", "demibold", "demi", "heavy", "black", "extrabold", "ultrabold")
    )
    is_italic = any(tok in lower for tok in ("italic", "oblique", "slant"))
    base = re.split(r"[-,_]", name, maxsplit=1)[0]
    base_clean = re.sub(r"(PSMT|MT|PS)$", "", base, flags=re.IGNORECASE).strip()
    mapped = _FONT_ALIASES.get(base_clean.lower(), base_clean or "Calibri")
    return mapped, is_bold, is_italic


def _extract_pdf_spans(
    pdf_path: Path, start_idx: int = 0, end_idx: int | None = None
) -> tuple[list[PdfSpanStyle], list[tuple[float, float]]]:
    spans_out: list[PdfSpanStyle] = []
    page_sizes: list[tuple[float, float]] = []

    with pymupdf.open(pdf_path) as doc:
        stop = end_idx if end_idx is not None else len(doc)
        for p_idx in range(start_idx, stop):
            page = doc[p_idx]
            page_sizes.append((float(page.rect.width), float(page.rect.height)))
            tdict = page.get_text("dict")
            for block in tdict.get("blocks", []):
                if block.get("type") != 0:
                    continue
                for line in block.get("lines", []):
                    for sp in line.get("spans", []):
                        raw_txt = sp.get("text", "")
                        norm_txt = _norm(raw_txt)
                        if not norm_txt:
                            continue
                        flags = int(sp.get("flags", 0))
                        font_name, name_bold, name_italic = _normalize_font(sp.get("font", ""))
                        is_bold = name_bold or bool(flags & 16)
                        is_italic = name_italic or bool(flags & 2)
                        color_int = int(sp.get("color", 0)) & 0xFFFFFF
                        size_pt = round(float(sp.get("size", 11.0)) * 2) / 2
                        style_sig = (is_bold, is_italic, color_int, size_pt, font_name)

                        if spans_out and (
                            spans_out[-1].bold,
                            spans_out[-1].italic,
                            spans_out[-1].color_int,
                            spans_out[-1].size_pt,
                            spans_out[-1].font_name,
                        ) == style_sig:
                            merged_raw = spans_out[-1].text + " " + raw_txt
                            spans_out[-1] = PdfSpanStyle(
                                text=merged_raw,
                                norm=_norm(merged_raw),
                                bold=is_bold,
                                italic=is_italic,
                                color_int=color_int,
                                size_pt=size_pt,
                                font_name=font_name,
                            )
                        else:
                            spans_out.append(
                                PdfSpanStyle(
                                    text=raw_txt,
                                    norm=norm_txt,
                                    bold=is_bold,
                                    italic=is_italic,
                                    color_int=color_int,
                                    size_pt=size_pt,
                                    font_name=font_name,
                                )
                            )

    return spans_out, page_sizes


def _iter_doc_paragraphs(doc: docx.Document) -> Iterator[Paragraph]:
    """Yield body and table paragraphs in document order."""
    for child in doc.element.body.iterchildren():
        if child.tag == qn("w:p"):
            yield Paragraph(child, doc)
        elif child.tag == qn("w:tbl"):
            tbl = Table(child, doc)
            for row in tbl.rows:
                for cell in row.cells:
                    for cp in cell.paragraphs:
                        yield cp


def _effective_size_pt(run: Run, para: Paragraph) -> float | None:
    if run.font.size is not None:
        return run.font.size.pt
    if para.style and para.style.font and para.style.font.size is not None:
        return para.style.font.size.pt
    return None


def _apply_span_style_to_run(run: Run, para: Paragraph, sp: PdfSpanStyle) -> None:
    # Always enforce bold/italic from PDF ground truth when matching a run.
    if run.bold is not sp.bold:
        run.bold = sp.bold
    if run.italic is not sp.italic:
        run.italic = sp.italic

    if sp.color_int != 0:
        target_rgb = RGBColor(
            (sp.color_int >> 16) & 0xFF,
            (sp.color_int >> 8) & 0xFF,
            sp.color_int & 0xFF,
        )
        curr_rgb = run.font.color.rgb if run.font.color else None
        if curr_rgb != target_rgb:
            run.font.color.rgb = target_rgb

    eff_size = _effective_size_pt(run, para)
    if eff_size is None or abs(eff_size - sp.size_pt) >= 1.0:
        run.font.size = Pt(sp.size_pt)

    if run.font.name and _SUBSET_PREFIX_RE.match(run.font.name):
        run.font.name = sp.font_name


def _split_and_style_merged_run(
    run: Run, para: Paragraph, pdf_spans: list[PdfSpanStyle], cursor: int
) -> int:
    """If a single Word run merged multiple differently styled PDF spans, split it cleanly."""
    run_text = run.text
    run_norm = _norm(run_text)
    if not run_norm or cursor >= len(pdf_spans):
        return cursor

    # Check if run_norm equals a concatenation of consecutive spans starting at cursor.
    r_elem = run._r
    can_split = (
        r_elem.find(qn("w:tab")) is None
        and r_elem.find(qn("w:br")) is None
        and r_elem.find(qn("w:drawing")) is None
        and r_elem.find(qn("w:pict")) is None
        and len(r_elem.findall(qn("w:t"))) == 1
    )
    for probe in range(cursor, min(len(pdf_spans), cursor + 15)):
        acc = ""
        matched: list[PdfSpanStyle] = []
        for j in range(probe, min(len(pdf_spans), probe + 40)):
            candidate = pdf_spans[j]
            acc = f"{acc} {candidate.norm}".strip() if acc else candidate.norm
            matched.append(candidate)
            if acc == run_norm:
                if len(matched) == 1:
                    _apply_span_style_to_run(run, para, matched[0])
                    return j + 1
                if not can_split:
                    return j + 1

                # Split run at exact character boundaries in run_text
                segments: list[tuple[str, PdfSpanStyle]] = []
                pos = 0
                for idx, sp in enumerate(matched):
                    if idx == len(matched) - 1:
                        seg_str = run_text[pos:]
                    else:
                        # Find end of sp.norm in run_text[pos:] allowing flexible spaces
                        pattern = r"\s*".join(re.escape(tok) for tok in sp.norm.split())
                        m = re.search(pattern, run_text[pos:])
                        if not m:
                            segments = []
                            break
                        end_rel = pos + m.end()
                        # Include trailing single space if present before next span
                        while end_rel < len(run_text) and run_text[end_rel] == " ":
                            end_rel += 1
                        seg_str = run_text[pos:end_rel]
                        pos = end_rel
                    if seg_str:
                        segments.append((seg_str, sp))

                if len(segments) >= 2:
                    r_elem = run._r
                    parent = r_elem.getparent()
                    insert_idx = list(parent).index(r_elem)
                    base_xml = copy.deepcopy(r_elem)
                    parent.remove(r_elem)
                    for offset, (seg_str, sp) in enumerate(segments):
                        new_r_xml = copy.deepcopy(base_xml)
                        t_elems = new_r_xml.findall(qn("w:t"))
                        for t_el in t_elems[1:]:
                            new_r_xml.remove(t_el)
                        t_el = t_elems[0] if t_elems else None
                        if t_el is not None:
                            t_el.text = seg_str
                            t_el.set(qn("xml:space"), "preserve")
                        parent.insert(insert_idx + offset, new_r_xml)
                        new_run = Run(new_r_xml, para)
                        _apply_span_style_to_run(new_run, para, sp)
                    return j + 1
                break
            if len(acc) > len(run_norm) + 4:
                break

    # Fallback: substring or single-span token match within lookahead window
    for probe in range(cursor, min(len(pdf_spans), cursor + 30)):
        sp = pdf_spans[probe]
        if run_norm == sp.norm or (len(run_norm) >= 3 and run_norm in sp.norm):
            _apply_span_style_to_run(run, para, sp)
            return probe + (1 if run_norm == sp.norm or sp.norm.endswith(run_norm) else 0)

    return cursor


def sync_docx_styles_from_pdf(
    pdf_path: Path,
    docx_path: Path,
    start_idx: int = 0,
    end_idx: int | None = None,
) -> None:
    """Restore ground-truth bold, italic, color, size, and page dimensions in docx_path."""
    pdf_spans, page_sizes = _extract_pdf_spans(pdf_path, start_idx, end_idx)
    if not pdf_spans:
        return

    doc = docx.Document(str(docx_path))

    # Clean subset prefixes from document styles
    for style in doc.styles:
        if hasattr(style, "font") and style.font and style.font.name:
            if _SUBSET_PREFIX_RE.match(style.font.name):
                clean_name, _, _ = _normalize_font(style.font.name)
                style.font.name = clean_name

    # Keep page dimensions aligned with PDF when sections match pages or all pages share size
    if page_sizes:
        uniform_pdf = all(
            abs(w - page_sizes[0][0]) <= 2.0 and abs(h - page_sizes[0][1]) <= 2.0
            for w, h in page_sizes
        )
        if len(doc.sections) == len(page_sizes) or (len(doc.sections) == 1 and uniform_pdf):
            for i, sec in enumerate(doc.sections):
                w_pt, h_pt = page_sizes[min(i, len(page_sizes) - 1)]
                if abs(sec.page_width.pt - w_pt) > 2.0 or abs(sec.page_height.pt - h_pt) > 2.0:
                    sec.orientation = WD_ORIENT.LANDSCAPE if w_pt > h_pt else WD_ORIENT.PORTRAIT
                    sec.page_width = Pt(w_pt)
                    sec.page_height = Pt(h_pt)

    cursor = 0
    for para in _iter_doc_paragraphs(doc):
        # Snapshot list since splitting mutates para._p children
        for run in list(para.runs):
            cursor = _split_and_style_merged_run(run, para, pdf_spans, cursor)

    doc.save(str(docx_path))
