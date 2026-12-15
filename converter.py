"""Local PDF-to-Word (.docx) conversion engine and CLI (Exact Layout + Editable Text + OCR)."""

from __future__ import annotations

import argparse
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Optional

import pymupdf

from exact_editable import convert_exact_editable
from security import MAX_PAGES_PER_DOC, validate_docx_output_path, validate_pdf_path


@dataclass
class ConversionResult:
    """Result metadata from converting a single PDF file."""

    source_pdf: Path
    output_docx: Path
    total_pages: int
    converted_pages: int
    elapsed_seconds: float
    used_ocr: bool = False


def inspect_pdf(
    pdf_path: Path, start_page: Optional[int] = None, end_page: Optional[int] = None
) -> tuple[int, int]:
    """Inspect a PDF for page count, encryption, and valid page range."""
    with pymupdf.open(pdf_path) as doc:
        if doc.needs_pass:
            raise ValueError("PDF is password-protected. Unlock it first before converting.")

        total_pages = len(doc)
        if total_pages == 0:
            raise ValueError("PDF has 0 pages.")
        if total_pages > MAX_PAGES_PER_DOC:
            raise ValueError(
                f"PDF has {total_pages} pages, exceeding the {MAX_PAGES_PER_DOC}-page safety limit."
            )

        start_idx = (start_page - 1) if start_page is not None else 0
        end_idx = end_page if end_page is not None else total_pages

        if start_idx < 0 or start_idx >= total_pages:
            raise ValueError(f"Start page {start_page} is out of range (1-{total_pages}).")
        if end_idx <= start_idx or end_idx > total_pages:
            raise ValueError(f"End page {end_page} is out of range ({start_idx + 1}-{total_pages}).")

        return total_pages, (end_idx - start_idx)


def convert_pdf_to_docx(
    pdf_path: str | Path,
    docx_path: str | Path | None = None,
    start_page: Optional[int] = None,
    end_page: Optional[int] = None,
    progress_cb: Callable[[int, int], None] | None = None,
) -> ConversionResult:
    """Convert a local PDF file to an editable Word (.docx) keeping exact PDF formatting."""
    src = validate_pdf_path(pdf_path)
    dst = validate_docx_output_path(docx_path if docx_path else src.with_suffix(".docx"))
    dst.parent.mkdir(parents=True, exist_ok=True)

    total_pages, converted_pages = inspect_pdf(src, start_page, end_page)

    start_idx = (start_page - 1) if start_page is not None else 0
    end_idx = end_page if end_page is not None else None

    def _on_progress(done: int, total: int) -> None:
        if progress_cb is not None:
            progress_cb(done, total)
        elif total > 10 and (done % 10 == 0 or done == total):
            print(f"  [{src.name}] Page {done}/{total}...", flush=True)

    started_at = time.perf_counter()
    used_ocr = convert_exact_editable(
        src, dst, start_idx, end_idx, progress_cb=_on_progress
    )
    elapsed = time.perf_counter() - started_at

    return ConversionResult(
        source_pdf=src,
        output_docx=dst,
        total_pages=total_pages,
        converted_pages=converted_pages,
        elapsed_seconds=round(elapsed, 2),
        used_ocr=used_ocr,
    )


def _collect_pdfs(inputs: list[Path], recursive: bool) -> list[Path]:
    pdfs: list[Path] = []
    for item in inputs:
        if item.is_file():
            if item.suffix.lower() == ".pdf":
                pdfs.append(item)
            else:
                print(f"[skip] Not a PDF: {item}", file=sys.stderr)
        elif item.is_dir():
            pattern = "**/*.pdf" if recursive else "*.pdf"
            pdfs.extend(sorted(item.glob(pattern)))
        else:
            print(f"[warn] Path not found: {item}", file=sys.stderr)
    return pdfs


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Convert local PDF file(s) or folders to editable exact-layout Word (.docx)."
    )
    parser.add_argument(
        "inputs",
        nargs="+",
        type=Path,
        help="One or more PDF files or directories containing PDFs.",
    )
    parser.add_argument(
        "-o",
        "--out",
        type=Path,
        default=None,
        help="Output .docx file (single input) or output directory (batch).",
    )
    parser.add_argument("--start", type=int, default=None, help="1-based start page (inclusive).")
    parser.add_argument("--end", type=int, default=None, help="1-based end page (inclusive).")
    parser.add_argument(
        "-r",
        "--recursive",
        action="store_true",
        help="Search subdirectories when an input path is a folder.",
    )
    args = parser.parse_args(argv)

    pdfs = _collect_pdfs(args.inputs, args.recursive)
    if not pdfs:
        print("No PDF files found to convert.", file=sys.stderr)
        return 1

    single_file_out = (
        args.out is not None and len(pdfs) == 1 and args.out.suffix.lower() == ".docx"
    )

    failures = 0
    for pdf in pdfs:
        if single_file_out:
            target = args.out
        elif args.out is not None:
            target = args.out / f"{pdf.stem}.docx"
        else:
            target = pdf.with_suffix(".docx")

        try:
            res = convert_pdf_to_docx(
                pdf, target, start_page=args.start, end_page=args.end
            )
            tag = "exact+OCR" if res.used_ocr else "exact"
            print(
                f"[OK] ({tag}) {res.source_pdf.name} -> {res.output_docx} "
                f"({res.converted_pages}/{res.total_pages} pages in {res.elapsed_seconds}s)"
            )
        except Exception as exc:
            failures += 1
            print(f"[ERR] {pdf.name}: {exc}", file=sys.stderr)

    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
