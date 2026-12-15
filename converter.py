"""Local PDF-to-Word (.docx) whole-document converter and CLI.

Produces a genuine, fully editable Word document (flowing paragraphs, headings,
tables, and embedded images):
- Windows (with Microsoft Word installed): uses persistent Word COM automation
  (word_convert.ps1 -ServerMode) for the highest layout fidelity + built-in OCR.
- Linux / systems without Word: uses LibreOffice (if installed) or pdf2docx.
"""

from __future__ import annotations

import argparse
import atexit
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Callable, Optional

import pymupdf

from security import MAX_PAGES_PER_DOC, validate_docx_output_path, validate_pdf_path
from style_sync import sync_docx_styles_from_pdf

BASE_DIR = Path(__file__).resolve().parent
WORD_SCRIPT = BASE_DIR / "word_convert.ps1"
CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)

_word_server_proc: subprocess.Popen[str] | None = None
_word_lock = threading.Lock()


@dataclass
class ConversionResult:
    """Result metadata from converting a single PDF file."""

    source_pdf: Path
    output_docx: Path
    engine: str
    total_pages: int
    converted_pages: int
    elapsed_seconds: float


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


def _has_microsoft_word() -> bool:
    if os.name != "nt" or not WORD_SCRIPT.exists():
        return False
    common_paths = (
        Path(r"C:\Program Files\Microsoft Office\root\Office16\WINWORD.EXE"),
        Path(r"C:\Program Files (x86)\Microsoft Office\root\Office16\WINWORD.EXE"),
        Path(r"C:\Program Files\Microsoft Office\Office16\WINWORD.EXE"),
        Path(r"C:\Program Files\Microsoft Office\root\Office15\WINWORD.EXE"),
    )
    if any(p.exists() for p in common_paths):
        return True
    return shutil.which("WINWORD.EXE") is not None


def _get_word_server() -> subprocess.Popen[str]:
    global _word_server_proc
    if _word_server_proc is not None and _word_server_proc.poll() is None:
        return _word_server_proc
    _word_server_proc = subprocess.Popen(
        [
            "powershell",
            "-NoProfile",
            "-ExecutionPolicy",
            "Bypass",
            "-File",
            str(WORD_SCRIPT),
            "-ServerMode",
        ],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
        text=True,
        encoding="utf-8",
        creationflags=CREATE_NO_WINDOW,
    )
    return _word_server_proc


@atexit.register
def _shutdown_word_server() -> None:
    global _word_server_proc
    if _word_server_proc is not None and _word_server_proc.poll() is None:
        try:
            if _word_server_proc.stdin:
                _word_server_proc.stdin.write("__EXIT__\n")
                _word_server_proc.stdin.flush()
            _word_server_proc.wait(timeout=3)
        except Exception:
            _word_server_proc.kill()
        _word_server_proc = None


def _run_word_server_once(pdf_input: Path, dst: Path) -> None:
    global _word_server_proc
    if "|" in str(pdf_input) or "|" in str(dst):
        raise ValueError("File path cannot contain the '|' character.")

    with _word_lock:
        for attempt in range(2):
            proc = _get_word_server()
            assert proc.stdin is not None and proc.stdout is not None
            try:
                proc.stdin.write(f"{pdf_input}|{dst}\n")
                proc.stdin.flush()
                raw_line = proc.stdout.readline()
                if not raw_line:
                    raise RuntimeError("Word converter process exited unexpectedly.")
                resp = json.loads(raw_line.strip())
                if not resp.get("ok") or not dst.exists():
                    raise RuntimeError(resp.get("error") or "Microsoft Word conversion failed.")
                return
            except Exception:
                if proc.poll() is None:
                    try:
                        proc.kill()
                    except Exception:
                        pass
                _word_server_proc = None
                if attempt == 1:
                    raise


def _convert_with_word(src: Path, dst: Path, start_idx: int, end_idx: Optional[int]) -> None:
    if start_idx == 0 and end_idx is None:
        _run_word_server_once(src, dst)
        return

    with tempfile.TemporaryDirectory() as tmp:
        subset_pdf = Path(tmp) / "subset.pdf"
        with pymupdf.open(src) as doc:
            last_idx = (end_idx - 1) if end_idx is not None else (len(doc) - 1)
            subset = pymupdf.open()
            subset.insert_pdf(doc, from_page=start_idx, to_page=last_idx)
            subset.save(subset_pdf)
            subset.close()
        _run_word_server_once(subset_pdf, dst)


def _convert_with_pdf2docx(src: Path, dst: Path, start_idx: int, end_idx: Optional[int]) -> None:
    from pdf2docx import Converter

    cv = Converter(str(src))
    try:
        cv.convert(str(dst), start=start_idx, end=end_idx)
    finally:
        cv.close()


def convert_pdf_to_docx(
    pdf_path: str | Path,
    docx_path: str | Path | None = None,
    start_page: Optional[int] = None,
    end_page: Optional[int] = None,
    progress_cb: Callable[[int, int], None] | None = None,
) -> ConversionResult:
    """Convert a local PDF file to a fully editable whole-document Word (.docx)."""
    src = validate_pdf_path(pdf_path)
    dst = validate_docx_output_path(docx_path if docx_path else src.with_suffix(".docx"))
    dst.parent.mkdir(parents=True, exist_ok=True)

    total_pages, converted_pages = inspect_pdf(src, start_page, end_page)

    start_idx = (start_page - 1) if start_page is not None else 0
    end_idx = end_page if end_page is not None else None

    if progress_cb is not None:
        progress_cb(0, converted_pages)

    started_at = time.perf_counter()
    if _has_microsoft_word():
        engine_used = "word"
        _convert_with_word(src, dst, start_idx, end_idx)
    else:
        engine_used = "pdf2docx"
        _convert_with_pdf2docx(src, dst, start_idx, end_idx)

    sync_docx_styles_from_pdf(src, dst, start_idx, end_idx)

    if progress_cb is not None:
        progress_cb(converted_pages, converted_pages)

    elapsed = time.perf_counter() - started_at
    return ConversionResult(
        source_pdf=src,
        output_docx=dst,
        engine=engine_used,
        total_pages=total_pages,
        converted_pages=converted_pages,
        elapsed_seconds=round(elapsed, 2),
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
        description="Convert local PDF file(s) or folders to editable Word (.docx)."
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
            print(
                f"[OK] ({res.engine}) {res.source_pdf.name} -> {res.output_docx} "
                f"({res.converted_pages}/{res.total_pages} pages in {res.elapsed_seconds}s)"
            )
        except Exception as exc:
            failures += 1
            print(f"[ERR] {pdf.name}: {exc}", file=sys.stderr)

    return 1 if failures else 0


if __name__ == "__main__":
    raise SystemExit(main())
