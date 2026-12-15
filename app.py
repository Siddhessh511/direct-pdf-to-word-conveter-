"""Hardened local FastAPI web application for exact-layout PDF-to-Word conversion."""

from __future__ import annotations

import argparse
import asyncio
import re
import shutil
import threading
import time
import uuid
import webbrowser
import zipfile
from pathlib import Path
from typing import Optional
from urllib.parse import quote

import uvicorn
from fastapi import FastAPI, File, Form, HTTPException, Request, UploadFile
from fastapi.responses import FileResponse, HTMLResponse

from converter import convert_pdf_to_docx
from security import (
    MAX_BATCH_FILES,
    MAX_PDF_BYTES,
    has_pdf_magic,
    sanitize_pdf_filename,
)

BASE_DIR = Path(__file__).resolve().parent
STATIC_DIR = BASE_DIR / "static"
JOBS_DIR = BASE_DIR / "jobs"

DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
MAX_JOB_AGE_SECONDS = 24 * 60 * 60

app = FastAPI(
    title="Local PDF to Word Converter",
    version="2.0.0",
    docs_url=None,
    redoc_url=None,
    openapi_url=None,
)


@app.middleware("http")
async def _security_headers_middleware(request: Request, call_next):
    response = await call_next(request)
    response.headers["X-Content-Type-Options"] = "nosniff"
    response.headers["X-Frame-Options"] = "DENY"
    response.headers["Referrer-Policy"] = "no-referrer"
    response.headers["Cache-Control"] = "no-store"
    response.headers["Content-Security-Policy"] = (
        "default-src 'self'; script-src 'self' 'unsafe-inline'; "
        "style-src 'self' 'unsafe-inline'; object-src 'none'; "
        "base-uri 'none'; frame-ancestors 'none'"
    )
    return response


def _cleanup_old_jobs() -> None:
    """Remove job folders older than 24 hours so temporary outputs do not pile up."""
    if not JOBS_DIR.exists():
        return
    cutoff = time.time() - MAX_JOB_AGE_SECONDS
    for entry in JOBS_DIR.iterdir():
        if entry.is_dir():
            try:
                if entry.stat().st_mtime < cutoff:
                    shutil.rmtree(entry, ignore_errors=True)
            except OSError:
                pass


def _parse_optional_int(value: str | None, label: str) -> Optional[int]:
    if value is None or not value.strip():
        return None
    try:
        parsed = int(value.strip())
    except ValueError as exc:
        raise HTTPException(status_code=400, detail=f"{label} must be a whole number.") from exc
    if parsed < 1:
        raise HTTPException(status_code=400, detail=f"{label} must be 1 or greater.")
    return parsed


def _unique_path(directory: Path, stem: str, suffix: str) -> Path:
    candidate = directory / f"{stem}{suffix}"
    counter = 2
    while candidate.exists():
        candidate = directory / f"{stem}_{counter}{suffix}"
        counter += 1
    return candidate


@app.get("/", response_class=HTMLResponse)
def index() -> HTMLResponse:
    index_file = STATIC_DIR / "index.html"
    if not index_file.exists():
        raise HTTPException(status_code=404, detail="UI file not found.")
    return HTMLResponse(index_file.read_text(encoding="utf-8"))


@app.get("/api/health")
def health() -> dict[str, str]:
    return {"status": "ok"}


@app.post("/api/convert")
async def convert_endpoint(
    files: list[UploadFile] = File(...),
    start_page: Optional[str] = Form(None),
    end_page: Optional[str] = Form(None),
) -> dict:
    if not files:
        raise HTTPException(status_code=400, detail="Please upload at least one PDF file.")
    if len(files) > MAX_BATCH_FILES:
        raise HTTPException(
            status_code=400, detail=f"Too many files in one batch (max {MAX_BATCH_FILES})."
        )

    start_num = _parse_optional_int(start_page, "Start page")
    end_num = _parse_optional_int(end_page, "End page")
    if start_num is not None and end_num is not None and end_num < start_num:
        raise HTTPException(
            status_code=400, detail="End page must be greater than or equal to Start page."
        )

    _cleanup_old_jobs()

    job_id = uuid.uuid4().hex[:16]
    job_dir = JOBS_DIR / job_id
    upload_dir = job_dir / "uploads"
    out_dir = job_dir / "outputs"
    upload_dir.mkdir(parents=True, exist_ok=True)
    out_dir.mkdir(parents=True, exist_ok=True)

    results = []
    succeeded_files: list[Path] = []

    try:
        for upload in files:
            safe_pdf_name = sanitize_pdf_filename(upload.filename)
            original_display = Path(upload.filename or safe_pdf_name).name

            if not original_display.lower().endswith(".pdf"):
                results.append(
                    {
                        "filename": original_display,
                        "status": "error",
                        "error": "Skipped: only .pdf files are supported.",
                    }
                )
                await upload.close()
                continue

            pdf_path = _unique_path(upload_dir, Path(safe_pdf_name).stem, ".pdf")
            docx_path = _unique_path(out_dir, Path(safe_pdf_name).stem, ".docx")

            total_bytes = 0
            first_chunk = b""
            too_large = False
            with pdf_path.open("wb") as buffer:
                while chunk := await upload.read(1024 * 1024):
                    if not first_chunk:
                        first_chunk = chunk[:1024]
                    total_bytes += len(chunk)
                    if total_bytes > MAX_PDF_BYTES:
                        too_large = True
                        break
                    buffer.write(chunk)
            await upload.close()

            if too_large:
                pdf_path.unlink(missing_ok=True)
                limit_mb = MAX_PDF_BYTES // (1024 * 1024)
                results.append(
                    {
                        "filename": original_display,
                        "status": "error",
                        "error": f"File exceeds the {limit_mb} MB size limit.",
                    }
                )
                continue

            if total_bytes == 0 or not has_pdf_magic(first_chunk):
                pdf_path.unlink(missing_ok=True)
                results.append(
                    {
                        "filename": original_display,
                        "status": "error",
                        "error": "Invalid PDF file (missing %PDF- signature).",
                    }
                )
                continue

            try:
                conv = await asyncio.to_thread(
                    convert_pdf_to_docx,
                    pdf_path,
                    docx_path,
                    start_num,
                    end_num,
                )
                succeeded_files.append(conv.output_docx)
                results.append(
                    {
                        "filename": original_display,
                        "output_name": conv.output_docx.name,
                        "status": "ok",
                        "used_ocr": conv.used_ocr,
                        "total_pages": conv.total_pages,
                        "converted_pages": conv.converted_pages,
                        "elapsed_seconds": conv.elapsed_seconds,
                        "size_bytes": conv.output_docx.stat().st_size,
                        "download_url": f"/api/download/{job_id}/{quote(conv.output_docx.name)}",
                    }
                )
            except Exception as exc:
                results.append(
                    {
                        "filename": original_display,
                        "status": "error",
                        "error": str(exc),
                    }
                )
    finally:
        shutil.rmtree(upload_dir, ignore_errors=True)

    zip_url = None
    if len(succeeded_files) > 1:
        zip_path = out_dir / "converted_word_docs.zip"
        with zipfile.ZipFile(zip_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            for docx_file in succeeded_files:
                zf.write(docx_file, arcname=docx_file.name)
        zip_url = f"/api/download-zip/{job_id}"

    return {
        "job_id": job_id,
        "succeeded": len(succeeded_files),
        "failed": sum(1 for r in results if r["status"] == "error"),
        "zip_url": zip_url,
        "results": results,
    }


def _resolve_job_file(job_id: str, filename: str) -> Path:
    if not re.fullmatch(r"[a-f0-9]{12,16}", job_id):
        raise HTTPException(status_code=400, detail="Invalid job id.")
    safe_name = Path(filename).name
    out_dir = (JOBS_DIR / job_id / "outputs").resolve()
    target = (out_dir / safe_name).resolve()
    if out_dir not in target.parents or not target.exists():
        raise HTTPException(status_code=404, detail="Converted file not found.")
    return target


@app.get("/api/download/{job_id}/{filename}")
def download_file(job_id: str, filename: str) -> FileResponse:
    target = _resolve_job_file(job_id, filename)
    return FileResponse(path=target, media_type=DOCX_MIME, filename=target.name)


@app.get("/api/download-zip/{job_id}")
def download_zip(job_id: str) -> FileResponse:
    target = _resolve_job_file(job_id, "converted_word_docs.zip")
    return FileResponse(path=target, media_type="application/zip", filename="converted_word_docs.zip")


def main() -> None:
    parser = argparse.ArgumentParser(description="Start the local PDF-to-Word web UI.")
    parser.add_argument("--host", default="127.0.0.1", help="Bind host (default: 127.0.0.1).")
    parser.add_argument("--port", type=int, default=8765, help="Bind port (default: 8765).")
    parser.add_argument("--no-browser", action="store_true", help="Do not auto-open browser.")
    args = parser.parse_args()

    url = f"http://{args.host}:{args.port}"
    if not args.no_browser:
        threading.Timer(0.8, lambda: webbrowser.open(url)).start()

    print(f"Local PDF to Word Converter running at {url}")
    uvicorn.run(app, host=args.host, port=args.port, log_level="warning")


if __name__ == "__main__":
    main()
