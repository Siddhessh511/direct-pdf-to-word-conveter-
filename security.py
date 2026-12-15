"""Shared security helpers, limits, and cross-platform path utilities."""

from __future__ import annotations

import hmac
import os
import re
import secrets
import stat
import subprocess
from pathlib import Path

MAX_PDF_BYTES = 150 * 1024 * 1024  # 150 MB
MAX_BATCH_FILES = 25
MAX_WORKER_REQUEST_BYTES = 16 * 1024
MAX_PAGES_PER_DOC = 500
MAX_RENDER_PIXELS = 25_000_000  # ~25 MP cap per page prevents memory-bomb PDFs

_SAFE_NAME_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')


def get_state_dir() -> Path:
    """Return a user-private directory for worker auth tokens and runtime state."""
    if os.name == "nt":
        base = Path(os.environ.get("LOCALAPPDATA") or (Path.home() / "AppData" / "Local"))
        state_dir = base / "PdfToWordConverter"
    else:
        base = Path(os.environ.get("XDG_CONFIG_HOME") or (Path.home() / ".config"))
        state_dir = base / "pdf-to-word-converter"

    state_dir.mkdir(parents=True, exist_ok=True)
    if os.name != "nt":
        try:
            os.chmod(state_dir, stat.S_IRWXU)
        except OSError:
            pass
    return state_dir


def get_or_create_worker_token() -> str:
    """Read or generate the local per-user shared secret for worker IPC."""
    token_file = get_state_dir() / "worker.token"
    if token_file.exists():
        existing = token_file.read_text(encoding="utf-8").strip()
        if len(existing) >= 32:
            return existing

    token = secrets.token_hex(32)
    flags = os.O_WRONLY | os.O_CREAT | os.O_TRUNC
    mode = 0o600
    fd = os.open(str(token_file), flags, mode)
    try:
        os.write(fd, (token + "\n").encode("utf-8"))
    finally:
        os.close(fd)
    if os.name != "nt":
        try:
            os.chmod(token_file, stat.S_IRUSR | stat.S_IWUSR)
        except OSError:
            pass
    return token


def verify_worker_token(candidate: str | None) -> bool:
    """Constant-time check against the local per-user worker token."""
    if not candidate or not isinstance(candidate, str):
        return False
    expected = get_or_create_worker_token()
    return hmac.compare_digest(candidate.strip(), expected)


def has_pdf_magic(header: bytes) -> bool:
    """PDF files must contain %PDF- within the first 1024 bytes."""
    return b"%PDF-" in header[:1024]


def validate_pdf_path(raw_path: str | Path) -> Path:
    """Validate that a path points to a readable, non-empty PDF within size limits."""
    raw_str = str(raw_path)
    if "\x00" in raw_str:
        raise ValueError("Invalid file path.")
    src = Path(raw_path).resolve(strict=True)
    if not src.is_file():
        raise FileNotFoundError(f"PDF file not found: {src}")
    if src.suffix.lower() != ".pdf":
        raise ValueError(f"Expected a .pdf file, got: {src.name}")

    size = src.stat().st_size
    if size <= 0:
        raise ValueError("PDF file is empty.")
    if size > MAX_PDF_BYTES:
        limit_mb = MAX_PDF_BYTES // (1024 * 1024)
        raise ValueError(f"PDF exceeds the {limit_mb} MB safety limit.")

    with src.open("rb") as fh:
        header = fh.read(1024)
    if not has_pdf_magic(header):
        raise ValueError("File is not a valid PDF document (missing %PDF- signature).")

    return src


def validate_docx_output_path(raw_path: str | Path) -> Path:
    """Validate and normalize a destination .docx path."""
    raw_str = str(raw_path)
    if "\x00" in raw_str:
        raise ValueError("Invalid output path.")
    dst = Path(raw_path).resolve()
    if dst.suffix.lower() != ".docx":
        raise ValueError("Output file must have a .docx extension.")
    return dst


def sanitize_pdf_filename(raw_name: str | None) -> str:
    """Strip directory parts and unsafe characters from an uploaded filename."""
    name = Path(raw_name or "document.pdf").name
    cleaned = _SAFE_NAME_RE.sub("_", name).strip(" .")
    if not cleaned:
        cleaned = "document.pdf"
    if not cleaned.lower().endswith(".pdf"):
        cleaned = f"{cleaned}.pdf"
    return cleaned


def get_desktop_word_dir() -> Path:
    """Return Desktop/word cross-platform (respecting XDG desktop dir on Linux)."""
    if os.name == "nt":
        desktop = Path(os.environ.get("USERPROFILE") or Path.home()) / "Desktop"
    else:
        desktop = Path.home() / "Desktop"
        try:
            proc = subprocess.run(
                ["xdg-user-dir", "DESKTOP"],
                capture_output=True,
                text=True,
                timeout=2,
            )
            out = proc.stdout.strip()
            if proc.returncode == 0 and out:
                desktop = Path(out)
        except Exception:
            pass
    return desktop / "word"
