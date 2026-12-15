# Local PDF to Word Converter (Exact Formatting + Editable Text + OCR)

A fast, 100% offline, cross-platform (**Windows & Linux**) tool that converts PDFs into **editable Microsoft Word (`.docx`) files** while preserving the **exact visual formatting, images, tables, borders, and coordinates** of the original PDF.

- **Zero cloud uploads:** Everything runs locally on your PC.
- **Exact layout + editable text:** Keeps background graphics, shaded boxes, tables, and embedded images locked in exact position, with transparent editable Word textboxes placed on top.
- **Automatic local OCR:** Detects scanned/image-only pages (including pre-OCR'd `alpha=0` PDFs) and runs local OCR automatically (built-in **Windows OCR** on Windows; **Tesseract OCR** on Linux).
- **Large PDF ready:** Tested on 150-page, ~90 MB PDFs with chunked streaming and multi-core encoding.
- **Always-ready background worker:** Starts automatically with your PC and stays running in the background until shutdown so right-click conversions stay fast.

---

## Quick Setup (Download ZIP — No Git Required)

1. On this GitHub repository page, click the green **`<> Code`** button and choose **`Download ZIP`** (or download the latest ZIP from **Releases**).
2. **Extract** the downloaded ZIP folder anywhere on your computer (for example, `Documents\pdfconveter`).
3. Follow the Windows or Linux setup steps below inside the extracted folder.

### Windows Setup (Windows 10 / 11)
**Prerequisites:** [Python 3.10+](https://www.python.org/downloads/) (checked into PATH or `py` launcher).

1. Double-click **`setup_windows.bat`** (or run `powershell -ExecutionPolicy Bypass -File .\setup_windows.ps1`).
2. The setup script automatically:
   - Creates `.venv` and installs Python dependencies from `requirements.txt`.
   - Compiles the native floating progress popup (`ProgressPopup.exe` from `ProgressPopup.cs`).
   - Adds **Convert to Word (Exact Format)** to your `.pdf` right-click menu.
   - Enables the persistent local worker at sign-in (`HKCU\...\Run\PdfToWordWorker`) and starts it immediately.
3. **How to use:**
   - **Right-click any `.pdf`** -> *Show more options* (or `Shift + Right-click`) -> **Convert to Word (Exact Format)**.
   - A floating progress card appears (no CMD flash), saves the `.docx` to `Desktop\word`, closes automatically, and opens File Explorer to your file.

To uninstall Windows integration & stop the background worker: double-click **`uninstall_windows.bat`**.

---

### Linux Setup (Ubuntu / Debian / Fedora / Arch)
**Prerequisites:** Python 3.10+ (`python3-venv`), and optionally `tesseract-ocr` for scanned PDFs and `zenity` for the desktop progress bar.

```bash
# Optional (for scanned PDF OCR + progress bar on Ubuntu/Debian):
sudo apt update && sudo apt install -y python3-venv tesseract-ocr zenity

# Run one-time setup:
chmod +x setup_linux.sh uninstall_linux.sh start_web.sh
./setup_linux.sh
```

What `setup_linux.sh` does:
1. Creates `.venv` and installs `requirements.txt`.
2. Installs **Convert to Word (Exact Format)** into `~/.local/share/applications/pdf-to-word.desktop` and Nautilus right-click scripts (`~/.local/share/nautilus/scripts/Convert to Word (Exact Format)`).
3. Enables and starts a persistent `systemd --user` service (`pdf-to-word-worker.service` with `Restart=always`) so the worker runs automatically at login until PC shutdown.

To uninstall Linux integration & stop the service: run `./uninstall_linux.sh`.

---

## Other Ways to Run

### Local Drag-and-Drop Web UI
- **Windows:** Double-click `start_web.bat`
- **Linux:** `./start_web.sh`
- Opens `http://127.0.0.1:8765` in your browser for single or batch PDF uploads, optional page ranges, and `.docx` / `.zip` downloads.

### Drag & Drop onto `drop_pdf_here.bat` (Windows)
Drag one or more `.pdf` files onto `drop_pdf_here.bat` to save `.docx` files right next to the original PDFs.

### Command Line (CLI)
```bash
# Windows: .\.venv\Scripts\python.exe converter.py report.pdf
# Linux:   ./.venv/bin/python converter.py report.pdf

# Specific pages (1-based inclusive)
python converter.py report.pdf --start 2 --end 5

# Convert an entire folder of PDFs
python converter.py ./my_pdfs --out ./word_docs
```

---

## Security Design
- **100% local & offline:** No external API calls, telemetry, or cloud uploads. Web UI binds strictly to `127.0.0.1`.
- **Authenticated local worker:** `worker.py` binds only to `127.0.0.1:8764`, caps request payloads (`16 KB`), and verifies a per-user 256-bit random secret token stored with owner-only permissions (`0600` on Linux, `%LOCALAPPDATA%\PdfToWordConverter\worker.token` on Windows) using constant-time comparison (`hmac.compare_digest`).
- **Input & resource validation:** Enforces `%PDF-` magic-byte header checks, `150 MB` max file size, `500` max pages, `25 MP` per-page render cap (prevents decompression/pixel-bomb PDFs), filename sanitization, and full XML character/attribute escaping.
- **Hardened Web UI headers:** Sets strict `Content-Security-Policy`, `X-Content-Type-Options: nosniff`, `X-Frame-Options: DENY`, `Referrer-Policy: no-referrer`, and `Cache-Control: no-store`, and disables OpenAPI/Swagger endpoints in production.
