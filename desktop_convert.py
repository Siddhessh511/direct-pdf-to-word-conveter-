"""Cross-platform silent desktop launcher with native progress UI (Windows & Linux).

- Windows: shows ProgressPopup.exe (zero CMD flash), connects to the persistent local
  worker (or starts it), then opens File Explorer with the converted .docx selected.
- Linux: uses zenity progress dialog if available, connects to the persistent systemd
  worker (or starts it), then opens the output folder via xdg-open.
"""

from __future__ import annotations

import argparse
import ctypes
import json
import os
import shutil
import socket
import subprocess
import sys
from pathlib import Path
from typing import Callable

from security import get_desktop_word_dir, get_or_create_worker_token, validate_pdf_path

BASE_DIR = Path(__file__).resolve().parent
POPUP_EXE = BASE_DIR / "ProgressPopup.exe"
WORKER_HOST = "127.0.0.1"
WORKER_PORT = 8764
CREATE_NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


class _PopupClient:
    """Wrapper around ProgressPopup.exe (Windows) or zenity (Linux)."""

    def __init__(self, initial_title: str, enabled: bool = True) -> None:
        self.proc: subprocess.Popen[str] | None = None
        self.kind = "none"
        if not enabled:
            return

        if os.name == "nt" and POPUP_EXE.exists():
            try:
                self.proc = subprocess.Popen(
                    [str(POPUP_EXE), initial_title],
                    stdin=subprocess.PIPE,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    text=True,
                    encoding="utf-8",
                )
                self.kind = "wpf"
            except Exception:
                self.proc = None
        elif os.name != "nt" and shutil.which("zenity") and (
            os.environ.get("DISPLAY") or os.environ.get("WAYLAND_DISPLAY")
        ):
            try:
                self.proc = subprocess.Popen(
                    [
                        "zenity",
                        "--progress",
                        "--title=PDF to Word Converter",
                        f"--text={initial_title}",
                        "--percentage=0",
                        "--auto-close",
                        "--no-cancel",
                    ],
                    stdin=subprocess.PIPE,
                    stdout=subprocess.DEVNULL,
                    stderr=subprocess.DEVNULL,
                    text=True,
                    encoding="utf-8",
                )
                self.kind = "zenity"
            except Exception:
                self.proc = None

    def send_wpf(self, line: str) -> None:
        if self.kind != "wpf" or self.proc is None or self.proc.poll() is not None or self.proc.stdin is None:
            return
        try:
            self.proc.stdin.write(line.replace("\n", " ") + "\n")
            self.proc.stdin.flush()
        except Exception:
            pass

    def set_title(self, title: str) -> None:
        if self.kind == "wpf":
            self.send_wpf(f"TITLE|{title}")
        elif self.kind == "zenity" and self.proc and self.proc.stdin and self.proc.poll() is None:
            try:
                self.proc.stdin.write(f"# {title}\n")
                self.proc.stdin.flush()
            except Exception:
                pass

    def set_progress(self, pct: int, status: str) -> None:
        if self.kind == "wpf":
            self.send_wpf(f"PROGRESS|{pct}")
            self.send_wpf(f"STATUS|{status}")
        elif self.kind == "zenity" and self.proc and self.proc.stdin and self.proc.poll() is None:
            try:
                self.proc.stdin.write(f"{pct}\n# {status}\n")
                self.proc.stdin.flush()
            except Exception:
                pass

    def close_ok(self) -> None:
        if self.proc is None:
            return
        if self.kind == "wpf":
            self.send_wpf("DONE|Saved!")
        elif self.kind == "zenity" and self.proc.stdin and self.proc.poll() is None:
            try:
                self.proc.stdin.write("100\n")
                self.proc.stdin.flush()
            except Exception:
                pass
        try:
            if self.proc.stdin:
                self.proc.stdin.close()
            self.proc.wait(timeout=0.35)
        except Exception:
            try:
                self.proc.terminate()
            except Exception:
                pass

    def show_error(self, message: str) -> None:
        if self.kind == "wpf" and self.proc is not None and self.proc.poll() is None:
            self.send_wpf(f"ERROR|{message}")
            try:
                if self.proc.stdin:
                    self.proc.stdin.close()
            except Exception:
                pass
            return
        if self.proc is not None:
            try:
                self.proc.terminate()
            except Exception:
                pass
        if os.name == "nt":
            try:
                ctypes.windll.user32.MessageBoxW(0, message, "PDF to Word Converter", 0x10)
                return
            except Exception:
                pass
        elif shutil.which("zenity") and (os.environ.get("DISPLAY") or os.environ.get("WAYLAND_DISPLAY")):
            try:
                subprocess.Popen(["zenity", "--error", "--title=PDF to Word Converter", f"--text={message}"])
                return
            except Exception:
                pass
        print(message, file=sys.stderr)


def _spawn_warm_worker() -> None:
    if os.name == "nt":
        pythonw = BASE_DIR / ".venv" / "Scripts" / "pythonw.exe"
        exe = pythonw if pythonw.exists() else Path(sys.executable)
        flags = getattr(subprocess, "CREATE_NO_WINDOW", 0) | getattr(subprocess, "DETACHED_PROCESS", 0)
        kwargs: dict = {"creationflags": flags}
    else:
        python_bin = BASE_DIR / ".venv" / "bin" / "python"
        exe = python_bin if python_bin.exists() else Path(sys.executable)
        kwargs = {"start_new_session": True}

    try:
        subprocess.Popen(
            [str(exe), str(BASE_DIR / "worker.py")],
            cwd=str(BASE_DIR),
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            close_fds=True,
            **kwargs,
        )
    except Exception:
        pass


def _pick_pdf_files() -> list[Path]:
    """Open a native multi-file PDF picker on Windows or Linux."""
    if os.name == "nt":
        ps = (
            "Add-Type -AssemblyName System.Windows.Forms; "
            "$d = New-Object System.Windows.Forms.OpenFileDialog; "
            "$d.Title = 'Select PDF file(s) to convert to Word'; "
            "$d.Filter = 'PDF files (*.pdf)|*.pdf'; "
            "$d.Multiselect = $true; "
            "if ($d.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { "
            "$d.FileNames | ForEach-Object { Write-Output $_ } }"
        )
        proc = subprocess.run(
            ["powershell", "-NoProfile", "-STA", "-Command", ps],
            capture_output=True,
            text=True,
            creationflags=CREATE_NO_WINDOW,
        )
        return [Path(line.strip()) for line in proc.stdout.splitlines() if line.strip()]

    if shutil.which("zenity") and (os.environ.get("DISPLAY") or os.environ.get("WAYLAND_DISPLAY")):
        proc = subprocess.run(
            [
                "zenity",
                "--file-selection",
                "--multiple",
                "--separator=\n",
                "--title=Select PDF file(s) to convert to Word",
                "--file-filter=PDF files | *.pdf *.PDF",
            ],
            capture_output=True,
            text=True,
        )
        if proc.returncode == 0:
            return [Path(line.strip()) for line in proc.stdout.splitlines() if line.strip()]
    return []


def _try_warm_worker(
    pdf_path: Path,
    docx_path: Path,
    start_page: int | None,
    end_page: int | None,
    on_progress: Callable[[int, int], None],
) -> tuple[bool, dict | None]:
    token = get_or_create_worker_token()
    try:
        with socket.create_connection((WORKER_HOST, WORKER_PORT), timeout=0.15) as sock:
            sock.settimeout(300)
            req = (
                json.dumps(
                    {
                        "token": token,
                        "pdf_path": str(pdf_path),
                        "docx_path": str(docx_path),
                        "start_page": start_page,
                        "end_page": end_page,
                        "stream": True,
                    }
                )
                + "\n"
            )
            sock.sendall(req.encode("utf-8"))
            file_obj = sock.makefile("r", encoding="utf-8")
            last_msg: dict | None = None
            for raw_line in file_obj:
                line = raw_line.strip()
                if not line:
                    continue
                msg = json.loads(line)
                if msg.get("event") == "progress":
                    on_progress(int(msg["done"]), int(msg["total"]))
                else:
                    last_msg = msg
                    break
            return (last_msg is not None), last_msg
    except OSError:
        return False, None


def _open_output_in_explorer(outputs: list[Path]) -> None:
    if not outputs:
        return
    if os.name == "nt":
        if len(outputs) == 1:
            target = str(outputs[0])
            if '"' not in target:
                subprocess.Popen(f'explorer.exe /select,"{target}"')
                return
        subprocess.Popen(["explorer.exe", str(outputs[0].parent)])
    else:
        opener = shutil.which("xdg-open")
        if opener:
            subprocess.Popen(
                [opener, str(outputs[0].parent)],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                start_new_session=True,
            )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Silent exact-layout PDF-to-Word launcher.")
    parser.add_argument("pdfs", nargs="*", type=Path, help="Input PDF file(s). Opens a file picker if omitted.")
    parser.add_argument("--start", type=int, default=None, help="Optional 1-based start page.")
    parser.add_argument("--end", type=int, default=None, help="Optional 1-based end page.")
    parser.add_argument(
        "--in-place",
        action="store_true",
        help="Save .docx next to each source PDF instead of Desktop/word.",
    )
    parser.add_argument(
        "--no-open",
        action="store_true",
        help="Do not open the output folder after conversion.",
    )
    parser.add_argument(
        "--no-ui",
        action="store_true",
        help="Disable the floating progress popup.",
    )
    args = parser.parse_args(argv)

    selected_pdfs = list(args.pdfs) if args.pdfs else _pick_pdf_files()
    if not selected_pdfs:
        return 0

    out_dir = None if args.in_place else get_desktop_word_dir()
    if out_dir is not None:
        out_dir.mkdir(parents=True, exist_ok=True)

    first_name = selected_pdfs[0].name if len(selected_pdfs) == 1 else f"{len(selected_pdfs)} PDF files"
    popup = _PopupClient(first_name, enabled=(not args.no_ui))
    popup.set_progress(-1, "Converting into editable Word document...")

    outputs: list[Path] = []
    errors: list[str] = []
    worker_missing = False
    total_files = len(selected_pdfs)

    for idx, pdf_arg in enumerate(selected_pdfs):
        try:
            pdf_path = validate_pdf_path(pdf_arg)
        except Exception as exc:
            errors.append(f"{pdf_arg.name}: {exc}")
            continue

        if total_files > 1:
            popup.set_title(f"({idx + 1}/{total_files}) {pdf_path.name}")
        else:
            popup.set_title(pdf_path.name)

        def _update_progress(done: int, total: int) -> None:
            if total <= 0:
                return
            if done <= 0:
                popup.set_progress(-1, f"Converting {total} page(s) into editable Word document...")
                return
            frac = (idx + (done / total)) / total_files
            pct = min(95, 5 + int(round(frac * 90)))
            status = "Saving Word file..." if done >= total else f"Converting page {done} of {total}..."
            popup.set_progress(pct, status)

        target = (
            pdf_path.with_suffix(".docx")
            if out_dir is None
            else (out_dir / f"{pdf_path.stem}.docx")
        )
        hit, resp = _try_warm_worker(pdf_path, target, args.start, args.end, _update_progress)
        if hit and resp is not None:
            if resp.get("ok"):
                outputs.append(Path(resp["output_docx"]))
            else:
                errors.append(f"{pdf_path.name}: {resp.get('error', 'Conversion failed.')}")
            continue

        worker_missing = True
        try:
            from converter import convert_pdf_to_docx

            res = convert_pdf_to_docx(
                pdf_path,
                target,
                start_page=args.start,
                end_page=args.end,
                progress_cb=_update_progress,
            )
            outputs.append(res.output_docx)
        except Exception as exc:
            errors.append(f"{pdf_path.name}: {exc}")

    if worker_missing:
        _spawn_warm_worker()

    if errors:
        popup.show_error("\n".join(errors))
        return 1

    if outputs and not args.no_open:
        _open_output_in_explorer(outputs)
    popup.close_ok()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
