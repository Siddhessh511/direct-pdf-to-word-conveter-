"""Persistent authenticated local worker for instant PDF-to-Word conversion.

Runs continuously in the background until PC shutdown (or explicit shutdown),
accepting only localhost TCP requests authenticated with the per-user token.
"""

from __future__ import annotations

import json
import socketserver
import threading

# Pre-import heavy modules once so conversions execute immediately.
import exact_editable  # noqa: F401
from converter import convert_pdf_to_docx
from security import (
    MAX_WORKER_REQUEST_BYTES,
    get_or_create_worker_token,
    validate_docx_output_path,
    validate_pdf_path,
    verify_worker_token,
)

HOST = "127.0.0.1"
PORT = 8764
WORKER_VERSION = 3

_convert_lock = threading.Lock()
_server_ref: socketserver.TCPServer | None = None


class _ReusableTCPServer(socketserver.ThreadingMixIn, socketserver.TCPServer):
    allow_reuse_address = True
    daemon_threads = True


class _ConvertHandler(socketserver.StreamRequestHandler):
    def handle(self) -> None:
        raw = self.rfile.readline(MAX_WORKER_REQUEST_BYTES + 1)
        if not raw:
            return
        if len(raw) > MAX_WORKER_REQUEST_BYTES:
            self._send({"event": "error", "ok": False, "error": "Request too large."})
            return

        try:
            req = json.loads(raw.decode("utf-8"))
            if not isinstance(req, dict):
                raise ValueError("Invalid request format.")

            if not verify_worker_token(req.get("token")):
                self._send({"event": "error", "ok": False, "error": "Unauthorized worker request."})
                return

            action = req.get("action")
            if action == "ping":
                self._send({"event": "done", "ok": True, "status": "ready", "version": WORKER_VERSION})
                return
            if action == "shutdown":
                self._send({"event": "done", "ok": True})
                if _server_ref is not None:
                    threading.Thread(target=_server_ref.shutdown, daemon=True).start()
                return

            pdf_path = validate_pdf_path(req["pdf_path"])
            docx_path = validate_docx_output_path(
                req.get("docx_path") or pdf_path.with_suffix(".docx")
            )
            start_page = req.get("start_page")
            end_page = req.get("end_page")
            want_stream = bool(req.get("stream", False))

            def _emit_progress(done: int, total: int) -> None:
                if not want_stream:
                    return
                step = 1 if total <= 30 else 5
                if done == 1 or done == total or (done % step == 0):
                    self._send({"event": "progress", "done": done, "total": total})

            with _convert_lock:
                res = convert_pdf_to_docx(
                    pdf_path,
                    docx_path,
                    start_page=start_page,
                    end_page=end_page,
                    progress_cb=_emit_progress,
                )

            self._send(
                {
                    "event": "done",
                    "ok": True,
                    "version": WORKER_VERSION,
                    "output_docx": str(res.output_docx),
                    "elapsed": res.elapsed_seconds,
                    "used_ocr": res.used_ocr,
                }
            )
        except Exception as exc:
            self._send({"event": "error", "ok": False, "error": str(exc)})

    def _send(self, payload: dict) -> None:
        try:
            self.wfile.write((json.dumps(payload) + "\n").encode("utf-8"))
            self.wfile.flush()
        except OSError:
            pass


def main() -> None:
    global _server_ref
    get_or_create_worker_token()
    try:
        server = _ReusableTCPServer((HOST, PORT), _ConvertHandler)
        _server_ref = server
    except OSError:
        return

    try:
        server.serve_forever()
    finally:
        server.server_close()


if __name__ == "__main__":
    main()
