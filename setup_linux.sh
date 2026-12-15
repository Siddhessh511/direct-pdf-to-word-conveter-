#!/usr/bin/env bash
set -euo pipefail

PROJECT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
cd "$PROJECT_DIR"

echo "=== PDF to Word Converter - Linux Setup ==="

if ! command -v python3 >/dev/null 2>&1; then
  echo "Error: python3 (3.10+) is required." >&2
  exit 1
fi

if [ ! -d ".venv" ]; then
  echo "[1/4] Creating virtual environment..."
  python3 -m venv .venv
fi

echo "[2/4] Installing Python dependencies..."
.venv/bin/python -m pip install --upgrade pip --quiet
.venv/bin/python -m pip install -r requirements.txt

if ! command -v tesseract >/dev/null 2>&1; then
  echo "[Note] 'tesseract' not found. Digital PDFs work right away; for scanned PDF OCR install:"
  echo "       Ubuntu/Debian: sudo apt install tesseract-ocr"
  echo "       Fedora:        sudo dnf install tesseract"
  echo "       Arch:          sudo pacman -S tesseract"
fi

echo "[3/4] Installing desktop launcher & file-manager right-click action..."
APP_DIR="$HOME/.local/share/applications"
mkdir -p "$APP_DIR"
cat > "$APP_DIR/pdf-to-word.desktop" <<EOF
[Desktop Entry]
Type=Application
Name=Convert to Word (Exact Format)
Comment=Convert PDF to exact-layout editable Word (.docx)
Exec=$PROJECT_DIR/.venv/bin/python $PROJECT_DIR/desktop_convert.py %F
MimeType=application/pdf;
Icon=x-office-document
Terminal=false
Categories=Office;Utility;
EOF
chmod +x "$APP_DIR/pdf-to-word.desktop"
command -v update-desktop-database >/dev/null 2>&1 && update-desktop-database "$APP_DIR" || true

NAUTILUS_SCRIPTS="$HOME/.local/share/nautilus/scripts"
mkdir -p "$NAUTILUS_SCRIPTS"
rm -f "$NAUTILUS_SCRIPTS/Convert to Word"
cat > "$NAUTILUS_SCRIPTS/Convert to Word (Exact Format)" <<EOF
#!/usr/bin/env bash
exec "$PROJECT_DIR/.venv/bin/python" "$PROJECT_DIR/desktop_convert.py" "\$@"
EOF
chmod +x "$NAUTILUS_SCRIPTS/Convert to Word"

echo "[4/4] Installing persistent background worker (systemd --user)..."
if command -v systemctl >/dev/null 2>&1 && systemctl --user status >/dev/null 2>&1; then
  UNIT_DIR="$HOME/.config/systemd/user"
  mkdir -p "$UNIT_DIR"
  cat > "$UNIT_DIR/pdf-to-word-worker.service" <<EOF
[Unit]
Description=PDF to Word Exact-Layout Background Worker
After=default.target

[Service]
Type=simple
WorkingDirectory=$PROJECT_DIR
ExecStart=$PROJECT_DIR/.venv/bin/python $PROJECT_DIR/worker.py
Restart=always
RestartSec=2

[Install]
WantedBy=default.target
EOF
  systemctl --user daemon-reload
  systemctl --user enable --now pdf-to-word-worker.service
  echo "Persistent worker enabled via systemd --user (runs until PC shutdown)."
else
  nohup "$PROJECT_DIR/.venv/bin/python" "$PROJECT_DIR/worker.py" >/dev/null 2>&1 &
  echo "Started background worker (systemd --user unavailable; add worker.py to your desktop session startup)."
fi

echo ""
echo "Setup complete! Converted files save to ~/Desktop/word."
