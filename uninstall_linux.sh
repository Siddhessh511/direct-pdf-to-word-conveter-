#!/usr/bin/env bash
set -euo pipefail

if command -v systemctl >/dev/null 2>&1; then
  systemctl --user disable --now pdf-to-word-worker.service 2>/dev/null || true
  rm -f "$HOME/.config/systemd/user/pdf-to-word-worker.service"
  systemctl --user daemon-reload 2>/dev/null || true
fi

rm -f "$HOME/.local/share/applications/pdf-to-word.desktop"
rm -f "$HOME/.local/share/nautilus/scripts/Convert to Word"
rm -f "$HOME/.local/share/nautilus/scripts/Convert to Word (Exact Format)"
echo "Uninstalled PDF to Word Linux integration."
