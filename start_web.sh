#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "${BASH_SOURCE[0]}")"
if [ ! -f ".venv/bin/python" ]; then
  ./setup_linux.sh
fi
exec .venv/bin/python app.py "$@"
