#!/usr/bin/env bash
set -euo pipefail

ROOT_DIR="$(cd "$(dirname "$0")" && pwd)"
OUT_ZIP="${1:-$ROOT_DIR/soft2_crm_release.zip}"

cd "$ROOT_DIR"
rm -f "$OUT_ZIP"
zip -r "$OUT_ZIP" . \
  -x "*.git*" \
  -x "__pycache__/*" \
  -x "*.pyc" \
  -x ".venv/*" \
  -x "*.db"

echo "Created: $OUT_ZIP"
