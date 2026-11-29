#!/usr/bin/env bash
# Start the ADCO Drawing Comparer on http://localhost:8000
set -euo pipefail
cd "$(dirname "$0")"
exec python3 -m uvicorn app.main:app --host "${HOST:-0.0.0.0}" --port "${PORT:-8000}"
