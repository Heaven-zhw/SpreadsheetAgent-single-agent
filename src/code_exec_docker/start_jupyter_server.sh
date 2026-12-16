#!/usr/bin/env bash
set -euo pipefail

# Follow the baseline's launcher interface: an optional first argument is the port.
# Default to the single-agent port to keep it separate from the baseline service.
JUPYTER_API_PORT="${1:-18087}"
SCRIPT_DIR="$(cd -- "$(dirname -- "${BASH_SOURCE[0]}")" && pwd)"
cd "$SCRIPT_DIR"
export PYTHONPATH="$SCRIPT_DIR${PYTHONPATH:+:$PYTHONPATH}"

printf 'JUPYTER_API_PORT=%s\n' "$JUPYTER_API_PORT"
exec python -u api.py --port "$JUPYTER_API_PORT"
