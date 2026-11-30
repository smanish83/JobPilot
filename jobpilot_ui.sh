#!/usr/bin/env bash
# Opens the JobPilot window in your browser. Keep this terminal open while you use it.
DIR="$(cd "$(dirname "$0")" && pwd)"
cd "$DIR"
if [ -x "$DIR/.venv/bin/python" ]; then exec "$DIR/.venv/bin/python" "$DIR/jobpilot.py" ui "$@"; fi
exec python3 "$DIR/jobpilot.py" ui "$@"
