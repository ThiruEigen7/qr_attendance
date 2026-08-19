#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"

if [ ! -d "venv" ]; then
  python3 -m venv venv
fi

./venv/bin/pip install -r requirements.txt

export PORT="${PORT:-5000}"
export FLASK_DEBUG="${FLASK_DEBUG:-0}"

if [ "${FLASK_DEBUG}" = "1" ]; then
  ./venv/bin/python server.py
else
  ./venv/bin/gunicorn --workers 2 --bind "0.0.0.0:${PORT}" --timeout 120 server:app
fi
