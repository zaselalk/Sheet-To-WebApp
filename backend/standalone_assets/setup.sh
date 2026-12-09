#!/usr/bin/env bash
# One-time setup for a native (no-Docker) instance on macOS/Linux.
# Usage:  bash setup.sh
set -euo pipefail
cd "$(dirname "$0")"

if [ ! -d .venv ]; then
  python3 -m venv .venv
fi
./.venv/bin/python -m pip install -q -r backend/requirements.txt

npm install --prefix frontend
npm run build --prefix frontend

if [ -f .env ]; then
  set -a; . ./.env; set +a
fi
export DATABASE_URL="${DATABASE_URL:-sqlite:///./backend/data.db}"

echo ""
echo "Setup complete. Start your instance with:"
echo "  ./.venv/bin/python -m uvicorn app.main:app --app-dir backend --port 8000"
echo "Then open http://127.0.0.1:8000"
