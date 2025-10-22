#!/usr/bin/env bash
set -euo pipefail

# Activate local venv if present, else create it
if [ ! -d .venv ]; then
  python3 -m venv .venv
fi
source .venv/bin/activate

# Install deps (cached after first run)
pip install -r requirements.txt >/dev/null

# Run Streamlit (auto-loads .env via python-dotenv)
exec streamlit run app.py


