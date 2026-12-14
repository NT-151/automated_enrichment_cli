#!/bin/bash
# First run sets everything up; afterwards it just opens the app in your browser.
cd "$(dirname "$0")"
if [ ! -d .venv ]; then
  python3 -m venv .venv && .venv/bin/pip install -q -r requirements.txt
fi
exec .venv/bin/streamlit run app.py --server.headless false
