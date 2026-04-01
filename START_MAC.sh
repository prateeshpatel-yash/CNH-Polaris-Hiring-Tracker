#!/bin/bash
# ─────────────────────────────────────────────────────────────
# CNH Polaris Hiring Tracker — Mac Launcher
# Double-click this file or run: bash START_MAC.sh
# ─────────────────────────────────────────────────────────────

cd "$(dirname "$0")"

echo ""
echo "  CNH Polaris Hiring Tracker"
echo "  ─────────────────────────────────────"

# ── Check Python 3 ───────────────────────────────────────────
if ! command -v python3 &>/dev/null; then
  echo ""
  echo "  ERROR: Python 3 not found."
  echo "  Install it from https://www.python.org/downloads/"
  echo ""
  read -p "  Press Enter to exit..."
  exit 1
fi

PYTHON_VERSION=$(python3 --version 2>&1)
echo "  Python : $PYTHON_VERSION"

# ── Install dependencies if needed ───────────────────────────
echo "  Checking dependencies..."
python3 -c "import flask, openpyxl" 2>/dev/null
if [ $? -ne 0 ]; then
  echo "  Installing required packages (flask, openpyxl)..."
  pip3 install flask openpyxl --quiet
  if [ $? -ne 0 ]; then
    echo ""
    echo "  ERROR: Failed to install packages."
    echo "  Try running manually: pip3 install flask openpyxl"
    echo ""
    read -p "  Press Enter to exit..."
    exit 1
  fi
  echo "  Packages installed successfully."
fi

# ── Create data directory ─────────────────────────────────────
mkdir -p data

# ── Open browser after short delay ───────────────────────────
echo "  Starting server..."
echo ""
echo "  App will open in your browser automatically."
echo "  If it doesn't, open: http://localhost:5000/app"
echo ""
echo "  To stop the server press Ctrl+C"
echo "  ─────────────────────────────────────"
echo ""

# Open browser after 2 seconds
(sleep 2 && open "$(dirname "$0")/index.html") &

# ── Start server ──────────────────────────────────────────────
python3 server.py
