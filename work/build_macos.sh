#!/bin/bash
set -euo pipefail

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
PROJECT_DIR="$(cd "$SCRIPT_DIR/.." && pwd)"
PYTHON_BIN="${PYTHON_BIN:-python3}"

echo "[1/4] Checking Python and Tkinter..."
"$PYTHON_BIN" -c 'import tkinter, openpyxl; print("Python/Tkinter/openpyxl OK")'

echo "[2/4] Installing build dependency..."
"$PYTHON_BIN" -m pip install --upgrade pyinstaller openpyxl

echo "[3/4] Building macOS application..."
rm -rf "$PROJECT_DIR/dist/shanghai-qywx-weekly-daily-agent.app" "$PROJECT_DIR/build/macos"
"$PYTHON_BIN" -m PyInstaller \
  --noconfirm \
  --clean \
  --windowed \
  --onedir \
  --name "shanghai-qywx-weekly-daily-agent" \
  --distpath "$PROJECT_DIR/dist" \
  --workpath "$PROJECT_DIR/build/macos" \
  --specpath "$PROJECT_DIR/build/macos" \
  "$SCRIPT_DIR/上海企微日报小工具.py"

echo "[4/4] Done"
echo "App: $PROJECT_DIR/dist/shanghai-qywx-weekly-daily-agent.app"
echo "You can double-click the .app, or zip it for distribution."
