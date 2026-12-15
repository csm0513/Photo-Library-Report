#!/bin/bash
# Photo Library Report - macOS launcher. Double-click in Finder to run.
cd "$(dirname "$0")" || exit 1

if ! command -v python3 >/dev/null 2>&1; then
  echo "Python 3 is not installed. Get it from https://www.python.org/downloads/ (or: xcode-select --install)"
  read -n 1 -s -r -p "Press any key to close"; exit 1
fi

if [ ! -x ".venv/bin/python" ]; then
  echo "First run: setting up... this takes a minute."
  python3 -m venv .venv || exit 1
  .venv/bin/python -m pip install --upgrade pip -q
  .venv/bin/python -m pip install -r requirements.txt -q || exit 1
fi

read -r -p "Folder of photos to scan (you can drag it here): " FOLDER
FOLDER="${FOLDER%\"}"; FOLDER="${FOLDER#\"}"; FOLDER="${FOLDER%\'}"; FOLDER="${FOLDER#\'}"
FOLDER="${FOLDER%" "}"; FOLDER="${FOLDER//\\ / }"   # Finder drag-and-drop escapes spaces
echo
echo "How should photo contents be described?"
echo "  1 = Claude AI (cloud, best detail, needs ANTHROPIC_API_KEY)"
echo "  2 = Ollama (local and private, needs Ollama installed)"
echo "  3 = No AI, camera data only"
read -r -p "Choose 1, 2 or 3 [1]: " CHOICE
case "$CHOICE" in 2) ANALYZER=ollama ;; 3) ANALYZER=none ;; *) ANALYZER=claude ;; esac

if [ "$ANALYZER" = "claude" ] && [ -z "$ANTHROPIC_API_KEY" ]; then
  read -r -s -p "Paste your Anthropic API key: " ANTHROPIC_API_KEY; echo
  export ANTHROPIC_API_KEY
fi

.venv/bin/python photo_report.py "$FOLDER" --analyzer "$ANALYZER" -o "$HOME/Desktop/Photo Report $(date +%Y-%m-%d\ %H%M).xlsx"
echo
read -n 1 -s -r -p "Press any key to close"
