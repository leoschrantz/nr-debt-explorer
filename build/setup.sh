#!/bin/bash
# One-time setup for a fresh session or computer. Safe to run again.
# Installs what build/make.py needs: openpyxl (writes the workbook), LibreOffice (calculates it), Playwright (runs the page for checking).
set -e
SUDO=""; [ "$(id -u)" != "0" ] && command -v sudo >/dev/null && SUDO="sudo"
python3 -m pip install --quiet openpyxl playwright 2>/dev/null || python3 -m pip install --quiet --break-system-packages openpyxl playwright
if ! command -v soffice >/dev/null && ! command -v libreoffice >/dev/null; then
  $SUDO apt-get update -qq && $SUDO apt-get install -y -qq libreoffice-calc
fi
# verify.py uses Playwright's Chromium if present, otherwise the machine's Chrome (/usr/bin/google-chrome).
# Only if neither exists, run:  python3 -m playwright install chromium
echo "setup done"
