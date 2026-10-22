#!/bin/bash
# Cisco Renewals Manager – installér PDF-modulet (reportlab) på Mac. Skal kun køres én gang og kræver internet.
# Modulet lægges i et lokalt Python-miljø i programmappen (.venv), så Python-installationen på Mac'en ikke ændres.
# START_MAC.command bruger automatisk dette miljø bagefter. Alle andre funktioner virker også uden PDF-modulet.

cd "$(dirname "$0")" || exit 1

pause_and_exit() {
  echo
  read -r -p "Tryk Enter for at lukke vinduet ..." _
  exit "${1:-0}"
}

ok_python() {
  "$1" -c 'import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)' >/dev/null 2>&1
}

find_python() {
  # CRM_PYTHON_CANDIDATES bruges kun af de automatiske tests
  for p in ${CRM_PYTHON_CANDIDATES:-python3.14 python3.13 python3.12 python3.11 python3.10 \
           /Library/Frameworks/Python.framework/Versions/Current/bin/python3 \
           /opt/homebrew/bin/python3 /usr/local/bin/python3 python3}; do
    c=$(command -v "$p" 2>/dev/null) || continue
    if [ "$c" = /usr/bin/python3 ] && ! xcode-select -p >/dev/null 2>&1; then continue; fi
    if ok_python "$c"; then echo "$c"; return 0; fi
  done
  return 1
}

echo "Cisco Renewals Manager – PDF-modul"
echo "=================================="

if [ -x ./.venv/bin/python3 ] && ok_python ./.venv/bin/python3; then
  VPY=./.venv/bin/python3
else
  PY=$(find_python)
  if [ -z "$PY" ]; then
    echo "Python 3.10 eller nyere blev ikke fundet. Installér Python fra python.org først (se MAC_INSTALLATION.md)."
    pause_and_exit 1
  fi
  echo "Opretter et lokalt Python-miljø i programmappen (.venv) med $PY ..."
  if ! "$PY" -m venv .venv; then
    echo "Det lokale Python-miljø kunne ikke oprettes."
    pause_and_exit 1
  fi
  VPY=./.venv/bin/python3
fi

echo "Henter og installerer reportlab ..."
if "$VPY" -m pip install --disable-pip-version-check reportlab; then
  echo
  echo "PDF-modulet er installeret. Luk programmet, hvis det kører, og start det igen med START_MAC.command."
  pause_and_exit 0
else
  echo
  echo "Installationen fejlede. Kontrollér internetforbindelsen. På et firmanetværk kan IT være nødt til at hjælpe."
  pause_and_exit 1
fi
