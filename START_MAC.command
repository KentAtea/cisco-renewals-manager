#!/bin/bash
# Cisco Renewals Manager – start på Mac (dobbeltklik på filen).
# Samme program, samme database (renewals.db) og samme opdaterings-ZIP som på Windows. Programmet kører kun lokalt på
# http://127.0.0.1:8765 og stoppes ved at lukke dette vindue (eller Ctrl+C).
# Virker på både Apple Silicon (M1/M2/M3/M4) og Intel-Mac med Python 3.10 eller nyere.

cd "$(dirname "$0")" || exit 1
URL="http://127.0.0.1:8765"
PYTHON_DOWNLOAD="https://www.python.org/downloads/macos/"

pause_and_exit() {
  echo
  read -r -p "Tryk Enter for at lukke vinduet ..." _
  exit "${1:-0}"
}

ok_python() {   # Python 3.10 eller nyere?
  "$1" -c 'import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)' >/dev/null 2>&1
}

find_python() {
  # 1) Programmets eget miljø (oprettes af INSTALL_PDF_MAC.command – indeholder også PDF-modulet)
  if [ -x ./.venv/bin/python3 ] && ok_python ./.venv/bin/python3; then echo ./.venv/bin/python3; return 0; fi
  # 2) Python fra python.org (anbefalet) eller Homebrew – nyeste version først
  # CRM_PYTHON_CANDIDATES bruges kun af de automatiske tests
  for p in ${CRM_PYTHON_CANDIDATES:-python3.14 python3.13 python3.12 python3.11 python3.10 \
           /Library/Frameworks/Python.framework/Versions/Current/bin/python3 \
           /opt/homebrew/bin/python3 /usr/local/bin/python3 python3}; do
    c=$(command -v "$p" 2>/dev/null) || continue
    # macOS' egen /usr/bin/python3 beder om at installere udviklerværktøjer, hvis de mangler – brug den kun, når de findes
    if [ "$c" = /usr/bin/python3 ] && ! xcode-select -p >/dev/null 2>&1; then continue; fi
    if ok_python "$c"; then echo "$c"; return 0; fi
  done
  return 1
}

PY=$(find_python)
if [ -n "$CRM_FIND_PYTHON_ONLY" ]; then echo "${PY:-INGEN}"; exit 0; fi   # kun til automatiske tests

echo "Cisco Renewals Manager"
echo "======================"

if [ -z "$PY" ]; then
  echo
  echo "Python 3.10 eller nyere blev ikke fundet på denne Mac."
  echo "Installér Python fra python.org (vælg 'macOS 64-bit universal2 installer' – virker på både"
  echo "Apple Silicon og Intel), og dobbeltklik derefter på START_MAC.command igen."
  echo "Se også MAC_INSTALLATION.md i programmappen."
  if command -v osascript >/dev/null 2>&1; then
    answer=$(osascript -e 'display dialog "Cisco Renewals Manager kræver Python 3.10 eller nyere.\n\nInstallér Python fra python.org (universal2-installer til Apple Silicon og Intel), og start programmet igen." buttons {"Luk", "Åbn python.org"} default button "Åbn python.org" with title "Cisco Renewals Manager"' 2>/dev/null)
    case "$answer" in *python.org*) open "$PYTHON_DOWNLOAD" ;; esac
  fi
  pause_and_exit 1
fi

# Kører programmet allerede (fx i et andet vindue)? Så åbnes det bare i browseren.
if curl -s -o /dev/null --max-time 2 "$URL/"; then
  echo "Programmet kører allerede – åbner $URL i browseren."
  open "$URL"
  sleep 2
  exit 0
fi

arch=$(uname -m)
pyinfo=$("$PY" -c 'import platform; print(platform.python_version(), platform.machine())' 2>/dev/null)
echo "Mac: $arch · Python: $pyinfo ($PY)"
if [ "$(sysctl -in sysctl.proc_translated 2>/dev/null)" = "1" ]; then
  echo "Bemærk: Python kører via Rosetta (Intel-udgave på Apple Silicon). Det virker, men er lidt langsommere."
fi
echo "Programmet åbner i browseren på $URL"
echo "Luk dette vindue (eller tryk Ctrl+C) for at stoppe programmet."
echo

"$PY" app.py
status=$?
if [ $status -ne 0 ]; then
  echo
  echo "Programmet stoppede med en fejl (kode $status). Se beskeden ovenfor og renewals-system.log i programmappen."
  pause_and_exit $status
fi
