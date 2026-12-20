#!/bin/bash
cd "$(dirname "$0")"
F="${1:-}"
if [ -z "$F" ] || [ ! -d "faculties/$F" ]; then
  echo "İstifadə: ./run.sh <fakültə> [--demo]"
  echo "Fakültələr: $(ls faculties | tr '\n' ' ')"
  exit 1
fi
shift
case "$F" in
  ktf) PORT=8770 ;;
  ef) PORT=8771 ;;
  bif) PORT=8772 ;;
  rtf) PORT=8773 ;;
  smf) PORT=8774 ;;
  *) PORT=8780 ;;
esac
KTF_HOME="$PWD/faculties/$F" KTF_RES="$PWD" exec python3 scopus_monitor.py --serve --port "$PORT" "$@"
