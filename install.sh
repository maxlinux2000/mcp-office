#!/bin/sh
# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 maxlinux2000
# install.sh - Envoltorio para Linux y macOS (sh POSIX: vale con bash 3.2 y dash).
# La logica esta en install.py. Uso: ./install.sh [--home RUTA] [--token] [--no-service] [-y]
# No pregunta nada ni usa sudo. Usa KASAII_PYTHON si KASAII lo define.
DIR=$(cd "$(dirname "$0")" && pwd) || exit 1
if [ -n "${KASAII_PYTHON:-}" ] && [ -x "$KASAII_PYTHON" ]; then
  PY=$KASAII_PYTHON
else
  PY=$(command -v python3 || command -v python || true)
fi
if [ -z "$PY" ]; then
  case "${KASAII_LANG:-en}" in
    es*) echo "ERROR: no se encontro python3." >&2 ;;
    fr*) echo "ERREUR : python3 est introuvable." >&2 ;;
    it*) echo "ERRORE: python3 non trovato." >&2 ;;
    *)   echo "ERROR: python3 was not found." >&2 ;;
  esac
  exit 1
fi
exec "$PY" -X utf8 "$DIR/install.py" "$@"
