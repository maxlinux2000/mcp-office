#!/bin/sh
# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 maxlinux2000
# start-mcp-office.sh: arranca el servidor en primer plano (lo lanza KASAII; sirve también a mano).
# El proceso no se separa: KASAII lo vigila y lo para.
cd "$(dirname "$0")" || exit 1
if [ ! -x ./.venv/bin/python ]; then
  case "${KASAII_LANG:-en}" in
    es*) echo "ERROR: falta .venv; ejecuta install.sh" >&2 ;;
    fr*) echo "ERREUR : .venv est absent ; lancez install.sh" >&2 ;;
    it*) echo "ERRORE: manca .venv; esegui install.sh" >&2 ;;
    *)   echo "ERROR: .venv is missing; run install.sh" >&2 ;;
  esac
  exit 1
fi
PYTHONUNBUFFERED=1
export PYTHONUNBUFFERED
exec ./.venv/bin/python -X utf8 src/server.py "$@"
