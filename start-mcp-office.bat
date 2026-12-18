@echo off
rem SPDX-License-Identifier: GPL-3.0-or-later
rem Copyright (C) 2026 maxlinux2000
rem Arranca el servidor en primer plano (lo lanza KASAII; sirve tambien a mano).
rem El proceso no se separa: KASAII lo vigila y lo para.
cd /d "%~dp0"
if not exist ".venv\Scripts\python.exe" (
  if /i "%KASAII_LANG:~0,2%"=="es" echo ERROR: falta .venv; ejecuta install.bat 1>&2
  if /i "%KASAII_LANG:~0,2%"=="fr" echo ERREUR : .venv est absent ; lancez install.bat 1>&2
  if /i "%KASAII_LANG:~0,2%"=="it" echo ERRORE: manca .venv; esegui install.bat 1>&2
  if /i not "%KASAII_LANG:~0,2%"=="es" if /i not "%KASAII_LANG:~0,2%"=="fr" if /i not "%KASAII_LANG:~0,2%"=="it" echo ERROR: .venv is missing; run install.bat 1>&2
  exit /b 1
)
set "PYTHONUNBUFFERED=1"
".venv\Scripts\python.exe" -X utf8 src\server.py %*
