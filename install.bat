@echo off
rem SPDX-License-Identifier: GPL-3.0-or-later
rem Copyright (C) 2026 maxlinux2000
rem install.bat - Envoltorio para Windows. La logica esta en install.py (multiplataforma).
rem Uso: install.bat [--home RUTA] [--token] [--no-service] [-y]
rem Usa KASAII_PYTHON si KASAII lo define. No pregunta nada.
setlocal
set "PYTHONUTF8=1"
if defined KASAII_PYTHON (
  "%KASAII_PYTHON%" "%~dp0install.py" %*
  exit /b
)
where py >nul 2>nul
if not errorlevel 1 (
  py -3 "%~dp0install.py" %*
  exit /b
)
where python >nul 2>nul
if not errorlevel 1 (
  python "%~dp0install.py" %*
  exit /b
)
if /i "%KASAII_LANG:~0,2%"=="es" echo ERROR: no se encontro Python en el PATH. Instalalo desde python.org 1>&2
if /i "%KASAII_LANG:~0,2%"=="fr" echo ERREUR : Python est introuvable dans le PATH. Installez-le depuis python.org 1>&2
if /i "%KASAII_LANG:~0,2%"=="it" echo ERRORE: Python non trovato nel PATH. Installalo da python.org 1>&2
if /i not "%KASAII_LANG:~0,2%"=="es" if /i not "%KASAII_LANG:~0,2%"=="fr" if /i not "%KASAII_LANG:~0,2%"=="it" echo ERROR: Python was not found in PATH. Install it from python.org 1>&2
exit /b 1
