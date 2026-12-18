# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 maxlinux2000
# install.ps1 - Instalador para Windows (PowerShell 5.1+). La logica esta en install.py.
# Uso: powershell -ExecutionPolicy Bypass -File install.ps1 -Target <carpeta> -NoService [-Yes] [-Token]
# No pide permisos de administrador y no pregunta nada. Usa KASAII_PYTHON si KASAII lo define.
param(
    [string]$Target = "",
    [switch]$NoService,
    [switch]$Service,
    [switch]$Token,
    [switch]$Yes,
    [switch]$Uninstall
)
$ErrorActionPreference = "Stop"
$env:PYTHONUTF8 = "1"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path

function Say-Error([string]$es, [string]$en, [string]$fr, [string]$it) {
    $lang = "en"
    if ($env:KASAII_LANG) { $lang = $env:KASAII_LANG.Substring(0, [Math]::Min(2, $env:KASAII_LANG.Length)).ToLower() }
    $msg = switch ($lang) { "es" { $es } "fr" { $fr } "it" { $it } default { $en } }
    [Console]::Error.WriteLine($msg)
}

$py = $null
if ($env:KASAII_PYTHON -and (Test-Path -LiteralPath $env:KASAII_PYTHON)) {
    $py = @($env:KASAII_PYTHON)
} elseif (Get-Command py -ErrorAction SilentlyContinue) {
    $py = @("py", "-3")
} elseif (Get-Command python -ErrorAction SilentlyContinue) {
    $py = @("python")
}
if (-not $py) {
    Say-Error "ERROR: no se encontro Python en el PATH. Instalalo desde python.org" `
              "ERROR: Python was not found in PATH. Install it from python.org" `
              "ERREUR : Python est introuvable dans le PATH. Installez-le depuis python.org" `
              "ERRORE: Python non trovato nel PATH. Installalo da python.org"
    exit 1
}

$argsList = @("-X", "utf8", (Join-Path $here "install.py"))
if ($Target)    { $argsList += @("--home", $Target) }
if ($NoService) { $argsList += "--no-service" }
if ($Service)   { $argsList += "--service" }
if ($Token)     { $argsList += "--token" }
if ($Yes)       { $argsList += "--yes" }
if ($Uninstall) { $argsList += "--uninstall" }

$exe = $py[0]
$pre = @()
if ($py.Count -gt 1) { $pre = $py[1..($py.Count - 1)] }
& $exe @pre @argsList
exit $LASTEXITCODE
