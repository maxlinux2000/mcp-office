#!/usr/bin/env python3
# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 maxlinux2000
"""
install.py - Instalador multiplataforma de mcp-office (Debian y derivadas, otros Linux, macOS, Windows).

Deja el servidor listo para que lo arranque KASAII, pero NO lo arranca ni registra ningún servicio
(contrato de servidores MCP de KASAII). Solo usa la biblioteca estándar. Pasos:

  1. comprueba Python >= 3.10 y el módulo venv
  2. copia el código y los dos lanzadores a <IA_DIR>/MCP/office   (por defecto ~/IA/MCP/office)
  3. crea .venv e instala requirements.txt
  4. verifica que el servidor importa
  5. escribe mcp-office.env (token y ajustes) en esa carpeta
  6. migra: para y elimina los servicios creados por versiones anteriores
     (systemd / launchd / tarea programada / script de Inicio) y rescata sus ajustes al .env

Opciones:
  --home RUTA     carpeta de instalación (por defecto $KASAII_TARGET o <IA_DIR>/MCP/office)
  --token         genera un token Bearer en mcp-office.env (si ya hay uno, se conserva)
  --service       registra además un servicio de arranque (solo para usar sin KASAII)
  --no-service    se acepta por compatibilidad; no hace nada
  --uninstall     para y quita servicios y borra la carpeta (pide --yes si hay documentos)
  -y, --yes       modo no interactivo (el instalador nunca pregunta); al desinstalar, sin confirmación
"""

from __future__ import annotations

import argparse
import os
import plistlib
import re
import secrets
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Dict, List, Optional

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE / "src"))
from i18n import t  # noqa: E402  (mensajes en es/en/fr/it según KASAII_LANG; sin definir: inglés)

IS_WIN = os.name == "nt"
IS_MAC = sys.platform == "darwin"

NOMBRE = "office"  # nombre de la carpeta = identificador del servidor en KASAII
TASK_NAME = "mcp-office"
SERVICE_NAME = "mcp-office.service"
LAUNCHD_LABEL = "com.mcp-office.server"
ENV_NAME = "mcp-office.env"
FUENTES = ("common.py", "i18n.py", "markdown_lite.py", "port_manager.py", "word_writer.py", "sheet_writer.py", "server.py")
EXTRAS = ("requirements.txt", "README.md", "README.en.md", "README.fr.md", "README.it.md", "LICENSE",
          "THIRD_PARTY.md", "kasaii.json", ".gitattributes",
          "start-mcp-office.sh", "start-mcp-office.bat", "install.py", "install.sh", "install.bat", "install.ps1")
CARPETAS = ("i18n", "assets", "docs", "scripts", "tests")  # se copian enteras (sin __pycache__)
# Ajustes de versiones anteriores que NO se trasladan al .env
AJUSTES_IGNORADOS = {"MCP_OFFICE_HOME"}


def log(msg: str = "") -> None:
    print(msg, flush=True)


# ---------------------------------------------------------------------------
# Rutas
# ---------------------------------------------------------------------------
def ia_dir() -> Path:
    return Path(os.environ.get("IA_DIR") or (Path.home() / "IA")).expanduser()


def raiz_por_defecto() -> Path:
    """Destino: KASAII_TARGET (lo fija KASAII al instalar desde la tienda) o <IA_DIR>/MCP/office."""
    objetivo = os.environ.get("KASAII_TARGET")
    return Path(objetivo).expanduser() if objetivo else ia_dir() / "MCP" / NOMBRE


def python_para_venv() -> str:
    """El Python con el que se crea .venv: KASAII_PYTHON si KASAII lo indica; si no, el que ejecuta esto."""
    indicado = os.environ.get("KASAII_PYTHON")
    if indicado and Path(indicado).expanduser().exists():
        return str(Path(indicado).expanduser())
    return sys.executable


def venv_python(root: Path, gui: bool = False) -> Path:
    if IS_WIN:
        return root / ".venv" / "Scripts" / ("pythonw.exe" if gui else "python.exe")
    return root / ".venv" / "bin" / "python"


# ---------------------------------------------------------------------------
# Fichero .env (CLAVE=valor, UTF-8). Puro: se prueba en cualquier sistema.
# ---------------------------------------------------------------------------
def parse_env(texto: str) -> Dict[str, str]:
    res: Dict[str, str] = {}
    for linea in texto.lstrip("﻿").splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#") or "=" not in linea:
            continue
        k, _, v = linea.partition("=")
        res[k.strip()] = v.strip().strip("\"'")
    return res


def leer_env(ruta: Path) -> Dict[str, str]:
    try:
        return parse_env(ruta.read_text(encoding="utf-8-sig"))
    except (OSError, UnicodeDecodeError):
        return {}


def escribir_env(ruta: Path, nuevos: Dict[str, str], sobrescribir: bool = False) -> List[str]:
    """
    Añade/actualiza claves conservando comentarios y el resto de líneas.
    Una clave que ya existe solo se cambia con sobrescribir=True (así reinstalar
    no regenera el token). Devuelve las claves escritas. Permisos 0600.
    """
    try:
        lineas = ruta.read_text(encoding="utf-8-sig").splitlines()
    except (OSError, UnicodeDecodeError):
        lineas = []
    existentes = parse_env("\n".join(lineas))
    escritas: List[str] = []
    for k, v in nuevos.items():
        if k in existentes and not sobrescribir:
            continue
        nueva = f"{k}={v}"
        for i, l in enumerate(lineas):
            if l.strip() and not l.lstrip().startswith("#") and l.partition("=")[0].strip() == k:
                lineas[i] = nueva
                break
        else:
            lineas.append(nueva)
        escritas.append(k)
    if escritas:
        ruta.parent.mkdir(parents=True, exist_ok=True)
        fd = os.open(ruta, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
            fh.write("\n".join(lineas) + "\n")
        try:
            os.chmod(ruta, 0o600)
        except OSError:
            pass
    return escritas


def _es_salida_por_defecto_antigua(valor: str) -> bool:
    """La salida por defecto de versiones anteriores (carpeta temporal) no se traslada."""
    antiguos = {"/tmp/mcp-office", str(Path(tempfile.gettempdir()) / "mcp-office")}
    return valor.rstrip("/\\") in antiguos


def filtrar_ajustes(ajustes: Dict[str, str]) -> Dict[str, str]:
    res = {}
    for k, v in ajustes.items():
        if not k.startswith("MCP_OFFICE_") or k in AJUSTES_IGNORADOS or not v:
            continue
        if k == "MCP_OFFICE_OUTPUT_DIR" and _es_salida_por_defecto_antigua(v):
            continue
        res[k] = v
    return res


# ---------------------------------------------------------------------------
# Generadores de servicio opcional (--service). Puros: se prueban en cualquier sistema.
# ---------------------------------------------------------------------------
def unidad_systemd(root: Path, py: Path) -> str:
    return (
        "[Unit]\n"
        "Description=MCP Office - Generador de documentos Office/LibreOffice\n"
        f"Documentation=file://{root}/README.md\n"
        "StartLimitIntervalSec=60\nStartLimitBurst=5\n\n"
        "[Service]\nType=simple\n"
        f"WorkingDirectory={root}\n"
        "Environment=PYTHONUNBUFFERED=1\n"
        f"ExecStart={py} -X utf8 {root / 'src' / 'server.py'}\n"
        "Restart=on-failure\nRestartSec=5\nUMask=0077\nNoNewPrivileges=yes\n\n"
        "[Install]\nWantedBy=default.target\n"
    )


def plist_launchd(root: Path, py: Path, log_file: Path) -> bytes:
    return plistlib.dumps(
        {
            "Label": LAUNCHD_LABEL,
            "ProgramArguments": [str(py), "-X", "utf8", str(root / "src" / "server.py")],
            "WorkingDirectory": str(root),
            "EnvironmentVariables": {"PYTHONUNBUFFERED": "1"},
            "RunAtLoad": True,
            "KeepAlive": {"SuccessfulExit": False},
            "ProcessType": "Background",
            "StandardOutPath": str(log_file),
            "StandardErrorPath": str(log_file),
        }
    )


def comando_schtasks(root: Path, pyw: Path) -> List[str]:
    tr = f'"{pyw}" -X utf8 "{root / "src" / "server.py"}"'
    return ["schtasks", "/Create", "/TN", TASK_NAME, "/SC", "ONLOGON", "/TR", tr, "/RL", "LIMITED", "/F"]


def vbs_inicio(root: Path, pyw: Path) -> str:
    """Script oculto para la carpeta Inicio de Windows (fallback sin schtasks)."""
    return (
        'CreateObject("Wscript.Shell").Run '
        f'"""{pyw}"" -X utf8 ""{root / "src" / "server.py"}""", 0, False\r\n'
    )


def ajustes_de_unidad(texto: str) -> Dict[str, str]:
    """Extrae MCP_OFFICE_* de `Environment=` y de los `EnvironmentFile=` de una unidad systemd."""
    res: Dict[str, str] = {}
    for linea in texto.splitlines():
        linea = linea.strip()
        if linea.startswith("Environment="):
            for par in re.findall(r'"([^"]+)"|(\S+)', linea[len("Environment="):]):
                kv = par[0] or par[1]
                if "=" in kv:
                    k, _, v = kv.partition("=")
                    res[k.strip()] = v.strip().strip("\"'")
        elif linea.startswith("EnvironmentFile="):
            ruta = Path(linea[len("EnvironmentFile="):].lstrip("-").strip())
            res.update(leer_env(ruta))
    return res


# ---------------------------------------------------------------------------
# Ejecución de comandos
# ---------------------------------------------------------------------------
def ejecutar(cmd: List[str], **kw) -> subprocess.CompletedProcess:
    try:
        return subprocess.run(cmd, check=False, text=True, encoding="utf-8", errors="replace", **kw)
    except OSError as e:  # el programa no existe
        return subprocess.CompletedProcess(cmd, 127, "", str(e))


# ---------------------------------------------------------------------------
# Migración: quitar servicios de versiones anteriores
# ---------------------------------------------------------------------------
def quitar_servicio_linux() -> Dict[str, str]:
    """Para y borra la unidad systemd de usuario. Devuelve los ajustes que tenía."""
    ajustes: Dict[str, str] = {}
    unidad = Path.home() / ".config" / "systemd" / "user" / SERVICE_NAME
    viejo_env = Path.home() / ".config" / "mcp-office.env"
    if unidad.is_file():
        try:
            ajustes.update(ajustes_de_unidad(unidad.read_text(encoding="utf-8")))
        except (OSError, UnicodeDecodeError):
            pass
        if shutil.which("systemctl"):
            ejecutar(["systemctl", "--user", "disable", "--now", SERVICE_NAME], capture_output=True)
        unidad.unlink()
        if shutil.which("systemctl"):
            ejecutar(["systemctl", "--user", "daemon-reload"], capture_output=True)
        log("      " + t("Servicio antiguo eliminado: {ruta}", ruta=unidad))
    if viejo_env.is_file():
        ajustes.update(leer_env(viejo_env))
    return ajustes


def archivar_env_antiguo() -> None:
    """
    Tras volcar sus ajustes al .env de la carpeta, ~/.config/mcp-office.env se renombra
    (no se borra) para que no se vuelva a leer: solo vale el .env de la carpeta del servidor.
    """
    viejo = Path.home() / ".config" / "mcp-office.env"
    if viejo.is_file():
        destino = viejo.with_name(viejo.name + ".migrado")
        os.replace(viejo, destino)
        log("      " + t("{viejo} ya no se usa (renombrado a {nuevo}); vale el .env de la carpeta.", viejo=viejo, nuevo=destino.name))


def quitar_servicio_macos() -> Dict[str, str]:
    ajustes: Dict[str, str] = {}
    plist = Path.home() / "Library" / "LaunchAgents" / f"{LAUNCHD_LABEL}.plist"
    if plist.is_file():
        try:
            ajustes.update(plistlib.loads(plist.read_bytes()).get("EnvironmentVariables", {}))
        except Exception:
            pass
        r = ejecutar(["launchctl", "bootout", f"gui/{os.getuid()}/{LAUNCHD_LABEL}"], capture_output=True)
        if r.returncode:  # macOS antiguo
            ejecutar(["launchctl", "unload", str(plist)], capture_output=True)
        plist.unlink()
        log("      " + t("LaunchAgent antiguo eliminado: {ruta}", ruta=plist))
    return ajustes


def quitar_servicio_windows() -> Dict[str, str]:
    existe = ejecutar(["schtasks", "/Query", "/TN", TASK_NAME], capture_output=True).returncode == 0
    if existe:
        ejecutar(["schtasks", "/End", "/TN", TASK_NAME], capture_output=True)
        ejecutar(["schtasks", "/Delete", "/TN", TASK_NAME, "/F"], capture_output=True)
        log("      " + t("Tarea programada '{nombre}' eliminada.", nombre=TASK_NAME))
    inicio = Path(os.environ.get("APPDATA", str(Path.home()))) / "Microsoft" / "Windows" / "Start Menu" / "Programs" / "Startup"
    vbs = inicio / "mcp-office.vbs"
    if vbs.is_file():
        vbs.unlink()
        log("      " + t("Script de Inicio eliminado: {ruta}", ruta=vbs))
    return {}


def quitar_servicios_antiguos() -> Dict[str, str]:
    """Devuelve los ajustes MCP_OFFICE_* que tenían los servicios quitados."""
    if IS_WIN:
        return filtrar_ajustes(quitar_servicio_windows())
    if IS_MAC:
        return filtrar_ajustes(quitar_servicio_macos())
    return filtrar_ajustes(quitar_servicio_linux())


# ---------------------------------------------------------------------------
# Pasos de instalación
# ---------------------------------------------------------------------------
def comprobar_python() -> None:
    elegido = python_para_venv()
    if elegido != sys.executable:
        r = ejecutar([elegido, "-c", "import sys; print('%d.%d' % sys.version_info[:2])"], capture_output=True)
        try:
            mayor, menor = (int(x) for x in (r.stdout or "").strip().split("."))
        except ValueError:
            sys.exit(t("ERROR: no se puede ejecutar KASAII_PYTHON ({ruta}).", ruta=elegido))
        if (mayor, menor) < (3, 10):
            sys.exit(t("ERROR: se requiere Python 3.10 o superior (detectado: {version}).", version=f"{mayor}.{menor}"))
        return
    if sys.version_info < (3, 10):
        sys.exit(t("ERROR: se requiere Python 3.10 o superior (detectado: {version}).", version=sys.version.split()[0]))
    try:
        import ensurepip  # noqa: F401
        import venv  # noqa: F401
    except ImportError:
        sys.exit(t("ERROR: falta el módulo venv (Debian/Ubuntu y derivadas: sudo apt install python3-venv)."))


def copiar_fuentes(root: Path) -> None:
    src_origen = HERE / "src"
    faltan = [f for f in FUENTES if not (src_origen / f).is_file()]
    faltan += [f"i18n/{l}.json" for l in ("en", "fr", "it") if not (HERE / "i18n" / f"{l}.json").is_file()]
    if faltan or not (HERE / "requirements.txt").is_file():
        sys.exit(t("ERROR: faltan archivos junto al instalador: {lista}", lista=", ".join(faltan or ["requirements.txt"])))
    root.mkdir(parents=True, exist_ok=True)
    if HERE.resolve() == root.resolve():
        log("      " + t("(ya estás en la carpeta de destino; no hace falta copiar)"))
        return
    (root / "src").mkdir(exist_ok=True)
    for f in FUENTES:
        shutil.copy2(src_origen / f, root / "src" / f)
    for f in EXTRAS:
        if (HERE / f).is_file():
            shutil.copy2(HERE / f, root / f)
    for carpeta in CARPETAS:
        if (HERE / carpeta).is_dir():
            shutil.copytree(HERE / carpeta, root / carpeta, dirs_exist_ok=True,
                            ignore=shutil.ignore_patterns("__pycache__"))
    if not IS_WIN:
        for f in ("start-mcp-office.sh", "install.sh", "install.py"):
            if (root / f).exists():
                (root / f).chmod(0o755)


def crear_venv_e_instalar(root: Path) -> Path:
    py = venv_python(root)
    if not py.exists():
        log("[3/6] " + t("Creando entorno virtual..."))
        if ejecutar([python_para_venv(), "-m", "venv", str(root / ".venv")]).returncode:
            sys.exit(t("ERROR: no se pudo crear el entorno virtual."))
    else:
        log("[3/6] " + t("El entorno virtual ya existe."))
    log("[4/6] " + t("Instalando dependencias..."))
    ejecutar([str(py), "-m", "pip", "install", "--upgrade", "pip", "-q"])
    if ejecutar([str(py), "-m", "pip", "install", "-r", str(root / "requirements.txt"), "-q"]).returncode:
        sys.exit(t("ERROR: falló la instalación de dependencias (¿hay conexión a internet?)."))
    return py


def verificar(root: Path, py: Path) -> None:
    log("[5/6] " + t("Verificando que el servidor importa..."))
    code = "import sys; sys.path.insert(0, sys.argv[1]); import server"
    r = ejecutar([str(py), "-X", "utf8", "-c", code, str(root / "src")], capture_output=True)
    if r.returncode:
        sys.exit(t("ERROR: el servidor no se puede importar:") + "\n" + (r.stderr or r.stdout))
    log("      " + t("Correcto."))


def configurar_env(root: Path, generar_token: bool, migrados: Dict[str, str]) -> None:
    """Escribe mcp-office.env: ajustes rescatados de servicios antiguos, salida y token."""
    ruta = root / ENV_NAME
    nuevos: Dict[str, str] = dict(migrados)
    salida = os.environ.get("MCP_OFFICE_OUTPUT_DIR")
    if salida and not _es_salida_por_defecto_antigua(salida):
        nuevos.setdefault("MCP_OFFICE_OUTPUT_DIR", salida)
    ya_tiene_token = bool(leer_env(ruta).get("MCP_OFFICE_TOKEN"))
    if generar_token and not ya_tiene_token and "MCP_OFFICE_TOKEN" not in nuevos:
        nuevos["MCP_OFFICE_TOKEN"] = secrets.token_hex(24)
    escritas = escribir_env(ruta, nuevos)
    if escritas:
        log("      " + t("{fichero}: añadido {claves} (solo legible por tu usuario).", fichero=ENV_NAME, claves=", ".join(escritas)))
    if generar_token and ya_tiene_token:
        log("      " + t("Ya había un token en {fichero}; se conserva.", fichero=ENV_NAME))
    if migrados:
        log("      " + t("Ajustes rescatados de los servicios antiguos: {claves}.", claves=", ".join(sorted(migrados))))


# ---------------------------------------------------------------------------
# Servicio opcional (--service)
# ---------------------------------------------------------------------------
def servicio_linux(root: Path, py: Path) -> None:
    d = Path.home() / ".config" / "systemd" / "user"
    d.mkdir(parents=True, exist_ok=True)
    unidad = d / SERVICE_NAME
    unidad.write_text(unidad_systemd(root, py), encoding="utf-8")
    log("      " + t("Servicio escrito en: {ruta}", ruta=unidad))
    if not shutil.which("systemctl") or ejecutar(["systemctl", "--user", "show-environment"],
                                                  capture_output=True).returncode:
        log("      " + t("AVISO: systemd de usuario no disponible; el servicio no se ha activado."))
        return
    ejecutar(["systemctl", "--user", "daemon-reload"])
    ejecutar(["systemctl", "--user", "enable", "--now", SERVICE_NAME])
    log("      " + t("Servicio habilitado e iniciado. Para arrancar sin abrir sesión: loginctl enable-linger $USER"))


def servicio_macos(root: Path, py: Path) -> None:
    agentes = Path.home() / "Library" / "LaunchAgents"
    agentes.mkdir(parents=True, exist_ok=True)
    logs = Path.home() / "Library" / "Logs"
    logs.mkdir(parents=True, exist_ok=True)
    plist = agentes / f"{LAUNCHD_LABEL}.plist"
    plist.write_bytes(plist_launchd(root, py, logs / "mcp-office.log"))
    dominio = f"gui/{os.getuid()}"
    ejecutar(["launchctl", "bootout", f"{dominio}/{LAUNCHD_LABEL}"], capture_output=True)
    r = ejecutar(["launchctl", "bootstrap", dominio, str(plist)], capture_output=True)
    if r.returncode:
        ejecutar(["launchctl", "unload", str(plist)], capture_output=True)
        r = ejecutar(["launchctl", "load", "-w", str(plist)], capture_output=True)
    log("      " + (t("LaunchAgent cargado: {ruta}", ruta=plist) if r.returncode == 0
                    else t("LaunchAgent escrito, pero no se pudo cargar: {ruta}", ruta=plist)))


def servicio_windows(root: Path) -> None:
    pyw = venv_python(root, gui=True)
    r = ejecutar(comando_schtasks(root, pyw), capture_output=True)
    if r.returncode == 0:
        ejecutar(["schtasks", "/Run", "/TN", TASK_NAME], capture_output=True)
        log("      " + t("Tarea programada '{nombre}' creada e iniciada (log: {ruta}).", nombre=TASK_NAME, ruta=root / "mcp-office.log"))
        return
    inicio = Path(os.environ.get("APPDATA", str(Path.home()))) / "Microsoft" / "Windows" / "Start Menu" / "Programs" / "Startup"
    try:
        inicio.mkdir(parents=True, exist_ok=True)
        vbs = inicio / "mcp-office.vbs"
        vbs.write_text(vbs_inicio(root, pyw), encoding="utf-16")  # wscript lee Unicode con BOM
        subprocess.Popen(["wscript", str(vbs)])
        log("      " + t("schtasks no disponible; se usó la carpeta Inicio: {ruta}", ruta=vbs))
    except OSError as e:
        log("      " + t("AVISO: no se pudo configurar el arranque automático ({error}).", error=e))


def instalar_servicio(root: Path, py: Path) -> None:
    log("      " + t("--service: registrando servicio (solo necesario fuera de KASAII)..."))
    if IS_WIN:
        servicio_windows(root)
    elif IS_MAC:
        servicio_macos(root, py)
    else:
        servicio_linux(root, py)


# ---------------------------------------------------------------------------
# Desinstalación
# ---------------------------------------------------------------------------
def _instancia_en_marcha(root: Path) -> bool:
    try:
        sys.path.insert(0, str(root / "src"))
        import common  # noqa: WPS433

        return common.hay_instancia_en_marcha(root / "mcp-office.lock")
    except Exception:
        return False


def desinstalar(root: Path, confirmado: bool) -> None:
    if not root.is_dir():
        log(t("No hay nada instalado en {ruta}.", ruta=root))
        quitar_servicios_antiguos()
        return
    if _instancia_en_marcha(root):
        sys.exit(t("ERROR: el servidor está en marcha. Páralo antes (KASAII: `kasaii mcp stop office`)."))
    salida = root / "output"
    docs = [f for f in salida.iterdir() if f.is_file()] if salida.is_dir() else []
    if docs and not confirmado:
        sys.exit(t("Se borrará {ruta} con {n} documento(s) generado(s) en output/. "
                   "Cópialos si los necesitas y repite con --yes.", ruta=root, n=len(docs)))
    quitar_servicios_antiguos()
    os.chdir(root.parent)  # Windows no borra una carpeta que es el directorio actual
    try:
        shutil.rmtree(root)
    except OSError as e:
        sys.exit(t("ERROR: no se pudo borrar {ruta}: {error}", ruta=root, error=e))
    log(t("Desinstalado: {ruta}", ruta=root))


# ---------------------------------------------------------------------------
def main() -> None:
    if hasattr(sys.stdout, "reconfigure"):
        sys.stdout.reconfigure(encoding="utf-8", errors="replace")
    ap = argparse.ArgumentParser(description=t("Instalador de mcp-office (contrato KASAII)"))
    ap.add_argument("--home", help=t("carpeta de instalación (por defecto {ruta})", ruta=raiz_por_defecto()))
    ap.add_argument("--token", action="store_true", help=t("generar un token Bearer en mcp-office.env"))
    ap.add_argument("--service", action="store_true", help=t("registrar además un servicio de arranque"))
    ap.add_argument("--no-service", action="store_true", help=t("aceptado por compatibilidad; no hace nada"))
    ap.add_argument("--uninstall", action="store_true", help=t("quitar servicios y borrar la carpeta"))
    ap.add_argument("-y", "--yes", action="store_true",
                    help=t("modo no interactivo (nunca se pregunta nada; al desinstalar, sin confirmación)"))
    a = ap.parse_args()

    root = Path(a.home).expanduser() if a.home else raiz_por_defecto()
    if a.uninstall:
        desinstalar(root, a.yes)
        return

    log("=== " + t("Instalador de mcp-office") + " ===")
    log(t("Sistema: {sistema} | Python {version}", sistema=sys.platform, version=sys.version.split()[0]) + "\n" + t("Destino: {ruta}", ruta=root) + "\n")
    comprobar_python()
    log("[1/6] " + t("Python correcto."))
    try:
        root.resolve().relative_to((ia_dir() / "MCP").resolve())
    except ValueError:
        log("      " + t("AVISO: KASAII solo busca servidores en {ruta}; fuera de esa carpeta no lo verá.", ruta=ia_dir() / "MCP"))
    log("[2/6] " + t("Copiando archivos..."))
    copiar_fuentes(root)
    py = crear_venv_e_instalar(root)
    verificar(root, py)
    log("[6/6] " + t("Migrando servicios antiguos y escribiendo la configuración..."))
    migrados = quitar_servicios_antiguos()
    configurar_env(root, a.token, migrados)
    if not IS_WIN and not IS_MAC:
        archivar_env_antiguo()
    if a.service:
        instalar_servicio(root, py)

    log("\n=== " + t("Instalación completada") + " ===")
    log(t("Carpeta: {ruta}", ruta=root))
    log(t("No se ha arrancado el servidor ni se ha registrado ningún servicio."))
    log(t("Abre KASAII o pulsa ▶ en 🧠 → Servidores MCP."))


if __name__ == "__main__":
    main()
