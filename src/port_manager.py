#!/usr/bin/env python3
# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 maxlinux2000
"""
port_manager.py
Reserva de puerto libre y gestión de mcp.json para mcp-office.

Funciona igual en Linux, macOS y Windows.

Mejoras respecto a la versión anterior:
  * El socket se enlaza (bind+listen) AQUÍ y se entrega ya abierto a uvicorn,
    eliminando la carrera "comprobar que está libre → alguien lo ocupa → fallo".
  * Rango por defecto 10001–32767 (por debajo del rango efímero de Linux,
    32768–60999, para no chocar con conexiones salientes).
  * Rutas basadas en Path.home() / variables de entorno (sin "/root" rígido).
  * mcp.json con permisos 0600 y escritura atómica.
"""

from __future__ import annotations

import json
import os
import random
import re
import socket
import time
from pathlib import Path
from typing import Any, Dict, Optional

from common import OUTPUT_DIR, PROJECT_ROOT, ensure_output_dir
from i18n import t, texto_por_idioma

# PROJECT_ROOT (la carpeta del servidor) vive en common.py
MCP_JSON_PATH = PROJECT_ROOT / "mcp.json"

HOST = "127.0.0.1"
ICONO = "📄"  # emoji de la pestaña y del catálogo (clave "icon" de mcp.json)
PORT_MIN = 10001
PORT_MAX = int(os.environ.get("MCP_OFFICE_PORT_MAX", "32767"))
ENV_TOKEN = "MCP_OFFICE_TOKEN"

SYSTEM_INSTRUCTIONS = (
    "Tienes acceso a la herramienta 'office' para crear documentos de texto "
    "(.docx, .odt) y hojas de cálculo (.xlsx, .ods). "
    f"Los archivos se guardan en {OUTPUT_DIR}/ (carpeta privada del usuario). "
    "Cuando generes un documento, muestra al usuario el 'enlace_markdown' de cada archivo "
    "(o 'boton_html' si el cliente renderiza HTML) para que pueda descargarlo. "
    "Si el nombre ya existe se crea una copia numerada (informe_1.docx) salvo que "
    "pidas sobrescribir. "
    "Usa esta herramienta siempre que el usuario pida redactar un informe, carta, "
    "contrato, tabla de datos o presupuesto descargable."
)


# ---------------------------------------------------------------------------
# Puerto
# ---------------------------------------------------------------------------
def _bind(host: str, port: int) -> Optional[socket.socket]:
    """Intenta enlazar y escuchar en host:port. Devuelve el socket o None."""
    sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
    try:
        if os.name == "nt":
            # En Windows SO_REUSEADDR SÍ permite que dos procesos escuchen en el mismo
            # puerto (¡rompería la detección de "puerto libre"!). Se pide uso exclusivo.
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_EXCLUSIVEADDRUSE, 1)
        else:
            # Linux/macOS: SO_REUSEADDR evita fallos por TIME_WAIT tras un reinicio y
            # NO permite compartir un puerto con otro proceso que esté escuchando.
            sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        sock.bind((host, port))
        sock.listen(128)
        sock.set_inheritable(True)
        return sock
    except OSError:
        sock.close()
        return None


def is_port_free(host: str, port: int) -> bool:
    """Comprueba (a título informativo) si un puerto está libre."""
    s = _bind(host, port)
    if s is None:
        return False
    s.close()
    return True


def abrir_socket_libre(
    host: str = HOST,
    start: int = PORT_MIN,
    end: int = PORT_MAX,
    preferred: Optional[int] = None,
) -> socket.socket:
    """
    Devuelve un socket YA enlazado y escuchando en un puerto libre.
    Prueba primero `preferred` (el puerto de la ejecución anterior, para que los
    clientes configurados sigan funcionando); si no, escanea en orden aleatorio.
    """
    if preferred is not None and start <= preferred <= end:
        sock = _bind(host, preferred)
        if sock:
            return sock

    candidatos = list(range(start, end + 1))
    random.shuffle(candidatos)
    for port in candidatos:
        sock = _bind(host, port)
        if sock:
            return sock
    raise RuntimeError(t("No se encontró ningún puerto libre entre {inicio} y {fin}", inicio=start, fin=end))


def _leer_mcp_json() -> Dict[str, Any]:
    """mcp.json actual como dict (vacío si no existe o está corrupto). Tolera BOM."""
    try:
        data = json.loads(MCP_JSON_PATH.read_text(encoding="utf-8-sig"))
    except (FileNotFoundError, json.JSONDecodeError, OSError, UnicodeDecodeError):
        return {}
    return data if isinstance(data, dict) else {}


def load_existing_port() -> Optional[int]:
    """Lee el puerto de la ejecución anterior desde mcp.json ('port' o, si no, la 'url')."""
    data = _leer_mcp_json()
    candidatos = [data.get("port")]
    url = data.get("url")
    if isinstance(url, str):
        m = re.match(r"^https?://[^/:]+:(\d+)(?:/|$)", url)
        if m:
            candidatos.append(int(m.group(1)))
    for port in candidatos:
        if isinstance(port, int) and not isinstance(port, bool) and PORT_MIN <= port <= 65535:
            return port
    return None


# ---------------------------------------------------------------------------
# mcp.json
# ---------------------------------------------------------------------------
def write_mcp_json(port: int, auth_bearer: bool = False) -> Path:
    """
    Reescribe mcp.json de forma atómica (temporal + os.replace, permisos 0600).

    Contrato con KASAII: se conservan `enabled` (si el usuario lo puso a false) y
    cualquier clave que este servidor no conozca; solo se actualizan las propias.
    """
    PROJECT_ROOT.mkdir(parents=True, exist_ok=True)
    config = _leer_mcp_json()

    config.update(
        {
            "name": "office",
            "display_name": texto_por_idioma("Office"),
            "description": texto_por_idioma(
                "Crea documentos Word, Excel y LibreOffice (.docx, .xlsx, .odt, .ods) sin conexión"
            ),
            "transport": "streamable-http",
            "host": HOST,
            "port": port,
            "path": "/mcp",
            "url": f"http://{HOST}:{port}/mcp",
            "output_dir": str(OUTPUT_DIR),
            "system_instructions": SYSTEM_INSTRUCTIONS,
        }
    )
    if not isinstance(config.get("enabled"), bool):
        config["enabled"] = True
    config.setdefault("icon", ICONO)  # el usuario puede cambiarlo: se conserva al reescribir
    if auth_bearer:
        # El token NO se guarda aquí: se lee de la variable (o de mcp-office.env).
        config["auth"] = {"type": "bearer", "token_env": ENV_TOKEN}
    else:
        config.pop("auth", None)  # KASAII solo admite "bearer"; sin token no se declara auth
    config.pop("schema", None)  # clave de versiones anteriores, sin uso

    tmp_path = MCP_JSON_PATH.with_name(f".{MCP_JSON_PATH.name}.{os.getpid()}.tmp")
    fd = os.open(tmp_path, os.O_WRONLY | os.O_CREAT | os.O_TRUNC, 0o600)
    try:
        with os.fdopen(fd, "w", encoding="utf-8", newline="\n") as fh:
            fh.write(json.dumps(config, indent=2, ensure_ascii=False) + "\n")
            fh.flush()
            os.fsync(fh.fileno())
        for i in range(5):  # Windows: KASAII o el cliente pueden tener mcp.json abierto
            try:
                os.replace(tmp_path, MCP_JSON_PATH)
                break
            except PermissionError:
                if i == 4:
                    raise
                time.sleep(0.2 * (i + 1))
    except BaseException:
        try:
            tmp_path.unlink()
        except OSError:
            pass
        raise
    return MCP_JSON_PATH


def reservar_puerto_y_guardar_config(auth_bearer: bool = False) -> socket.socket:
    """
    Punto de entrada principal:
      1. Asegura el directorio de salida (privado, propio, sin symlinks).
      2. Reserva un socket en el puerto previo (si sigue libre) o en uno nuevo.
      3. Escribe mcp.json con el puerto realmente reservado.
    Devuelve el socket abierto; el llamante debe pasárselo al servidor.
    """
    ensure_output_dir()
    sock = abrir_socket_libre(preferred=load_existing_port())
    port = sock.getsockname()[1]
    path = write_mcp_json(port, auth_bearer=auth_bearer)
    print("[port_manager] " + t("Puerto activo: {puerto}", puerto=port), flush=True)
    print("[port_manager] " + t("mcp.json escrito en: {ruta}", ruta=path), flush=True)
    return sock


if __name__ == "__main__":
    s = reservar_puerto_y_guardar_config()
    s.close()
