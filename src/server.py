#!/usr/bin/env python3
# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 maxlinux2000
"""
server.py
Servidor MCP (MCPServer, mcp SDK >= 2.x) con transporte streamable-http para mcp-office.
Expone herramientas para crear documentos de texto y hojas de cálculo.

Seguridad:
  * Escucha solo en 127.0.0.1 (el SDK además rechaza Host/Origin ajenos).
  * Autenticación Bearer OPCIONAL: define MCP_OFFICE_TOKEN y todas las peticiones
    deberán llevar `Authorization: Bearer <token>`.
"""

from __future__ import annotations

import hmac
import logging
import os
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Literal, Optional, Union

# Asegurar que src/ esté en el path
SRC_DIR = Path(__file__).resolve().parent
if str(SRC_DIR) not in sys.path:
    sys.path.insert(0, str(SRC_DIR))

import time

import uvicorn
from starlette.requests import Request
from starlette.responses import FileResponse, PlainTextResponse
from mcp.server.mcpserver import Context, MCPServer
from mcp.types import ToolAnnotations
from pydantic import Field

from common import (
    DOWNLOAD_ICON_SVG, MIME, OUTPUT_DIR, adquirir_instancia_unica, configurar_descargas, configurar_utf8,
    ensure_output_dir, limpiar_restos,
    file_url, firma_descarga, url_descarga,
)
from i18n import idioma_de_cabeceras, idioma_de_contexto, t, usar_idioma
from port_manager import ENV_TOKEN, HOST, load_existing_port, reservar_puerto_y_guardar_config
from sheet_writer import crear_hoja_calculo
from word_writer import Seccion, crear_documento_texto

log = logging.getLogger("mcp-office")

# ---------------------------------------------------------------------------
# Servidor MCP
# ---------------------------------------------------------------------------
mcp = MCPServer(
    "mcp-office",
    instructions=(
        "Servidor MCP para generar documentos de Microsoft Office (.docx, .xlsx) "
        "y LibreOffice (.odt, .ods) de forma 100% offline. "
        f"Los archivos se guardan en {OUTPUT_DIR}/ (carpeta privada del usuario). "
        f"Cuando generes un documento, presenta al usuario la URL file://{OUTPUT_DIR}/... "
        "junto con el icono de descarga incluido en la respuesta. "
        "Para que el usuario descargue el archivo, muestra el 'enlace_markdown' de cada archivo "
        "(o 'boton_html' si el cliente renderiza HTML); la URL file:// suele estar bloqueada por los navegadores. "
        "Si el nombre ya existe, se crea una copia numerada (informe_1.docx) salvo que "
        "pases sobrescribir=true. Revisa el campo 'avisos' de la respuesta. "
        "Usa las herramientas siempre que el usuario pida un informe, carta, contrato, "
        "tabla o presupuesto descargable."
    ),
)

FormatTexto = Literal["docx", "odt", "ambos"]
FormatHoja = Literal["xlsx", "ods", "ambos"]
CellValue = Union[bool, int, float, str, None]

_ESCRIBE = ToolAnnotations(readOnlyHint=False, destructiveHint=False, idempotentHint=False, openWorldHint=False)
_LEE = ToolAnnotations(readOnlyHint=True, openWorldHint=False)


@mcp.tool(annotations=_ESCRIBE)
def crear_documento_texto_tool(
    ctx: Context,
    titulo: str = Field(description="Título principal del documento"),
    secciones: List[Seccion] = Field(
        description=(
            "Lista de secciones. Cada sección es un objeto con 'subtitulo' (str) y "
            "'contenido' (str; separa párrafos con una línea en blanco). Ejemplo: "
            '[{"subtitulo": "Introducción", "contenido": "Texto aquí..."}]'
        )
    ),
    nombre_archivo: str = Field(
        description="Nombre base del archivo (sin extensión). Se sanitiza automáticamente."
    ),
    formato: FormatTexto = Field(default="docx", description='Formato de salida: "docx", "odt" o "ambos"'),
    sobrescribir: bool = Field(
        default=False,
        description="Si es true reemplaza un archivo existente con el mismo nombre; si es false crea nombre_1, nombre_2...",
    ),
) -> Dict[str, Any]:
    """
    Crea un documento de texto (.docx y/o .odt) de forma offline.

    La respuesta incluye, por formato: path, url (file://...) y nombre, además de
    download_icon (SVG, una sola vez) y 'avisos' si algo se ajustó.
    Presenta la URL file:// y el icono al usuario para que pueda abrir el documento.
    """
    with usar_idioma(idioma_de_contexto(ctx)):  # idioma de ESTA llamada (X-Kasaii-Lang / Accept-Language)
        return crear_documento_texto(
            titulo=titulo,
            secciones=secciones,
            nombre_archivo=nombre_archivo,
            formato=formato,
            sobrescribir=sobrescribir,
        )


@mcp.tool(annotations=_ESCRIBE)
def crear_hoja_calculo_tool(
    ctx: Context,
    nombre_hoja: str = Field(default="", description="Nombre de la pestaña/hoja (máx. 31 caracteres; vacío = «Hoja1»)"),
    columnas: List[Union[str, int, float]] = Field(
        description="Nombres de las columnas (cabecera). Ejemplo: ['Producto', 'Cantidad', 'Precio']"
    ),
    filas: List[List[CellValue]] = Field(
        description=(
            "Filas de datos. Cada fila es una lista de valores (str, número, bool, null) "
            "o fórmulas en sintaxis Excel con comas, p. ej. '=SUM(B2:B10)' o '=IF(A2>5,\"sí\",\"no\")'. "
            "Ejemplo: [['Manzanas', 10, 1.5], ['Naranjas', 5, 2.0]]. La fila 1 es la cabecera; "
            "los datos empiezan en la fila 2."
        )
    ),
    nombre_archivo: str = Field(
        description="Nombre base del archivo (sin extensión). Se sanitiza automáticamente."
    ),
    formato: FormatHoja = Field(default="xlsx", description='Formato de salida: "xlsx", "ods" o "ambos"'),
    sobrescribir: bool = Field(
        default=False,
        description="Si es true reemplaza un archivo existente con el mismo nombre; si es false crea nombre_1, nombre_2...",
    ),
) -> Dict[str, Any]:
    """
    Crea una hoja de cálculo (.xlsx y/o .ods) de forma offline.

    Soporta fórmulas (se traducen automáticamente a .ods). Las fórmulas inválidas o
    peligrosas (WEBSERVICE, DDE, referencias externas...) se guardan como texto y se
    notifican en 'avisos'. La respuesta incluye path, url file:// y download_icon (SVG).
    """
    with usar_idioma(idioma_de_contexto(ctx)):
        return crear_hoja_calculo(
            nombre_hoja=nombre_hoja,
            columnas=columnas,
            filas=filas,
            nombre_archivo=nombre_archivo,
            formato=formato,
            sobrescribir=sobrescribir,
        )


@mcp.tool(annotations=_LEE)
def listar_documentos_generados(
    ctx: Context,
    limite: int = Field(default=100, ge=1, le=1000, description="Máximo de archivos a devolver (los más recientes primero)"),
) -> Dict[str, Any]:
    """
    Lista los archivos generados que existen en el directorio de salida, del más
    reciente al más antiguo. Útil para saber qué ya existe antes de crear otro.
    """
    with usar_idioma(idioma_de_contexto(ctx)):
        return _listar(limite)


def _listar(limite: int) -> Dict[str, Any]:
    try:
        ensure_output_dir()
        candidatos = [
            f for f in OUTPUT_DIR.iterdir()
            if not f.name.startswith(".")
            and not f.is_symlink()
            and f.is_file()
            and f.stat().st_size > 0  # una reserva vacía es un guardado en curso
            and f.suffix.lower() in {".docx", ".odt", ".xlsx", ".ods"}
        ]
        candidatos.sort(key=lambda f: f.stat().st_mtime, reverse=True)
        archivos = []
        for f in candidatos[:limite]:
            d: Dict[str, Any] = {
                "nombre": f.name,
                "path": str(f),
                "url": file_url(f),
                "tamaño_bytes": f.stat().st_size,
                "modificado": datetime.fromtimestamp(f.stat().st_mtime).isoformat(timespec="seconds"),
            }
            dl = url_descarga(f.name)
            if dl:
                d["descarga_url"] = dl
                d["enlace_markdown"] = f"[{t('⬇ Descargar {nombre}', nombre=f.name)}]({dl})"
            archivos.append(d)
        return {
            "ok": True,
            "directorio": str(OUTPUT_DIR),
            "archivos": archivos,
            "total": len(candidatos),
            "download_icon": DOWNLOAD_ICON_SVG,
        }
    except Exception as e:
        return {"ok": False, "directorio": str(OUTPUT_DIR), "archivos": [], "total": 0, "error": str(e)}


# ---------------------------------------------------------------------------
# Autenticación Bearer opcional (ASGI puro: no rompe el streaming SSE)
# ---------------------------------------------------------------------------
class BearerAuthMiddleware:
    def __init__(self, app: Any, token: str) -> None:
        self.app = app
        self.token = token.encode()

    async def __call__(self, scope: Dict[str, Any], receive: Any, send: Any) -> None:
        if scope["type"] == "http":
            if scope.get("path", "").startswith("/files/"):  # protegido por firma, no por cabecera
                await self.app(scope, receive, send)
                return
            cabeceras = dict(scope.get("headers") or [])
            recibido = cabeceras.get(b"authorization", b"")
            ok = recibido[:7].lower() == b"bearer " and hmac.compare_digest(recibido[7:].strip(), self.token)
            if not ok:
                cuerpo = b'{"error":"unauthorized"}'
                await send({"type": "http.response.start", "status": 401, "headers": [
                    (b"content-type", b"application/json"),
                    (b"www-authenticate", b"Bearer"),
                    (b"content-length", str(len(cuerpo)).encode()),
                ]})
                await send({"type": "http.response.body", "body": cuerpo})
                return
        await self.app(scope, receive, send)


# ---------------------------------------------------------------------------
# Descarga de archivos: GET /files/<nombre>
# ---------------------------------------------------------------------------
_HOSTS_OK = {"127.0.0.1", "localhost"}


def _nombre_valido(nombre: str) -> Optional[Path]:
    """Solo archivos regulares con extensión permitida, directamente dentro de OUTPUT_DIR."""
    if nombre != Path(nombre).name or nombre.startswith(".") or Path(nombre).suffix.lower() not in MIME:
        return None
    ruta = OUTPUT_DIR / nombre
    if ruta.is_symlink() or not ruta.is_file():
        return None
    return ruta


async def descargar(request: Request) -> Any:
    lang = idioma_de_cabeceras(request.headers)
    host = request.headers.get("host", "").rsplit(":", 1)[0].strip("[]")
    if host not in _HOSTS_OK:  # protección anti DNS-rebinding
        return PlainTextResponse(t("Host no permitido", lang), status_code=421)
    nombre = request.path_params["nombre"]
    token = os.environ.get(ENV_TOKEN)
    if token:
        try:
            exp = int(request.query_params.get("exp", "0"))
        except ValueError:
            exp = 0
        sig = request.query_params.get("sig", "")
        if exp < time.time() or not hmac.compare_digest(sig, firma_descarga(nombre, exp, token)):
            return PlainTextResponse(t("Enlace inválido o caducado", lang), status_code=403)
    ruta = _nombre_valido(nombre)
    if ruta is None:
        return PlainTextResponse(t("No encontrado", lang), status_code=404)
    return FileResponse(
        ruta, media_type=MIME[ruta.suffix.lower()], filename=ruta.name,  # Content-Disposition: attachment
        headers={"X-Content-Type-Options": "nosniff", "Cache-Control": "no-store"},
    )


def main() -> None:
    configurar_utf8()  # antes de cualquier print/logging
    logging.basicConfig(level=logging.INFO, stream=sys.stderr, format="[%(name)s] %(levelname)s %(message)s")
    token: Optional[str] = os.environ.get(ENV_TOKEN) or None

    # Una sola instancia: si arrancas dos veces a mano, la segunda sale con un error claro.
    if not adquirir_instancia_unica():
        previo = load_existing_port()
        if previo:
            msg = t("ERROR: ya hay otra instancia de mcp-office en marcha en esta carpeta (escucha en {url}). "
                    "Párala antes de arrancar otra (KASAII: `kasaii mcp stop office`).", url=f"http://{HOST}:{previo}/mcp")
        else:
            msg = t("ERROR: ya hay otra instancia de mcp-office en marcha en esta carpeta. "
                    "Párala antes de arrancar otra (KASAII: `kasaii mcp stop office`).")
        print(msg, file=sys.stderr, flush=True)
        sys.exit(1)
    ensure_output_dir()
    restos = limpiar_restos()  # temporales/reservas de una parada brusca anterior
    if restos:
        print("[mcp-office] " + t("Limpiados {n} resto(s) de una ejecución anterior.", n=restos), flush=True)

    # El socket ya viene enlazado: sin carrera entre "puerto libre" y arranque.
    sock = reservar_puerto_y_guardar_config(auth_bearer=bool(token))
    port = sock.getsockname()[1]

    configurar_descargas(f"http://{HOST}:{port}", token)
    app = mcp.streamable_http_app(host=HOST)
    app.add_route("/files/{nombre}", descargar, methods=["GET"])
    if token:
        app = BearerAuthMiddleware(app, token)

    print("[mcp-office] " + t("Dirección: {url}", url=f"http://{HOST}:{port}/mcp"), flush=True)
    print("[mcp-office] " + t("Carpeta de salida: {ruta}", ruta=OUTPUT_DIR), flush=True)
    print("[mcp-office] " + (t("Autenticación Bearer: activada") if token
                             else t("Autenticación Bearer: desactivada (define {variable} para activarla)", variable=ENV_TOKEN)), flush=True)

    # timeout_graceful_shutdown: tras SIGTERM no espera indefinidamente a conexiones abiertas
    # (KASAII pasa a SIGKILL a los 15 s).
    server = uvicorn.Server(uvicorn.Config(app, log_level="info", timeout_graceful_shutdown=5))
    server.run(sockets=[sock])


if __name__ == "__main__":
    main()
