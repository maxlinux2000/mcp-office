#!/usr/bin/env python3
# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 maxlinux2000
"""
common.py
Utilidades compartidas por mcp-office:
  - configuración (carpeta del servidor, mcp-office.env, directorio de salida, límites)
  - instancia única (bloqueo del sistema operativo) y limpieza de restos
  - creación segura del directorio de salida
  - saneado de nombres de archivo y de texto
  - reserva de rutas únicas y guardado atómico
  - construcción homogénea de respuestas
"""

from __future__ import annotations

import contextlib
import hashlib
import hmac
import os
import re
import stat
import sys
import time
import unicodedata
from pathlib import Path
from urllib.parse import quote
from typing import Any, Callable, Dict, Iterable, List, Optional

from i18n import t

# ---------------------------------------------------------------------------
# Configuración
# ---------------------------------------------------------------------------
# Carpeta del servidor = la que contiene src/. Así coincide siempre con la carpeta
# desde la que KASAII lo lanza (~/IA/MCP/office o $IA_DIR/MCP/office), sin depender
# del directorio actual ni de variables. MCP_OFFICE_HOME solo se usa en pruebas.
PROJECT_ROOT = Path(os.environ.get("MCP_OFFICE_HOME") or Path(__file__).resolve().parent.parent)
ENV_FILE = PROJECT_ROOT / "mcp-office.env"


def cargar_env_file(path: Optional[Path] = None) -> int:
    """
    Carga variables MCP_OFFICE_* desde un archivo KEY=VALUE (UTF-8, con o sin BOM).
    Sirve igual en Linux, macOS y Windows (donde no existe EnvironmentFile de systemd).
    Las variables ya definidas en el entorno tienen prioridad.
    """
    ruta = path or ENV_FILE
    try:
        texto = ruta.read_text(encoding="utf-8-sig")
    except (FileNotFoundError, OSError, UnicodeDecodeError):
        return 0
    cargadas = 0
    for linea in texto.splitlines():
        linea = linea.strip()
        if not linea or linea.startswith("#") or "=" not in linea:
            continue
        clave, _, valor = linea.partition("=")
        clave, valor = clave.strip(), valor.strip().strip("\"'")
        if clave.startswith("MCP_OFFICE_") and clave not in os.environ:
            os.environ[clave] = valor
            cargadas += 1
    return cargadas


cargar_env_file()

# Directorio de salida: dentro de la carpeta del servidor (sin estado global en /tmp).
# Cambia con MCP_OFFICE_OUTPUT_DIR en mcp-office.env.
OUTPUT_DIR = Path(os.environ.get("MCP_OFFICE_OUTPUT_DIR") or (PROJECT_ROOT / "output"))

# Límites defensivos (el SDK ya limita el cuerpo HTTP a 4 MB; esto protege
# frente a hojas/documentos desproporcionados que agotarían memoria al generar).
MAX_SECCIONES = 500
MAX_CHARS_DOCUMENTO = 2_000_000
MAX_FILAS = 50_000
MAX_COLUMNAS = 1_000
MAX_CHARS_CELDA = 32_767  # límite real de Excel por celda

# Icono SVG de descarga (diseño propio, GPL-3.0-or-later): flecha hacia abajo sobre una bandeja.
DOWNLOAD_ICON_SVG = (
    '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 24 24" fill="none" stroke="currentColor" '
    'stroke-width="2" stroke-linecap="round" stroke-linejoin="round">'
    '<path d="M12 4v10"/><path d="M8 10.5l4 4 4-4"/><path d="M5 19h14"/></svg>'
)


class DocumentoError(ValueError):
    """Error de entrada o de límites, con mensaje apto para mostrar al usuario."""


# ---------------------------------------------------------------------------
# UTF-8 en la salida estándar
# ---------------------------------------------------------------------------
def configurar_utf8() -> None:
    """
    Fuerza UTF-8 en stdout/stderr (consolas cp1252 de Windows, locale C...) para
    que un print con tildes o símbolos nunca tumbe el servidor. Con pythonw.exe
    (Windows, sin consola) stdout/stderr son None: se redirigen a un archivo de log.
    """
    for nombre in ("stdout", "stderr"):
        flujo = getattr(sys, nombre)
        if flujo is not None and hasattr(flujo, "reconfigure"):
            with contextlib.suppress(Exception):
                flujo.reconfigure(encoding="utf-8", errors="replace")
    if sys.stdout is None or sys.stderr is None:
        try:
            PROJECT_ROOT.mkdir(parents=True, exist_ok=True)
            log = open(PROJECT_ROOT / "mcp-office.log", "a", encoding="utf-8", buffering=1)
        except OSError:
            log = open(os.devnull, "w", encoding="utf-8")
        if sys.stdout is None:
            sys.stdout = log
        if sys.stderr is None:
            sys.stderr = log


def _es_windows() -> bool:
    return os.name == "nt"


# ---------------------------------------------------------------------------
# Directorio de salida seguro
# ---------------------------------------------------------------------------
def ensure_output_dir() -> Path:
    """
    Crea el directorio de salida (700 en Linux/macOS) de forma segura.

    A diferencia de un `mkdir` + `chmod` ingenuos, NO sigue enlaces simbólicos
    ni acepta un directorio ajeno: si MCP_OFFICE_OUTPUT_DIR apunta a una ruta
    compartida (p. ej. /tmp), otro usuario podría haber creado antes la carpeta o
    dejar ahí un symlink, y un chmod posterior se aplicaría sobre el destino.
    """
    OUTPUT_DIR.parent.mkdir(parents=True, exist_ok=True)
    with contextlib.suppress(FileExistsError):
        os.mkdir(OUTPUT_DIR, 0o700)

    if _es_windows():
        # Windows: no hay modos POSIX, O_NOFOLLOW ni os.open sobre directorios. La
        # carpeta vive bajo %TEMP% del perfil del usuario (privada por ACL); solo se
        # rechazan enlaces simbólicos y "junctions".
        es_junction = getattr(OUTPUT_DIR, "is_junction", lambda: False)()
        if OUTPUT_DIR.is_symlink() or es_junction or not OUTPUT_DIR.is_dir():
            raise PermissionError(
                t("{ruta} no es un directorio utilizable (enlace o archivo). "
                  "Elimínalo o define MCP_OFFICE_OUTPUT_DIR con otra ruta.", ruta=OUTPUT_DIR)
            )
        return OUTPUT_DIR

    flags = os.O_RDONLY | getattr(os, "O_DIRECTORY", 0) | getattr(os, "O_NOFOLLOW", 0)
    try:
        fd = os.open(OUTPUT_DIR, flags)
    except OSError as e:
        raise PermissionError(
            t("{ruta} no es un directorio utilizable (¿enlace simbólico?): {error}. "
              "Elimínalo o define MCP_OFFICE_OUTPUT_DIR con otra ruta.", ruta=OUTPUT_DIR, error=e)
        ) from e
    try:
        st = os.fstat(fd)
        if hasattr(os, "getuid") and st.st_uid != os.getuid():
            raise PermissionError(
                t("{ruta} pertenece a otro usuario (uid {uid}); se rechaza por seguridad. "
                  "Define MCP_OFFICE_OUTPUT_DIR con otra ruta.", ruta=OUTPUT_DIR, uid=st.st_uid)
            )
        if stat.S_IMODE(st.st_mode) != 0o700 and hasattr(os, "fchmod"):
            os.fchmod(fd, 0o700)
    finally:
        os.close(fd)
    return OUTPUT_DIR


def file_url(path: Path | str) -> str:
    """URL file:// correctamente codificada (espacios, tildes, etc.)."""
    return Path(path).resolve().as_uri()


# ---------------------------------------------------------------------------
# Instancia única y limpieza de restos
# ---------------------------------------------------------------------------
LOCK_FILE = PROJECT_ROOT / "mcp-office.lock"
_lock_fh: Any = None  # se mantiene abierto mientras viva el proceso


def _intentar_bloqueo(ruta: Path) -> Any:
    """
    Intenta tomar un bloqueo exclusivo del sistema operativo sobre `ruta`.
    Devuelve el archivo abierto (el bloqueo vive mientras siga abierto) o None si
    otro proceso lo tiene. A diferencia de un archivo PID, el sistema lo libera solo
    cuando el proceso muere, también con SIGKILL o `taskkill /F`: no quedan bloqueos
    obsoletos tras una parada brusca.
    """
    ruta.parent.mkdir(parents=True, exist_ok=True)
    fh = open(ruta, "a+b")
    try:
        if _es_windows():
            import msvcrt

            fh.seek(0)
            msvcrt.locking(fh.fileno(), msvcrt.LK_NBLCK, 1)
        else:
            import fcntl

            fcntl.flock(fh.fileno(), fcntl.LOCK_EX | fcntl.LOCK_NB)
    except OSError:
        fh.close()
        return None
    return fh


def adquirir_instancia_unica(ruta: Optional[Path] = None) -> bool:
    """True si somos la única instancia (y se mantiene el bloqueo); False si ya hay otra."""
    global _lock_fh
    fh = _intentar_bloqueo(ruta or LOCK_FILE)
    if fh is None:
        return False
    _lock_fh = fh
    return True


def hay_instancia_en_marcha(ruta: Optional[Path] = None) -> bool:
    """Comprobación sin efectos: ¿hay otro proceso con el bloqueo tomado?"""
    fh = _intentar_bloqueo(ruta or LOCK_FILE)
    if fh is None:
        return True
    fh.close()
    return False


def limpiar_restos() -> int:
    """
    Borra lo que pudo dejar un proceso anterior parado de golpe (SIGKILL, taskkill /F):
    temporales de guardado atómico y reservas de archivo que quedaron vacías.
    Solo se llama tras tomar el bloqueo de instancia única, así que nada está en uso.
    """
    borrados = 0
    candidatos: List[Path] = []
    if OUTPUT_DIR.is_dir():
        candidatos += list(OUTPUT_DIR.glob(".tmp-*"))
        candidatos += [
            f for f in OUTPUT_DIR.iterdir()
            if f.suffix.lower() in MIME and not f.is_symlink() and f.is_file() and f.stat().st_size == 0
        ]
    if PROJECT_ROOT.is_dir():
        candidatos += list(PROJECT_ROOT.glob(".mcp.json.*.tmp"))
    for f in candidatos:
        with contextlib.suppress(OSError):
            f.unlink()
            borrados += 1
    return borrados


# ---------------------------------------------------------------------------
# Saneado
# ---------------------------------------------------------------------------
# Caracteres no permitidos en XML 1.0 (Word/Excel/ODF los rechazan o el
# archivo queda corrupto). Se conservan \t, \n y \r.
_XML_ILEGAL = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ufffe\uffff\ud800-\udfff]")
_RESERVADOS_WIN = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


def clean_text(value: Any) -> str:
    """Convierte a str y elimina caracteres inválidos en XML; normaliza saltos."""
    if value is None:
        return ""
    text = value if isinstance(value, str) else str(value)
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return _XML_ILEGAL.sub("", text)


def sanitize_filename(name: str, extensiones: Iterable[str], por_defecto: str) -> str:
    """
    Nombre de archivo seguro, conservando letras Unicode (ñ, á, ü…).

    - elimina separadores de ruta y caracteres peligrosos (no hay path traversal)
    - quita una extensión conocida que el usuario haya añadido
    - evita nombres reservados de Windows y limita la longitud en BYTES
    """
    name = unicodedata.normalize("NFC", clean_text(name)).strip()
    exts = "|".join(re.escape(e) for e in extensiones)
    if exts:
        name = re.sub(rf"\.({exts})$", "", name, flags=re.IGNORECASE)
    name = re.sub(r"[^\w\-. ]", "_", name, flags=re.UNICODE)
    name = re.sub(r"\s+", "_", name)
    name = re.sub(r"_{2,}", "_", name)
    name = re.sub(r"\.{2,}", ".", name)
    name = name.strip("._ ") or por_defecto
    # Límite de 120 bytes UTF-8 (los sistemas de archivos limitan bytes, no caracteres)
    while len(name.encode("utf-8")) > 120:
        name = name[:-1]
    name = name.strip("._ ") or por_defecto
    if name.split(".")[0].upper() in _RESERVADOS_WIN:
        name = f"{por_defecto}_{name}"
    return name


def sanitize_sheet_name(name: Any, por_defecto: Optional[str] = None) -> str:
    """Nombre de hoja válido: sin []:*?/\\, sin apóstrofos en los bordes, ≤ 31 chars."""
    n = re.sub(r"[\[\]:*?/\\]", "_", clean_text(name)).replace("\n", " ").strip()
    n = n.strip("'").strip()
    return (n[:31].strip("'").strip()) or por_defecto or t("Hoja1")


# ---------------------------------------------------------------------------
# Rutas únicas y guardado atómico
# ---------------------------------------------------------------------------
def reservar_ruta(stem: str, ext: str, sobrescribir: bool = False) -> Path:
    """
    Devuelve una ruta libre dentro del directorio de salida.

    Si ya existe `stem.ext` y `sobrescribir` es False, usa `stem_1.ext`,
    `stem_2.ext`… La reserva es atómica (O_EXCL), de modo que dos peticiones
    simultáneas no pueden pisarse. Con `sobrescribir=True` se reutiliza el
    nombre (solo si es un archivo regular propio, nunca un enlace simbólico).
    """
    out_dir = ensure_output_dir()
    base = os.O_WRONLY | os.O_CREAT | getattr(os, "O_NOFOLLOW", 0) | getattr(os, "O_BINARY", 0)

    if sobrescribir:
        path = out_dir / f"{stem}.{ext}"
        if path.is_symlink() or (path.exists() and not path.is_file()):
            raise DocumentoError(t("No se puede sobrescribir {nombre}: no es un archivo regular.", nombre=path.name))
        fd = os.open(path, base, 0o600)
        os.close(fd)
        return path

    for i in range(0, 10_000):
        path = out_dir / (f"{stem}.{ext}" if i == 0 else f"{stem}_{i}.{ext}")
        try:
            fd = os.open(path, base | os.O_EXCL, 0o600)
        except FileExistsError:
            continue
        os.close(fd)
        return path
    raise DocumentoError(t("No se pudo reservar un nombre de archivo libre."))


def _reemplazar(origen: Path, destino: Path, intentos: int = 5) -> None:
    """os.replace con reintentos: en Windows falla si otro programa (Word, Excel,
    un antivirus) tiene el destino abierto en ese instante."""
    for i in range(intentos):
        try:
            os.replace(origen, destino)
            return
        except PermissionError:
            if i == intentos - 1:
                raise DocumentoError(
                    t("No se pudo escribir {nombre}: está abierto en otro programa. Ciérralo e inténtalo de nuevo.",
                      nombre=destino.name)
                )
            time.sleep(0.2 * (i + 1))


def guardar_atomico(path: Path, escribir: Callable[[str], None]) -> Path:
    """
    Llama a `escribir(ruta_temporal)` y mueve el resultado a `path` con
    os.replace. Si algo falla, no queda un archivo a medias ni la reserva vacía.
    """
    tmp = path.with_name(f".tmp-{os.getpid()}-{os.urandom(4).hex()}-{path.name}")
    try:
        escribir(str(tmp))
        with contextlib.suppress(OSError):
            os.chmod(tmp, 0o600)
        _reemplazar(tmp, path)
    except BaseException:
        with contextlib.suppress(OSError):
            tmp.unlink()
        with contextlib.suppress(OSError):
            if path.exists() and path.stat().st_size == 0:
                path.unlink()  # reserva vacía que nunca se llegó a rellenar
        raise
    return path


# ---------------------------------------------------------------------------
# Respuestas
# ---------------------------------------------------------------------------
# ---------------------------------------------------------------------------
# Descargas por HTTP (el servidor las configura al arrancar)
# ---------------------------------------------------------------------------
DESCARGA_TTL = 24 * 3600  # validez de los enlaces firmados (solo con token)
_descargas: Dict[str, Optional[str]] = {"base": None, "token": None}

MIME = {
    ".docx": "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
    ".odt": "application/vnd.oasis.opendocument.text",
    ".ods": "application/vnd.oasis.opendocument.spreadsheet",
}


def configurar_descargas(base_url: Optional[str], token: Optional[str]) -> None:
    _descargas["base"] = base_url.rstrip("/") if base_url else None
    _descargas["token"] = token or None


def firma_descarga(nombre: str, exp: int, token: str) -> str:
    return hmac.new(token.encode(), f"{nombre}|{exp}".encode(), hashlib.sha256).hexdigest()


def url_descarga(nombre: str) -> Optional[str]:
    base, token = _descargas["base"], _descargas["token"]
    if not base:
        return None
    url = f"{base}/files/{quote(nombre)}"
    if token:  # un enlace de navegador no puede enviar cabeceras: se firma con caducidad
        exp = int(time.time()) + DESCARGA_TTL
        url += f"?exp={exp}&sig={firma_descarga(nombre, exp, token)}"
    return url


def entrada_archivo(path: Path, nombre_pedido: Optional[str] = None) -> Dict[str, Any]:
    d: Dict[str, Any] = {"path": str(path), "url": file_url(path), "nombre": path.name}
    dl = url_descarga(path.name)
    if dl:
        d["descarga_url"] = dl
        d["enlace_markdown"] = f"[{t('⬇ Descargar {nombre}', nombre=path.name)}]({dl})"
        d["boton_html"] = (
            f'<a href="{dl}" download="{path.name}" style="display:inline-block;padding:8px 14px;'
            f'border-radius:6px;background:#2F5496;color:#fff;text-decoration:none">'
            f"{t('⬇ Descargar {nombre}', nombre=path.name)}</a>"
        )
    if nombre_pedido and path.stem != nombre_pedido:
        d["renombrado"] = True  # ya existía otro archivo con el nombre pedido
    return d


def respuesta_compacta(resp: Dict[str, Any]) -> Dict[str, Any]:
    """
    Lo que se entrega al modelo: nombre, enlace de descarga y avisos. Sin rutas, file://, botón HTML
    ni icono (unos 1.400 caracteres por archivo que solo gastan contexto de un modelo pequeño).
    Si no hay enlace de descarga (uso fuera de KASAII), se deja la URL file:// para poder abrirlo.
    """
    archivos: Dict[str, Any] = {}
    for fmt, info in resp.get("archivos", {}).items():
        c: Dict[str, Any] = {"nombre": info["nombre"]}
        if "enlace_markdown" in info:
            c["enlace_markdown"] = info["enlace_markdown"]
        else:
            c["url"] = info["url"]
        if info.get("renombrado"):
            c["renombrado"] = True
        archivos[fmt] = c
    out: Dict[str, Any] = {"ok": resp["ok"], "archivos": archivos}
    if resp["ok"]:
        hay_dl = any("enlace_markdown" in c for c in archivos.values())
        out["nota"] = (t("Muestra al usuario el 'enlace_markdown' de cada archivo para que lo descargue.")
                       if hay_dl else t("Usa la URL file:// para abrirlos localmente."))
    else:
        out["mensaje"] = resp["mensaje"]
    for clave in ("errores", "avisos"):
        if resp.get(clave):
            out[clave] = resp[clave]
    return out


def construir_respuesta(
    etiqueta: str,
    resultados: Dict[str, Dict[str, Any]],
    errores: List[str],
    avisos: List[str],
) -> Dict[str, Any]:
    """
    Respuesta homogénea. El icono SVG se incluye UNA sola vez (antes se
    repetía en cada archivo y en la raíz, triplicando el coste en tokens).
    """
    ok = bool(resultados)
    mensajes = [
        t("{formato} creado: {url}", formato=fmt.upper(), url=info.get("descarga_url") or info["url"])
        for fmt, info in resultados.items()
    ]
    mensajes += [t("ERROR: {mensaje}", mensaje=e) for e in errores]
    vacio = t("No se generó ninguna hoja de cálculo") if etiqueta == "hoja" else t("No se generó ningún documento de texto")
    resp: Dict[str, Any] = {
        "ok": ok,
        "archivos": resultados,
        "mensaje": " | ".join(mensajes) if mensajes else vacio,
        "download_icon": DOWNLOAD_ICON_SVG,
    }
    if ok:
        hay_dl = any("descarga_url" in i for i in resultados.values())
        resp["nota"] = t("Los archivos están en {carpeta}/ (carpeta privada de tu usuario).", carpeta=OUTPUT_DIR) + " " + (
            t("Muestra al usuario el 'enlace_markdown' de cada archivo (o 'boton_html' si el cliente renderiza HTML) para descargarlo.")
            if hay_dl else t("Usa la URL file:// para abrirlos localmente.")
        )
    if errores:
        resp["errores"] = errores
    if avisos:
        resp["avisos"] = avisos
    return resp
