#!/usr/bin/env python3
# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 maxlinux2000
"""
i18n.py
Cuatro idiomas (es, en, fr, it) para todo lo que ve el usuario, según el contrato de KASAII.

  * El texto de partida es el español y se usa como CLAVE: t("Texto en español {x}", x=1).
  * Las traducciones viven en ficheros aparte: <carpeta>/i18n/en.json, fr.json, it.json.
  * Idioma activo, por orden: el de la llamada (cabecera X-Kasaii-Lang o Accept-Language),
    la variable KASAII_LANG y, si no hay ninguna, inglés. Un idioma que no es uno de los
    cuatro se trata como inglés.
  * Si falta una traducción concreta se usa el inglés y, si tampoco está, el español.
    Nunca se devuelve una clave vacía.
"""

from __future__ import annotations

import contextlib
import contextvars
import json
import os
from pathlib import Path
from typing import Any, Dict, Iterator, Mapping, Optional

LANGS = ("es", "en", "fr", "it")
I18N_DIR = Path(os.environ.get("MCP_OFFICE_I18N") or (Path(__file__).resolve().parent.parent / "i18n"))

_tablas: Dict[str, Dict[str, str]] = {}
_actual: "contextvars.ContextVar[Optional[str]]" = contextvars.ContextVar("mcp_office_lang", default=None)


def normalizar(valor: Any) -> str:
    """'fr-FR', 'it_IT', 'EN' -> 'fr', 'it', 'en'. Cualquier otra cosa (de, sv, None...) -> 'en'."""
    if not isinstance(valor, str):
        return "en"
    corto = valor.strip().lower().replace("_", "-")[:2]
    return corto if corto in LANGS else "en"


def idioma_por_defecto() -> str:
    """Idioma de KASAII_LANG (al arrancar o instalar). Sin definir: inglés."""
    return normalizar(os.environ.get("KASAII_LANG") or "en")


def idioma_de_cabeceras(headers: Optional[Mapping[str, str]]) -> str:
    """
    Idioma de una llamada: X-Kasaii-Lang, luego Accept-Language y, si no hay ninguna,
    KASAII_LANG. Accept-Language puede traer una lista ('fr-FR,fr;q=0.9,en;q=0.8'):
    se toma la primera etiqueta que sea uno de los cuatro idiomas.
    """
    if headers is not None:
        propio = headers.get("x-kasaii-lang") or headers.get("X-Kasaii-Lang")
        if propio:
            return normalizar(propio)
        accept = headers.get("accept-language") or headers.get("Accept-Language")
        if accept:
            for etiqueta in accept.split(","):
                corto = etiqueta.split(";")[0].strip().lower().replace("_", "-")[:2]
                if corto in LANGS:
                    return corto
            return "en"
    return idioma_por_defecto()


def idioma_de_contexto(ctx: Any) -> str:
    """Idioma de una llamada MCP a partir del Context del SDK (cabeceras HTTP de esa llamada)."""
    try:
        headers = ctx.request_context.request.headers
    except Exception:  # sin petición HTTP (pruebas, stdio...)
        headers = None
    return idioma_de_cabeceras(headers)


def idioma_actual() -> str:
    return _actual.get() or idioma_por_defecto()


@contextlib.contextmanager
def usar_idioma(lang: Optional[str]) -> Iterator[None]:
    """Fija el idioma de t() mientras dura el bloque (por llamada, sin pasarlo a cada función)."""
    token = _actual.set(normalizar(lang) if lang else None)
    try:
        yield
    finally:
        _actual.reset(token)


def _tabla(lang: str) -> Dict[str, str]:
    if lang not in _tablas:
        try:
            datos = json.loads((I18N_DIR / f"{lang}.json").read_text(encoding="utf-8-sig"))
            _tablas[lang] = {k: v for k, v in datos.items() if isinstance(k, str) and isinstance(v, str) and v}
        except (OSError, ValueError):
            _tablas[lang] = {}
    return _tablas[lang]


def recargar() -> None:
    _tablas.clear()


def t(texto: str, /, lang: Optional[str] = None, **kw: Any) -> str:
    """Traduce `texto` (español) al idioma activo y rellena los {marcadores} con `kw`."""
    lang = normalizar(lang) if lang else idioma_actual()
    resultado = texto
    if lang != "es":
        resultado = _tabla(lang).get(texto) or _tabla("en").get(texto) or texto
    if kw:
        try:
            return resultado.format(**kw)
        except (KeyError, IndexError, ValueError):
            return texto.format(**kw)  # traducción defectuosa: nunca romper el servidor
    return resultado


def texto_por_idioma(texto: str, /, **kw: Any) -> Dict[str, str]:
    """{'es': ..., 'en': ..., 'fr': ..., 'it': ...}: formato de mcp.json para display_name y description."""
    return {lang: t(texto, lang, **kw) for lang in LANGS}
