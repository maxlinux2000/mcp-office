# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 maxlinux2000
"""
markdown_lite.py
Subconjunto de Markdown que los modelos escriben sin pensarlo, para convertirlo en formato real:
negrita (**x**, __x__), cursiva (*x*, _x_), código en línea (`x`), listas con viñetas (-, *, +, •),
listas numeradas (1. / 1)) y títulos (# ... ######). Lo que no se reconoce se deja tal cual.

Salida: lista de bloques. Cada bloque es un dict:
  {"tipo": "parrafo",  "runs": [(texto, negrita, cursiva), ...]}
  {"tipo": "vineta",   "runs": [...]}
  {"tipo": "numerada", "numero": int, "runs": [...]}
  {"tipo": "titulo",   "nivel": 1..6, "runs": [...]}
"""

from __future__ import annotations

import re
from typing import Any, Dict, List, Tuple

Run = Tuple[str, bool, bool]

_RE_VINETA = re.compile(r"^\s{0,6}(?:[-*+•])\s+(\S.*)$")
_RE_NUMERADA = re.compile(r"^\s{0,6}(\d{1,4})[.)]\s+(\S.*)$")
_RE_TITULO = re.compile(r"^\s{0,3}(#{1,6})\s+(\S.*?)\s*#*\s*$")
_RE_LINEA_REGLA = re.compile(r"^\s*(?:-{3,}|\*{3,}|_{3,})\s*$")
# negrita/cursiva con delimitadores pegados al texto (no "2 * 3 * 4"); _x_ solo en límites de palabra
_RE_INLINE = re.compile(
    r"(?P<codigo>`(?P<c>[^`\n]+)`)"
    r"|(?P<bi>\*\*\*(?P<bit>[^\s*](?:[^*\n]*?[^\s*])?)\*\*\*)"
    r"|(?P<b>(?:\*\*|__)(?P<bt>[^\s*_](?:[^\n]*?[^\s*_])?)(?:\*\*|__))"
    r"|(?P<i>\*(?P<it>[^\s*](?:[^*\n]*?[^\s*])?)\*)"
    r"|(?P<i2>(?<![\w])_(?P<i2t>[^\s_](?:[^_\n]*?[^\s_])?)_(?![\w]))"
)


def runs(texto: str, negrita: bool = False, cursiva: bool = False) -> List[Run]:
    """Divide una línea en tramos (texto, negrita, cursiva)."""
    res: List[Run] = []
    pos = 0
    for m in _RE_INLINE.finditer(texto):
        if m.start() > pos:
            res.append((texto[pos:m.start()], negrita, cursiva))
        if m.group("codigo"):
            res.append((m.group("c"), negrita, cursiva))
        elif m.group("bi"):
            res.append((m.group("bit"), True, True))
        elif m.group("b"):
            res.extend(runs(m.group("bt"), True, cursiva))
        elif m.group("i"):
            res.extend(runs(m.group("it"), negrita, True))
        else:
            res.extend(runs(m.group("i2t"), negrita, True))
        pos = m.end()
    if pos < len(texto):
        res.append((texto[pos:], negrita, cursiva))
    return [r for r in res if r[0]] or [("", negrita, cursiva)]


def texto_plano(texto: str) -> str:
    """El texto sin marcas (para títulos y metadatos)."""
    t = _RE_TITULO.sub(r"\2", texto.strip())
    return "".join(r[0] for r in runs(t)).strip()


def bloques(contenido: str) -> List[Dict[str, Any]]:
    res: List[Dict[str, Any]] = []
    parrafo: List[str] = []

    def cerrar() -> None:
        if parrafo:
            lineas: List[Run] = []
            for i, ln in enumerate(parrafo):
                if i:
                    lineas.append(("\n", False, False))
                lineas.extend(runs(ln.strip()))
            res.append({"tipo": "parrafo", "runs": lineas})
            parrafo.clear()

    for linea in contenido.replace("\r\n", "\n").replace("\r", "\n").split("\n"):
        if not linea.strip():
            cerrar()
            continue
        if _RE_LINEA_REGLA.match(linea):
            cerrar()
            continue
        m = _RE_TITULO.match(linea)
        if m:
            cerrar()
            res.append({"tipo": "titulo", "nivel": len(m.group(1)), "runs": runs(m.group(2))})
            continue
        m = _RE_VINETA.match(linea)
        if m and not _RE_INLINE.fullmatch(linea.strip()):  # "**negrita**" suelta no es una lista
            cerrar()
            res.append({"tipo": "vineta", "runs": runs(m.group(1))})
            continue
        m = _RE_NUMERADA.match(linea)
        if m:
            cerrar()
            res.append({"tipo": "numerada", "numero": int(m.group(1)), "runs": runs(m.group(2))})
            continue
        parrafo.append(linea)
    cerrar()
    return res
