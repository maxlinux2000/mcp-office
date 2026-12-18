#!/usr/bin/env python3
# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 maxlinux2000
"""
word_writer.py
Generación de documentos de texto .docx (python-docx) y .odt (odfpy).
Los archivos se guardan en el directorio de salida (por defecto <carpeta del servidor>/output).
"""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any, Dict, List, Literal, Optional

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Pt
from odf.dc import Creator, Title
from odf.opendocument import OpenDocumentText
from odf.style import ParagraphProperties, Style, TextProperties
from odf.text import H, LineBreak, P, S, Tab
from pydantic import AliasChoices, BaseModel, ConfigDict, Field, field_validator

from common import (
    MAX_CHARS_DOCUMENTO,
    MAX_SECCIONES,
    DocumentoError,
    clean_text,
    construir_respuesta,
    entrada_archivo,
    guardar_atomico,
    reservar_ruta,
    sanitize_filename,
)
from i18n import t

FormatType = Literal["docx", "odt", "ambos"]
_EXTS = ("docx", "odt", "doc", "txt")
_AUTOR = "mcp-office"


class Seccion(BaseModel):
    """Una sección del documento. Tolera claves en inglés y valores no-string."""

    model_config = ConfigDict(extra="ignore", coerce_numbers_to_str=True)

    subtitulo: str = Field(
        default="", validation_alias=AliasChoices("subtitulo", "subtítulo", "subtitle", "titulo", "title")
    )
    contenido: str = Field(
        default="", validation_alias=AliasChoices("contenido", "content", "texto", "text")
    )

    @field_validator("subtitulo", "contenido", mode="before")
    @classmethod
    def _none_a_vacio(cls, v: Any) -> Any:
        return "" if v is None else v


def sanitize_filename_doc(name: str) -> str:
    return sanitize_filename(name, _EXTS, t("documento"))


def _parrafos(contenido: str) -> List[str]:
    """Divide en párrafos por líneas en blanco; los saltos simples se conservan dentro."""
    partes = re.split(r"\n\s*\n", contenido.strip())
    return [p.strip() for p in partes if p.strip()]


def _normalizar(secciones: List[Any]) -> List[Seccion]:
    """Acepta Seccion o dict (uso directo de la librería) y limpia el texto."""
    res: List[Seccion] = []
    for s in secciones:
        sec = s if isinstance(s, Seccion) else Seccion.model_validate(s)
        res.append(Seccion(subtitulo=clean_text(sec.subtitulo).strip(), contenido=clean_text(sec.contenido)))
    return res


# ---------------------------------------------------------------------------
# DOCX
# ---------------------------------------------------------------------------
def _write_docx(titulo: str, secciones: List[Seccion], destino: str) -> None:
    doc = Document()

    props = doc.core_properties
    props.title = titulo[:255]
    props.author = _AUTOR  # por defecto python-docx pone "python-docx"
    props.last_modified_by = _AUTOR

    font = doc.styles["Normal"].font
    font.name = "Calibri"
    font.size = Pt(11)

    heading = doc.add_heading(titulo, level=0)
    heading.alignment = WD_ALIGN_PARAGRAPH.CENTER

    for sec in secciones:
        if sec.subtitulo:
            doc.add_heading(sec.subtitulo, level=1)
        for texto in _parrafos(sec.contenido):
            p = doc.add_paragraph(texto)  # "\n" se convierte en salto de línea
            p.paragraph_format.space_after = Pt(8)

    doc.save(destino)


def create_docx(titulo: str, secciones: List[Any], nombre_archivo: str, sobrescribir: bool = False) -> Path:
    secs = _normalizar(secciones)
    stem = sanitize_filename_doc(nombre_archivo)
    path = reservar_ruta(stem, "docx", sobrescribir)
    return guardar_atomico(path, lambda tmp: _write_docx(titulo, secs, tmp))


# ---------------------------------------------------------------------------
# ODT
# ---------------------------------------------------------------------------
def add_odf_text(elemento: Any, texto: str) -> None:
    """
    Añade texto a un elemento ODF respetando saltos de línea, tabuladores y
    espacios múltiples (que ODF colapsa si no se codifican explícitamente).
    """
    for i, linea in enumerate(texto.split("\n")):
        if i:
            elemento.addElement(LineBreak())
        for j, trozo in enumerate(linea.split("\t")):
            if j:
                elemento.addElement(Tab())
            # runs de 2+ espacios -> <text:s text:c="n"/>
            for k, fragmento in enumerate(re.split(r"( {2,})", trozo)):
                if not fragmento:
                    continue
                if k % 2 == 1:
                    elemento.addElement(S(c=len(fragmento)))
                else:
                    elemento.addText(fragmento)


def _write_odt(titulo: str, secciones: List[Seccion], destino: str) -> None:
    textdoc = OpenDocumentText()
    textdoc.meta.addElement(Title(text=titulo))
    textdoc.meta.addElement(Creator(text=_AUTOR))

    h1_style = Style(name="Heading1", family="paragraph")
    h1_style.addElement(TextProperties(attributes={"fontsize": "18pt", "fontweight": "bold"}))
    h1_style.addElement(ParagraphProperties(attributes={"marginbottom": "0.3cm"}))
    textdoc.styles.addElement(h1_style)

    h2_style = Style(name="Heading2", family="paragraph")
    h2_style.addElement(TextProperties(attributes={"fontsize": "14pt", "fontweight": "bold"}))
    h2_style.addElement(ParagraphProperties(attributes={"marginbottom": "0.2cm"}))
    textdoc.styles.addElement(h2_style)

    body_style = Style(name="BodyText", family="paragraph")
    body_style.addElement(TextProperties(attributes={"fontsize": "11pt"}))
    body_style.addElement(ParagraphProperties(attributes={"marginbottom": "0.25cm"}))
    textdoc.styles.addElement(body_style)

    h = H(outlinelevel=1, stylename=h1_style)
    add_odf_text(h, titulo)
    textdoc.text.addElement(h)

    for sec in secciones:
        if sec.subtitulo:
            h2 = H(outlinelevel=2, stylename=h2_style)
            add_odf_text(h2, sec.subtitulo)
            textdoc.text.addElement(h2)
        for texto in _parrafos(sec.contenido):
            p = P(stylename=body_style)
            add_odf_text(p, texto)
            textdoc.text.addElement(p)

    textdoc.save(destino)


def create_odt(titulo: str, secciones: List[Any], nombre_archivo: str, sobrescribir: bool = False) -> Path:
    secs = _normalizar(secciones)
    stem = sanitize_filename_doc(nombre_archivo)
    path = reservar_ruta(stem, "odt", sobrescribir)
    return guardar_atomico(path, lambda tmp: _write_odt(titulo, secs, tmp))


# ---------------------------------------------------------------------------
# Función principal
# ---------------------------------------------------------------------------
def crear_documento_texto(
    titulo: str,
    secciones: List[Any],
    nombre_archivo: str,
    formato: FormatType = "docx",
    sobrescribir: bool = False,
) -> Dict[str, Any]:
    """Función principal llamada por el servidor MCP."""
    if formato not in ("docx", "odt", "ambos"):
        return construir_respuesta("texto", {}, [t("formato no válido: {formato} (usa docx, odt o ambos)", formato=repr(formato))], [])

    avisos: List[str] = []
    try:
        titulo = clean_text(titulo).strip() or t("Documento sin título")
        if not isinstance(secciones, list):
            secciones = []
        if len(secciones) > MAX_SECCIONES:
            raise DocumentoError(t("Demasiadas secciones ({n}); máximo {maximo}.", n=len(secciones), maximo=MAX_SECCIONES))
        secs = _normalizar(secciones)
        total = len(titulo) + sum(len(s.subtitulo) + len(s.contenido) for s in secs)
        if total > MAX_CHARS_DOCUMENTO:
            raise DocumentoError(t("El documento es demasiado grande ({n} caracteres; máximo {maximo}).", n=total, maximo=MAX_CHARS_DOCUMENTO))
        if not nombre_archivo or not clean_text(nombre_archivo).strip():
            avisos.append(t("No se indicó nombre de archivo; se usó '{nombre}'.", nombre=sanitize_filename_doc("")))
    except Exception as e:  # entrada inválida: nada se ha escrito todavía
        return construir_respuesta("texto", {}, [f"{type(e).__name__}: {e}"], [])

    resultados: Dict[str, Dict[str, Any]] = {}
    errores: List[str] = []
    stem = sanitize_filename_doc(nombre_archivo or "")

    pasos = []
    if formato in ("docx", "ambos"):
        pasos.append(("docx", create_docx))
    if formato in ("odt", "ambos"):
        pasos.append(("odt", create_odt))

    for fmt, fn in pasos:
        try:
            path = fn(titulo, secs, nombre_archivo, sobrescribir)
            resultados[fmt] = entrada_archivo(path, stem)
            if resultados[fmt].get("renombrado"):
                avisos.append(t("Ya existía '{pedido}'; se guardó como '{final}'. Usa sobrescribir=true para reemplazarlo.", pedido=f"{stem}.{fmt}", final=path.name))
        except Exception as e:  # un fallo en un formato no descarta el otro
            errores.append(f"{fmt}: {type(e).__name__}: {e}")

    return construir_respuesta("texto", resultados, errores, avisos)
