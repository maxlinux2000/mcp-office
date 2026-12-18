#!/usr/bin/env python3
# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 maxlinux2000
"""
Comprobación de traducciones (contrato KASAII): falla si
  * en.json, fr.json e it.json no tienen exactamente las mismas claves,
  * algún texto t("...") del código no está en los tres ficheros,
  * algún fichero tiene claves que el código ya no usa,
  * algún valor está vacío o no conserva los mismos {marcadores} que la clave.
Uso: python scripts/check_i18n.py        (código de salida 0 = todo correcto)
     python scripts/check_i18n.py --plantilla   (imprime las claves usadas, en JSON)
"""
import ast
import json
import re
import sys
from pathlib import Path

RAIZ = Path(__file__).resolve().parent.parent
IDIOMAS = ("en", "fr", "it")
FUENTES = [f for f in sorted((RAIZ / "src").glob("*.py")) if f.name != "i18n.py"] + [RAIZ / "install.py"]
MARCADOR = re.compile(r"\{(\w+)\}")


def claves_en_codigo() -> set:
    claves = set()
    for f in FUENTES:
        if not f.exists():
            continue
        for n in ast.walk(ast.parse(f.read_text(encoding="utf-8"))):
            if isinstance(n, ast.Call):
                nombre = n.func.id if isinstance(n.func, ast.Name) else getattr(n.func, "attr", "")
                if nombre in ("t", "texto_por_idioma") and n.args:
                    a = n.args[0]
                    if isinstance(a, ast.Constant) and isinstance(a.value, str):
                        claves.add(a.value)
                    elif nombre == "t":
                        print(f"AVISO: {f.name}:{n.lineno}: t() con texto no literal", file=sys.stderr)
    return claves


def main() -> int:
    usadas = claves_en_codigo()
    if "--plantilla" in sys.argv:
        print(json.dumps({k: "" for k in sorted(usadas)}, ensure_ascii=False, indent=2))
        return 0
    errores = []
    tablas = {}
    for lang in IDIOMAS:
        ruta = RAIZ / "i18n" / f"{lang}.json"
        try:
            tablas[lang] = json.loads(ruta.read_text(encoding="utf-8"))
        except (OSError, ValueError) as e:
            errores.append(f"{lang}.json: no se puede leer ({e})")
            tablas[lang] = {}
    for lang, tabla in tablas.items():
        for k in sorted(usadas - set(tabla)):
            errores.append(f"{lang}.json: falta la clave: {k!r}")
        for k in sorted(set(tabla) - usadas):
            errores.append(f"{lang}.json: clave sin uso en el código: {k!r}")
        for k, v in tabla.items():
            if not isinstance(v, str) or not v.strip():
                errores.append(f"{lang}.json: valor vacío para {k!r}")
            elif set(MARCADOR.findall(k)) != set(MARCADOR.findall(v)):
                errores.append(f"{lang}.json: marcadores distintos en {k!r}")
    a, b, c = (set(tablas[l]) for l in IDIOMAS)
    if not (a == b == c):
        errores.append("en/fr/it no tienen las mismas claves")
    for e in errores:
        print("ERROR:", e)
    print(f"{len(usadas)} textos, {len(IDIOMAS)} idiomas: " + ("FALLOS" if errores else "OK"))
    return 1 if errores else 0


if __name__ == "__main__":
    sys.exit(main())
