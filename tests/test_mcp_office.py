#!/usr/bin/env python3
# SPDX-License-Identifier: GPL-3.0-or-later
# Copyright (C) 2026 maxlinux2000
"""
Tests de mcp-office (sin dependencias extra):  python tests/test_mcp_office.py
Usan un directorio de salida temporal; no tocan ninguna instalación real.
"""
import importlib.util, json, os, plistlib, shutil, socket, stat, subprocess, sys, tempfile, threading, time, unittest, zipfile
from pathlib import Path

TMP = tempfile.mkdtemp(prefix="mcp-office-test-")
os.environ["MCP_OFFICE_OUTPUT_DIR"] = str(Path(TMP) / "out")
os.environ["MCP_OFFICE_HOME"] = str(Path(TMP) / "home")
os.environ["KASAII_LANG"] = "es"  # los textos esperados por estas pruebas están en español
sys.path.insert(0, str(Path(__file__).resolve().parent.parent / "src"))

import common, port_manager, sheet_writer as sw, word_writer as ww  # noqa: E402
from docx import Document  # noqa: E402
from openpyxl import load_workbook  # noqa: E402


def zip_text(path, member):
    return zipfile.ZipFile(path).read(member).decode("utf-8")


class Nombres(unittest.TestCase):
    def test_conserva_unicode(self):
        self.assertEqual(common.sanitize_filename("Informe año 2025", ("docx",), "d"), "Informe_año_2025")

    def test_path_traversal(self):
        n = common.sanitize_filename("../../etc/passwd", ("docx",), "d")
        self.assertNotIn("/", n); self.assertFalse(n.startswith("."))

    def test_extension_y_reservados(self):
        self.assertEqual(common.sanitize_filename("a.DOCX", ("docx",), "d"), "a")
        self.assertEqual(common.sanitize_filename("con", ("docx",), "d"), "d_con")
        self.assertEqual(common.sanitize_filename("///", ("docx",), "d"), "d")

    def test_longitud_en_bytes(self):
        self.assertLessEqual(len(common.sanitize_filename("ñ" * 500, ("x",), "d").encode()), 120)

    def test_nombre_hoja(self):
        self.assertEqual(common.sanitize_sheet_name("Ventas/2025: Q1?"), "Ventas_2025_ Q1_")
        self.assertEqual(len(common.sanitize_sheet_name("x" * 80)), 31)
        self.assertEqual(common.sanitize_sheet_name("'"), "Hoja1")


class DirectorioSeguro(unittest.TestCase):
    def tearDown(self):
        shutil.rmtree(common.OUTPUT_DIR, ignore_errors=True)
        if common.OUTPUT_DIR.is_symlink(): common.OUTPUT_DIR.unlink()

    @unittest.skipIf(os.name == "nt", "modos POSIX / symlinks sin privilegios")
    def test_crea_700_y_corrige_permisos(self):
        common.ensure_output_dir()
        os.chmod(common.OUTPUT_DIR, 0o755)
        common.ensure_output_dir()
        self.assertEqual(stat.S_IMODE(os.stat(common.OUTPUT_DIR).st_mode), 0o700)

    @unittest.skipIf(os.name == "nt", "modos POSIX / symlinks sin privilegios")
    def test_rechaza_symlink(self):
        objetivo = Path(TMP) / "victima"; objetivo.mkdir(mode=0o755)
        common.OUTPUT_DIR.parent.mkdir(parents=True, exist_ok=True)
        os.symlink(objetivo, common.OUTPUT_DIR)
        with self.assertRaises(PermissionError):
            common.ensure_output_dir()
        self.assertEqual(stat.S_IMODE(os.stat(objetivo).st_mode), 0o755)  # no se hizo chmod al destino


class Documentos(unittest.TestCase):
    def test_docx_contenido_y_metadatos(self):
        r = ww.crear_documento_texto("Título ñ", [{"subtitulo": "Intro", "contenido": "Línea1\nLínea2\n\nOtro"}], "t1")
        self.assertTrue(r["ok"], r)
        d = Document(r["archivos"]["docx"]["path"])
        textos = [p.text for p in d.paragraphs]
        self.assertIn("Título ñ", textos); self.assertIn("Otro", textos)
        self.assertEqual(d.core_properties.author, "mcp-office")

    def test_no_sobrescribe_y_si_se_pide(self):
        a = ww.crear_documento_texto("A", [], "dup")["archivos"]["docx"]["path"]
        r = ww.crear_documento_texto("B", [], "dup")
        b = r["archivos"]["docx"]["path"]
        self.assertNotEqual(a, b); self.assertTrue(b.endswith("dup_1.docx")); self.assertIn("avisos", r)
        c = ww.crear_documento_texto("C", [], "dup", sobrescribir=True)["archivos"]["docx"]["path"]
        self.assertEqual(a, c)
        self.assertEqual(Document(a).paragraphs[0].text, "C")

    def test_caracteres_de_control_y_claves_inglesas(self):
        r = ww.crear_documento_texto("T\x00", [{"subtitle": "S\x0b", "content": "a\x00b", "extra": 1}, {"subtitulo": 5, "contenido": None}], "ctrl", "ambos")
        self.assertTrue(r["ok"], r); self.assertEqual(set(r["archivos"]), {"docx", "odt"})

    def test_odt_saltos_de_linea_y_espacios(self):
        r = ww.crear_documento_texto("T", [{"subtitulo": "", "contenido": "uno\ndos   tres"}], "odtlb", "odt")
        x = zip_text(r["archivos"]["odt"]["path"], "content.xml")
        self.assertIn("<text:line-break", x); self.assertIn('text:c="3"', x)

    def test_formato_invalido_y_limites(self):
        self.assertFalse(ww.crear_documento_texto("T", [], "x", "pdf")["ok"])
        self.assertFalse(ww.crear_documento_texto("T", [{}] * (common.MAX_SECCIONES + 1), "x")["ok"])

    def test_fallo_parcial_conserva_el_otro_formato(self):
        orig = ww._write_odt
        ww._write_odt = lambda *a, **k: (_ for _ in ()).throw(RuntimeError("boom"))
        try:
            r = ww.crear_documento_texto("T", [], "parcial", "ambos")
        finally:
            ww._write_odt = orig
        self.assertTrue(r["ok"]); self.assertIn("docx", r["archivos"]); self.assertEqual(len(r["errores"]), 1)
        self.assertFalse(any(p.name.startswith(".tmp") or p.stat().st_size == 0 for p in common.OUTPUT_DIR.iterdir()))

    def test_icono_una_sola_vez(self):
        r = ww.crear_documento_texto("T", [], "icono", "ambos")
        self.assertIn("download_icon", r)
        for info in r["archivos"].values(): self.assertNotIn("download_icon", info)
        self.assertTrue(r["archivos"]["docx"]["url"].startswith("file:///"))


class Formulas(unittest.TestCase):
    def test_validas(self):
        for f in ['=SUM(A1:A3)', '=IF(A1>5,"a, b","c")', '="x"&A1', '=-A1', "='Hoja 1'!A1+1", '=A1*(2+3)']:
            self.assertTrue(sw.analizar_formula(f)[0], f)

    def test_invalidas_y_peligrosas(self):
        for f in ['=== Resumen ===', '=', '= ', '=SUM(A1', '=A1)', '="abc', '=WEBSERVICE("http://x")', "=cmd|' /C calc'!A0",
                  '=CALL("kernel32","WinExec")', '=\\\\server\\share\\x', "=[libro.xlsx]Hoja1!A1", '=HYPERLINK("http://a|b")&exec(1)']:
            ok, motivo = sw.analizar_formula(f)
            self.assertFalse(ok, f); self.assertTrue(motivo, f)

    def test_literal_con_palabras_peligrosas_es_valido(self):
        self.assertTrue(sw.analizar_formula('="usa WEBSERVICE( y | y \\\\ aquí"')[0])

    def test_excel_a_odf(self):
        t = sw.excel_a_odf
        self.assertEqual(t('=SUM(A1,B2)'), 'of:=SUM([.A1];[.B2])')
        self.assertEqual(t('=IF(A1>5,"a, b","c")'), 'of:=IF([.A1]>5;"a, b";"c")')
        self.assertEqual(t('=SUM(Hoja2!A1:B3)'), 'of:=SUM([$Hoja2.A1:.B3])')
        self.assertEqual(t("=SUM($A$1:$A$9)"), 'of:=SUM([.$A$1:.$A$9])')
        self.assertEqual(t('=LOG10(100)'), 'of:=LOG10(100)')  # LOG10 no es una referencia
        self.assertEqual(t('=SUM(A:A)'), 'of:=SUM([.A:.A])')
        self.assertEqual(t('=IFS(A1>1,TRUE,FALSE)'), 'of:=COM.MICROSOFT.IFS([.A1]>1;TRUE();FALSE())')
        self.assertEqual(t('="A1,B2"'), 'of:="A1,B2"')  # literal intacto

    def test_prefijo_xlfn(self):
        self.assertEqual(sw._prefijar_xlfn('=IFS(A1>1,"IFS(",2)'), '=_xlfn.IFS(A1>1,"IFS(",2)')
        self.assertEqual(sw._prefijar_xlfn('=SUM(A1)+STDEV.S(A1:A3)'), '=SUM(A1)+_xlfn.STDEV.S(A1:A3)')
        self.assertEqual(sw._prefijar_xlfn('=IFERROR(A1,0)'), '=IFERROR(A1,0)')


class Hojas(unittest.TestCase):
    def test_xlsx_tipos_y_seguridad(self):
        filas = [["a", 1, True, None], ["=== t ===", 2.5, False, "x"], ['=WEBSERVICE("http://e")', "=SUM(B2:B3)", "=IFS(B2>1,1,0)", float("nan")]]
        r = sw.crear_hoja_calculo("Ventas/2025: Q1?", ["c1", 2024, "c3", "c4"], filas, "tipos", "ambos")
        self.assertTrue(r["ok"], r)
        ws = load_workbook(r["archivos"]["xlsx"]["path"]).active
        self.assertEqual(ws.title, "Ventas_2025_ Q1_")
        self.assertEqual(ws["C2"].value, True); self.assertEqual(ws["C2"].data_type, "b")
        self.assertEqual((ws["A3"].value, ws["A3"].data_type), ("=== t ===", "s"))
        self.assertEqual(ws["A4"].data_type, "s")  # WEBSERVICE como texto
        self.assertEqual(ws["B4"].value, "=SUM(B2:B3)"); self.assertEqual(ws["B4"].data_type, "f")
        self.assertEqual(ws["C4"].value, "=_xlfn.IFS(B2>1,1,0)")
        self.assertEqual(ws["B1"].value, "2024")
        self.assertEqual(ws.freeze_panes, "A2")
        self.assertTrue(any("WEBSERVICE" in a for a in r["avisos"]))
        ods = zip_text(r["archivos"]["ods"]["path"], "content.xml")
        self.assertIn('table:formula="of:=SUM([.B2:.B3])"', ods)
        self.assertIn('office:boolean-value="true"', ods)
        self.assertNotIn("table:formula=\"of:=WEBSERVICE", ods)

    def test_filas_largas_avisan_y_limites(self):
        r = sw.crear_hoja_calculo("H", ["a"], [[1, 2, 3]], "largas")
        self.assertTrue(r["ok"]); self.assertTrue(any("descart" in a for a in r["avisos"]))
        self.assertFalse(sw.crear_hoja_calculo("H", ["a"] * (common.MAX_COLUMNAS + 1), [], "x")["ok"])
        self.assertFalse(sw.crear_hoja_calculo("H", ["a"], [], "x", "csv")["ok"])

    def test_celda_larga_se_trunca(self):
        r = sw.crear_hoja_calculo("H", ["a"], [["x" * 40000]], "larga")
        self.assertEqual(len(load_workbook(r["archivos"]["xlsx"]["path"]).active["A2"].value), common.MAX_CHARS_CELDA)


class Descargas(unittest.TestCase):
    def tearDown(self): common.configurar_descargas(None, None)

    def test_enlaces_sin_y_con_token(self):
        self.assertIsNone(common.url_descarga("a.docx"))
        common.configurar_descargas("http://127.0.0.1:1234", None)
        self.assertEqual(common.url_descarga("año.docx"), "http://127.0.0.1:1234/files/a%C3%B1o.docx")
        r = ww.crear_documento_texto("T", [], "enlace")
        f = r["archivos"]["docx"]
        self.assertTrue(f["enlace_markdown"].startswith("[⬇ Descargar enlace"))
        self.assertIn('download="', f["boton_html"])
        common.configurar_descargas("http://127.0.0.1:1234", "tok")
        u = common.url_descarga("a.docx")
        self.assertIn("sig=", u); self.assertIn("exp=", u)


class Utf8(unittest.TestCase):
    SRC = str(Path(__file__).resolve().parent.parent / "src")

    def test_salida_con_tildes_en_entorno_sin_utf8(self):
        """Antes el servidor moría con UnicodeEncodeError en consolas cp1252 / locale C."""
        env = {k: v for k, v in os.environ.items() if k not in ("PYTHONUTF8", "LANG", "LC_ALL")}
        env.update(LC_ALL="C", PYTHONCOERCECLOCALE="0", PYTHONUTF8="0", PYTHONIOENCODING="ascii",
                   MCP_OFFICE_HOME=str(Path(TMP) / "home"), MCP_OFFICE_OUTPUT_DIR=str(Path(TMP) / "out"))
        code = "import sys; sys.path.insert(0, sys.argv[1]); import common; common.configurar_utf8(); print('Autenticaci\\u00f3n \\u2b07 \\u00f1and\\u00fa'); print('err \\u00f1', file=sys.stderr)"
        r = subprocess.run([sys.executable, "-c", code, self.SRC], env=env, capture_output=True)
        self.assertEqual(r.returncode, 0, r.stderr.decode("utf-8", "replace"))
        self.assertIn("Autenticación ⬇ ñandú", r.stdout.decode("utf-8"))

    def test_env_file_con_bom_y_prioridad_del_entorno(self):
        f = Path(TMP) / "x.env"
        f.write_bytes("\ufeff# comentario\nMCP_OFFICE_TEST_A=ñandú\nMCP_OFFICE_TEST_B='q'\nOTRA=1\n".encode("utf-8"))
        os.environ["MCP_OFFICE_TEST_B"] = "ya-definida"
        try:
            self.assertEqual(common.cargar_env_file(f), 1)
            self.assertEqual(os.environ["MCP_OFFICE_TEST_A"], "ñandú")
            self.assertEqual(os.environ["MCP_OFFICE_TEST_B"], "ya-definida")
            self.assertNotIn("OTRA", os.environ)
        finally:
            for k in ("MCP_OFFICE_TEST_A", "MCP_OFFICE_TEST_B"): os.environ.pop(k, None)

    def test_mcp_json_utf8_y_con_bom(self):
        s = port_manager.reservar_puerto_y_guardar_config(); port = s.getsockname()[1]; s.close()
        raw = port_manager.MCP_JSON_PATH.read_bytes()
        self.assertNotIn(b"\r\n", raw); raw.decode("utf-8")
        port_manager.MCP_JSON_PATH.write_bytes(b"\xef\xbb\xbf" + raw)  # guardado con Notepad
        self.assertEqual(port_manager.load_existing_port(), port)

    def test_nombre_unicode_en_disco_y_descarga(self):
        r = ww.crear_documento_texto("Año ñ", [{"subtitulo": "Ü", "contenido": "日本語 ✓"}], "Ñandú ü 日本")
        self.assertTrue(r["ok"], r)
        self.assertTrue(Path(r["archivos"]["docx"]["path"]).is_file())
        self.assertIn("日本語 ✓", [p.text for p in Document(r["archivos"]["docx"]["path"]).paragraphs])


class Multiplataforma(unittest.TestCase):
    def test_rama_windows_no_usa_fchmod_ni_os_open_de_directorio(self):
        orig_win, orig_fchmod, orig_dir = common._es_windows, getattr(os, "fchmod", None), common.OUTPUT_DIR
        try:
            common.OUTPUT_DIR = Path(TMP) / "win-out"
            common._es_windows = lambda: True
            if orig_fchmod: os.fchmod = lambda *a: (_ for _ in ()).throw(AssertionError("fchmod en rama Windows"))
            self.assertEqual(common.ensure_output_dir(), common.OUTPUT_DIR)
            self.assertTrue(common.OUTPUT_DIR.is_dir())
        finally:
            common._es_windows, common.OUTPUT_DIR = orig_win, orig_dir
            if orig_fchmod: os.fchmod = orig_fchmod

    def test_raiz_y_salida_por_defecto_dentro_de_la_carpeta_del_servidor(self):
        """Sin variables, la carpeta es la que contiene src/ y la salida va dentro (nada en /tmp compartido)."""
        env = {k: v for k, v in os.environ.items() if not k.startswith("MCP_OFFICE_")}
        src = Path(__file__).resolve().parent.parent / "src"
        code = ("import sys; sys.path.insert(0, sys.argv[1]); import common, pathlib; "
                "r = pathlib.Path(sys.argv[1]).parent.resolve(); "
                "print(common.PROJECT_ROOT == r, common.OUTPUT_DIR == r / 'output', common.ENV_FILE == r / 'mcp-office.env')")
        r = subprocess.run([sys.executable, "-c", code, str(src)], env=env, capture_output=True, text=True, cwd=tempfile.gettempdir())
        self.assertEqual(r.stdout.strip(), "True True True", r.stderr)

    def test_reemplazo_con_reintentos_y_mensaje_claro(self):
        d = Path(TMP) / "rep"; d.mkdir(exist_ok=True)
        a, b = d / "a", d / "b"; a.write_text("x"); b.write_text("y")
        llamadas = {"n": 0}; orig = os.replace
        def falla_dos_veces(x, y):
            llamadas["n"] += 1
            if llamadas["n"] < 3: raise PermissionError("abierto")
            return orig(x, y)
        os.replace = falla_dos_veces
        try: common._reemplazar(a, b)
        finally: os.replace = orig
        self.assertEqual(llamadas["n"], 3); self.assertEqual(b.read_text(), "x")
        os.replace = lambda *_: (_ for _ in ()).throw(PermissionError("abierto"))
        try:
            with self.assertRaises(common.DocumentoError): common._reemplazar(b, d / "c", intentos=2)
        finally: os.replace = orig


def _cargar_install():
    spec = importlib.util.spec_from_file_location("install_mod", Path(__file__).resolve().parent.parent / "install.py")
    m = importlib.util.module_from_spec(spec); spec.loader.exec_module(m); return m


class Instalador(unittest.TestCase):
    def setUp(self):
        self.i = _cargar_install(); self.root = Path("/home/u/IA/MCP/office")
        self.home = Path(tempfile.mkdtemp(prefix="inst-home-", dir=TMP))
        self._env = {k: os.environ.get(k) for k in ("HOME", "USERPROFILE", "IA_DIR")}
        os.environ["HOME"] = os.environ["USERPROFILE"] = str(self.home); os.environ.pop("IA_DIR", None)

    def tearDown(self):
        for k, v in self._env.items():
            if v is None: os.environ.pop(k, None)
            else: os.environ[k] = v

    def test_unidad_systemd_sin_ajustes_de_entorno(self):
        u = self.i.unidad_systemd(self.root, self.root / ".venv/bin/python")
        self.assertIn("ExecStart=/home/u/IA/MCP/office/.venv/bin/python -X utf8 /home/u/IA/MCP/office/src/server.py", u)
        self.assertIn("UMask=0077", u)
        self.assertNotIn("EnvironmentFile", u); self.assertNotIn("MCP_OFFICE", u)  # la configuración vive en el .env

    def test_plist_launchd_valido(self):
        d = plistlib.loads(self.i.plist_launchd(self.root, self.root / ".venv/bin/python", Path("/x/log")))
        self.assertEqual(d["ProgramArguments"][1:3], ["-X", "utf8"]); self.assertTrue(d["RunAtLoad"])
        self.assertEqual(d["Label"], "com.mcp-office.server"); self.assertEqual(list(d["EnvironmentVariables"]), ["PYTHONUNBUFFERED"])

    def test_schtasks_y_vbs(self):
        pyw = Path("C:/Users/José/IA/MCP/office/.venv/Scripts/pythonw.exe")
        c = self.i.comando_schtasks(Path("C:/Users/José/IA/MCP/office"), pyw)
        self.assertEqual(c[:2], ["schtasks", "/Create"]); self.assertIn("ONLOGON", c); self.assertIn("-X utf8", c[c.index("/TR") + 1])
        self.assertIn("José", self.i.vbs_inicio(Path("C:/Users/José/office"), pyw))

    def test_venv_python_segun_so(self):
        self.assertTrue(str(self.i.venv_python(self.root)).replace("\\", "/").endswith(("bin/python", "Scripts/python.exe")))

    def test_ia_dir_se_respeta(self):
        self.assertEqual(self.i.raiz_por_defecto(), self.home / "IA" / "MCP" / "office")
        os.environ["IA_DIR"] = str(self.home / "otro")
        self.assertEqual(self.i.raiz_por_defecto(), self.home / "otro" / "MCP" / "office")

    def test_env_conserva_comentarios_y_no_pisa_el_token(self):
        f = self.home / "x.env"
        f.write_bytes("\ufeff# mi nota\nMCP_OFFICE_TOKEN=abc\nOTRA=1\n".encode("utf-8"))
        self.assertEqual(self.i.escribir_env(f, {"MCP_OFFICE_TOKEN": "nuevo", "MCP_OFFICE_OUTPUT_DIR": "/d"}), ["MCP_OFFICE_OUTPUT_DIR"])
        self.assertEqual(self.i.leer_env(f), {"MCP_OFFICE_TOKEN": "abc", "OTRA": "1", "MCP_OFFICE_OUTPUT_DIR": "/d"})
        self.assertIn("# mi nota", f.read_text(encoding="utf-8"))
        self.i.escribir_env(f, {"MCP_OFFICE_TOKEN": "nuevo"}, sobrescribir=True)
        self.assertEqual(self.i.leer_env(f)["MCP_OFFICE_TOKEN"], "nuevo")
        if os.name != "nt": self.assertEqual(stat.S_IMODE(f.stat().st_mode), 0o600)

    def test_configurar_env_reinstalar_no_regenera_el_token(self):
        root = self.home / "root"; root.mkdir()
        self.i.configurar_env(root, True, {})
        t1 = self.i.leer_env(root / "mcp-office.env")["MCP_OFFICE_TOKEN"]
        self.assertEqual(len(t1), 48)
        self.i.configurar_env(root, True, {})
        self.assertEqual(self.i.leer_env(root / "mcp-office.env")["MCP_OFFICE_TOKEN"], t1)

    def test_ajustes_de_unidad_systemd(self):
        envf = self.home / "viejo.env"; envf.write_text("MCP_OFFICE_TOKEN=tok\n", encoding="utf-8")
        unidad = f'[Service]\nEnvironment=PYTHONUNBUFFERED=1\nEnvironment="MCP_OFFICE_OUTPUT_DIR=/datos/docs"\nEnvironmentFile=-{envf}\n'
        a = self.i.ajustes_de_unidad(unidad)
        self.assertEqual((a["MCP_OFFICE_OUTPUT_DIR"], a["MCP_OFFICE_TOKEN"]), ("/datos/docs", "tok"))
        self.assertEqual(self.i.filtrar_ajustes({**a, "MCP_OFFICE_HOME": "/x", "MCP_OFFICE_OUTPUT_DIR": "/tmp/mcp-office"}),
                         {"MCP_OFFICE_TOKEN": "tok"})  # la salida por defecto antigua y HOME no se trasladan

    @unittest.skipIf(os.name == "nt" or sys.platform == "darwin", "migración de systemd (Linux)")
    def test_migracion_linux_quita_unidad_y_rescata_ajustes(self):
        d = self.home / ".config" / "systemd" / "user"; d.mkdir(parents=True)
        (self.home / ".config" / "mcp-office.env").write_text("MCP_OFFICE_TOKEN=viejo\n", encoding="utf-8")
        u = d / "mcp-office.service"
        u.write_text(f"[Service]\nEnvironment=MCP_OFFICE_OUTPUT_DIR=/datos/docs\nEnvironmentFile=-{self.home}/.config/mcp-office.env\n", encoding="utf-8")
        ajustes = self.i.quitar_servicios_antiguos()
        self.assertFalse(u.exists())
        self.assertEqual(ajustes, {"MCP_OFFICE_OUTPUT_DIR": "/datos/docs", "MCP_OFFICE_TOKEN": "viejo"})
        self.i.archivar_env_antiguo()
        self.assertTrue((self.home / ".config" / "mcp-office.env.migrado").exists())  # no se borra
        self.assertEqual(self.i.quitar_servicios_antiguos(), {})  # idempotente

    def test_desinstalar_pide_confirmacion_si_hay_documentos(self):
        root = self.home / "IA" / "MCP" / "office"; (root / "output").mkdir(parents=True)
        (root / "output" / "a.docx").write_bytes(b"x")
        with self.assertRaises(SystemExit): self.i.desinstalar(root, False)
        self.assertTrue(root.exists())
        cwd = os.getcwd()
        try: self.i.desinstalar(root, True)
        finally: os.chdir(cwd)
        self.assertFalse(root.exists())

    def test_lanzadores_cumplen_el_contrato(self):
        base = Path(__file__).resolve().parent.parent
        sh = (base / "start-mcp-office.sh").read_text(encoding="utf-8")
        bat = (base / "start-mcp-office.bat").read_text(encoding="utf-8")
        self.assertTrue(sh.startswith("#!/bin/sh\n"))
        self.assertIn('cd "$(dirname "$0")" || exit 1', sh)
        self.assertIn('exec ./.venv/bin/python -X utf8 src/server.py "$@"', sh)
        self.assertIn('cd /d "%~dp0"', bat)
        self.assertIn('".venv\\Scripts\\python.exe" -X utf8 src\\server.py %*', bat)
        self.assertNotIn("pythonw", bat)
        self.assertIn("\r\n", (base / "start-mcp-office.bat").read_bytes().decode("utf-8"))
        codigo_sh = "\n".join(l for l in sh.splitlines() if not l.lstrip().startswith("#"))
        codigo_bat = "\n".join(l for l in bat.splitlines() if not l.lower().lstrip().startswith("rem"))
        for prohibido in ("nohup", "setsid", "daemon", " &\n", "sudo", "read "):
            self.assertNotIn(prohibido, codigo_sh + "\n")
        for prohibido in ("pause", "start ", "sudo"):
            self.assertNotIn(prohibido, codigo_bat.lower())


class Puerto(unittest.TestCase):
    def test_socket_reservado_y_mcp_json(self):
        s = port_manager.reservar_puerto_y_guardar_config()
        try:
            port = s.getsockname()[1]
            self.assertTrue(port_manager.PORT_MIN <= port <= port_manager.PORT_MAX)
            self.assertEqual(port_manager.load_existing_port(), port)
            self.assertFalse(port_manager.is_port_free("127.0.0.1", port))  # ya está ocupado (por nosotros)
            if os.name != "nt":
                self.assertEqual(stat.S_IMODE(os.stat(port_manager.MCP_JSON_PATH).st_mode), 0o600)
        finally:
            s.close()

    def test_puerto_anterior_ocupado_elige_otro_y_actualiza_mcp_json(self):
        s1 = port_manager.reservar_puerto_y_guardar_config(); p = s1.getsockname()[1]; s1.close()
        bloqueo = port_manager._bind("127.0.0.1", p)  # otro proceso ocupa el puerto previo
        self.assertIsNotNone(bloqueo)
        try:
            s2 = port_manager.reservar_puerto_y_guardar_config()
            try:
                nuevo = s2.getsockname()[1]
                self.assertNotEqual(nuevo, p)
                import json
                cfg = json.loads(port_manager.MCP_JSON_PATH.read_text(encoding="utf-8"))
                self.assertEqual((cfg["port"], cfg["url"]), (nuevo, f"http://127.0.0.1:{nuevo}/mcp"))
            finally: s2.close()
        finally: bloqueo.close()

    def test_reutiliza_el_puerto_anterior(self):
        s1 = port_manager.reservar_puerto_y_guardar_config(); p = s1.getsockname()[1]; s1.close()
        s2 = port_manager.reservar_puerto_y_guardar_config()
        try: self.assertEqual(s2.getsockname()[1], p)
        finally: s2.close()


class Contrato(unittest.TestCase):
    """Requisitos del contrato de servidores MCP de KASAII."""
    SRC = str(Path(__file__).resolve().parent.parent / "src")

    def setUp(self):
        port_manager.PROJECT_ROOT.mkdir(parents=True, exist_ok=True)
        self.p = port_manager.MCP_JSON_PATH
        if self.p.exists(): self.p.unlink()

    def leer(self): return json.loads(self.p.read_text(encoding="utf-8"))

    def test_mcp_json_conserva_enabled_y_claves_desconocidas(self):
        self.p.write_text(json.dumps({"enabled": False, "mi_clave": {"x": 1}, "name": "viejo", "schema": 1,
                                      "auth": {"type": "bearer", "token_env": "X"}}), encoding="utf-8")
        port_manager.write_mcp_json(12345, auth_bearer=False)
        d = self.leer()
        self.assertIs(d["enabled"], False); self.assertEqual(d["mi_clave"], {"x": 1})
        self.assertNotIn("auth", d)  # sin token no se declara auth (KASAII solo admite bearer)
        self.assertNotIn("schema", d)
        self.assertEqual((d["name"], d["url"], d["port"]), ("office", "http://127.0.0.1:12345/mcp", 12345))
        self.assertEqual(set(d["display_name"]), {"es", "en", "fr", "it"})
        self.assertEqual(set(d["description"]), {"es", "en", "fr", "it"})
        self.assertTrue(d["icon"])
        port_manager.write_mcp_json(12346, auth_bearer=True)
        d = self.leer()
        self.assertEqual(d["auth"], {"type": "bearer", "token_env": "MCP_OFFICE_TOKEN"})
        self.assertIs(d["enabled"], False); self.assertEqual(d["port"], 12346)

    def test_enabled_true_por_defecto_y_json_corrupto(self):
        port_manager.write_mcp_json(12345); self.assertIs(self.leer()["enabled"], True)
        self.p.write_text("{ esto no es json", encoding="utf-8")
        port_manager.write_mcp_json(12347); self.assertEqual(self.leer()["port"], 12347)
        self.assertEqual(list(port_manager.PROJECT_ROOT.glob(".mcp.json.*.tmp")), [])  # sin temporales

    def test_puerto_previo_se_lee_de_la_url_si_falta_port(self):
        self.p.write_text(json.dumps({"url": "http://127.0.0.1:23456/mcp"}), encoding="utf-8")
        self.assertEqual(port_manager.load_existing_port(), 23456)

    def test_bloqueo_de_instancia_unica(self):
        ruta = Path(TMP) / "t.lock"
        self.assertFalse(common.hay_instancia_en_marcha(ruta))
        fh = common._intentar_bloqueo(ruta); self.assertIsNotNone(fh)
        try:
            self.assertTrue(common.hay_instancia_en_marcha(ruta))
            self.assertIsNone(common._intentar_bloqueo(ruta))
        finally: fh.close()
        self.assertFalse(common.hay_instancia_en_marcha(ruta))

    def test_limpia_restos_de_una_parada_brusca(self):
        out = common.ensure_output_dir()
        (out / ".tmp-1-ab-x.docx").write_bytes(b"medio"); (out / "vacio.docx").write_bytes(b""); (out / "bueno.docx").write_bytes(b"ok")
        (port_manager.PROJECT_ROOT / ".mcp.json.99.tmp").write_text("{", encoding="utf-8")
        self.assertEqual(common.limpiar_restos(), 3)
        self.assertEqual(sorted(f.name for f in out.iterdir() if f.name.endswith(".docx")), ["bueno.docx"])

    def _arrancar(self, home):
        env = {k: v for k, v in os.environ.items() if not k.startswith("MCP_OFFICE_")}
        env.update(MCP_OFFICE_HOME=str(home), PYTHONUNBUFFERED="1")
        return subprocess.Popen([sys.executable, "-X", "utf8", str(Path(self.SRC) / "server.py")], env=env,
                                stdout=subprocess.PIPE, stderr=subprocess.STDOUT, cwd=str(home))

    def _esperar_listo(self, proc, home):
        cfg = Path(home) / "mcp.json"
        for _ in range(100):
            if cfg.exists() or proc.poll() is not None: break
            time.sleep(0.2)
        self.assertIsNone(proc.poll(), "el servidor se cerró al arrancar")
        puerto = json.loads(cfg.read_text(encoding="utf-8"))["port"]
        for _ in range(50):  # KASAII da el servidor por listo cuando el puerto acepta TCP
            try:
                socket.create_connection(("127.0.0.1", puerto), timeout=0.5).close(); return puerto
            except OSError: time.sleep(0.1)
        self.fail("el puerto de mcp.json no responde")

    def test_segunda_instancia_sale_con_error_claro_y_kill_no_deja_bloqueo(self):
        home = Path(tempfile.mkdtemp(prefix="inst2-", dir=TMP))
        p1 = self._arrancar(home)
        try:
            puerto = self._esperar_listo(p1, home)
            p2 = self._arrancar(home)
            salida = p2.communicate(timeout=60)[0].decode("utf-8", "replace")
            self.assertEqual(p2.returncode, 1, salida)
            self.assertIn("ya hay otra instancia", salida); self.assertIn(str(puerto), salida)
            self.assertEqual(json.loads((home / "mcp.json").read_text(encoding="utf-8"))["port"], puerto)  # no lo tocó
            # parada brusca (SIGKILL / taskkill /F): el bloqueo lo libera el sistema y un arranque nuevo funciona
            (home / "output").mkdir(exist_ok=True); (home / "output" / "vacio.xlsx").write_bytes(b"")
            p1.kill(); p1.wait(10)
            p3 = self._arrancar(home)
            try:
                self._esperar_listo(p3, home)
                self.assertFalse((home / "output" / "vacio.xlsx").exists())  # resto limpiado
            finally:
                p3.kill(); p3.wait(10)
        finally:
            p1.kill(); p1.wait(10)


class Servidor(unittest.TestCase):
    """Arranca el servidor real (con token) y lo usa con un cliente MCP."""

    def test_extremo_a_extremo_con_token(self):
        import socket, urllib.request, urllib.error
        import uvicorn
        import server

        sock = port_manager.reservar_puerto_y_guardar_config(auth_bearer=True)
        port = sock.getsockname()[1]
        app = server.BearerAuthMiddleware(server.mcp.streamable_http_app(host="127.0.0.1"), "secreto")
        srv = uvicorn.Server(uvicorn.Config(app, log_level="warning"))
        srv.install_signal_handlers = lambda: None
        th = threading.Thread(target=lambda: srv.run(sockets=[sock]), daemon=True); th.start()
        for _ in range(50):
            if srv.started: break
            time.sleep(0.1)
        url = f"http://127.0.0.1:{port}/mcp"
        try:
            req = urllib.request.Request(url, data=b"{}", headers={"Content-Type": "application/json"}, method="POST")
            with self.assertRaises(urllib.error.HTTPError) as cm: urllib.request.urlopen(req, timeout=5)
            self.assertEqual(cm.exception.code, 401)
            req.add_header("Authorization", "Bearer incorrecto")
            with self.assertRaises(urllib.error.HTTPError) as cm: urllib.request.urlopen(req, timeout=5)
            self.assertEqual(cm.exception.code, 401)

            # Con el token correcto el SDK debe poder inicializar: se comprueba vía POST initialize.
            init = b'{"jsonrpc":"2.0","id":1,"method":"initialize","params":{"protocolVersion":"2025-03-26","capabilities":{},"clientInfo":{"name":"t","version":"1"}}}'
            ok = urllib.request.Request(url, data=init, headers={"Content-Type": "application/json", "Accept": "application/json, text/event-stream", "Authorization": "Bearer secreto"}, method="POST")
            self.assertEqual(urllib.request.urlopen(ok, timeout=5).status, 200)
        finally:
            srv.should_exit = True; th.join(5); sock.close()


class MarkdownYRespuestas(unittest.TestCase):
    def test_markdown_en_docx(self):
        r = ww.crear_documento_texto("**Informe** v1", [{"subtitulo": "## Resumen", "contenido":
            "Texto con **negrita** y *cursiva*.\n\n- uno\n- **dos**\n\n1. primero\n2. segundo\n\n### Detalle\nfin"}], "md_docx", "docx")
        d = Document(r["archivos"]["docx"]["path"])
        textos = [p.text for p in d.paragraphs]
        self.assertFalse(any("**" in x or x.startswith("- ") for x in textos), textos)
        self.assertIn("Informe v1", textos)
        p = next(p for p in d.paragraphs if p.text.startswith("Texto con"))
        self.assertEqual([(r.text, r.bold, r.italic) for r in p.runs if r.bold or r.italic],
                         [("negrita", True, None), ("cursiva", None, True)])
        self.assertEqual(sum(p.style.name == "List Bullet" for p in d.paragraphs), 2)
        self.assertTrue(any(x.startswith("1.") and x.endswith("primero") for x in textos))

    def test_markdown_en_odt(self):
        r = ww.crear_documento_texto("T", [{"subtitulo": "S", "contenido": "a **b** *c*\n\n- x\n1. y"}], "md_odt", "odt")
        x = zip_text(r["archivos"]["odt"]["path"], "content.xml")
        self.assertNotIn("**", x); self.assertIn("text:span", x)
        self.assertIn("•", x)

    def test_asteriscos_sueltos_se_respetan(self):
        r = ww.crear_documento_texto("T", [{"subtitulo": "", "contenido": "2 * 3 * 4 = 24 y snake_case_name"}], "md_raro", "docx")
        self.assertIn("2 * 3 * 4 = 24 y snake_case_name", [p.text for p in Document(r["archivos"]["docx"]["path"]).paragraphs])

    def test_hyperlink_solo_literal(self):
        import sheet_writer as sw
        self.assertTrue(sw.analizar_formula('=HYPERLINK("https://example.org","web")')[0])  # dirección literal: permitida
        ok, motivo = sw.analizar_formula('=HYPERLINK("a"&A2,"web")')
        self.assertFalse(ok); self.assertIn("HYPERLINK", motivo)
        self.assertFalse(sw.analizar_formula("=HYPERLINK(B2)")[0])
        self.assertTrue(sw.analizar_formula("=SUM(A1:A3)")[0])

    def test_respuesta_compacta(self):
        import common
        full = ww.crear_documento_texto("T", [], "compacta", "ambos")
        c = common.respuesta_compacta(full)
        self.assertEqual(set(c), {"ok", "archivos", "nota"})
        for info in c["archivos"].values():
            self.assertLessEqual(set(info), {"nombre", "url", "enlace_markdown", "renombrado"})
        self.assertLess(len(json.dumps(c)), 600)


class Idiomas(unittest.TestCase):
    """Cuatro idiomas (es/en/fr/it): contrato KASAII."""

    def test_ficheros_completos(self):
        r = subprocess.run([sys.executable, str(Path(__file__).resolve().parent.parent / "scripts" / "check_i18n.py")],
                           capture_output=True, text=True, encoding="utf-8")
        self.assertEqual(r.returncode, 0, r.stdout + r.stderr)

    def test_traduccion_y_respaldo(self):
        import i18n
        self.assertEqual(i18n.t("No encontrado", "es"), "No encontrado")
        self.assertEqual(i18n.t("No encontrado", "en"), "Not found")
        self.assertEqual(i18n.t("No encontrado", "fr"), "Introuvable")
        self.assertEqual(i18n.t("No encontrado", "it"), "Non trovato")
        self.assertEqual(i18n.t("No encontrado", "de"), "Not found")        # idioma desconocido -> inglés
        self.assertEqual(i18n.t("texto sin traducir {x}", "fr", x=1), "texto sin traducir 1")  # -> español
        self.assertEqual(i18n.t("Demasiadas filas ({n}); máximo {maximo}.", "it", n=5, maximo=3), "Troppe righe (5); massimo 3.")

    def test_idioma_de_cabeceras(self):
        import i18n
        self.assertEqual(i18n.idioma_de_cabeceras({"x-kasaii-lang": "fr"}), "fr")
        self.assertEqual(i18n.idioma_de_cabeceras({"x-kasaii-lang": "it-IT", "accept-language": "fr"}), "it")
        self.assertEqual(i18n.idioma_de_cabeceras({"accept-language": "de;q=0.9, fr-FR;q=0.8"}), "fr")
        self.assertEqual(i18n.idioma_de_cabeceras({"accept-language": "de"}), "en")
        self.assertEqual(i18n.idioma_de_cabeceras({}), "es")  # KASAII_LANG=es en estas pruebas

    def test_mcp_json_con_tablas_por_idioma(self):
        ruta = port_manager.write_mcp_json(12346, False)
        d = json.loads(ruta.read_text(encoding="utf-8"))
        self.assertEqual(d["display_name"]["fr"], "Office")
        self.assertIn("hors ligne", d["description"]["fr"])
        self.assertEqual(d["icon"], "📄")

    def test_herramienta_responde_en_el_idioma_de_la_llamada(self):
        import asyncio, socket, uvicorn, httpx2, mcp
        from mcp.client.streamable_http import streamable_http_client
        import server

        sock = socket.socket(); sock.bind(("127.0.0.1", 0)); sock.listen(5); port = sock.getsockname()[1]
        srv = uvicorn.Server(uvicorn.Config(server.mcp.streamable_http_app(host="127.0.0.1"), log_level="error"))
        srv.install_signal_handlers = lambda: None
        th = threading.Thread(target=lambda: srv.run(sockets=[sock]), daemon=True); th.start()
        for _ in range(50):
            if srv.started: break
            time.sleep(0.1)
        estado = {"lang": "fr"}

        async def hook(request): request.headers["x-kasaii-lang"] = estado["lang"]

        async def main():
            hc = httpx2.AsyncClient(event_hooks={"request": [hook]}, timeout=10,
                                    headers={"Accept": "application/json, text/event-stream"})
            salida = {}
            async with mcp.Client(streamable_http_client(f"http://127.0.0.1:{port}/mcp", http_client=hc)) as c:
                for lang in ("fr", "it", "en", "es"):
                    estado["lang"] = lang
                    r = await c.call_tool("crear_hoja_calculo_tool", {"columnas": ["A"], "filas": [[1, 2]],
                                                                       "nombre_archivo": "idioma_" + lang})
                    sc = r.structured_content or {}
                    salida[lang] = sc.get("result", sc) if isinstance(sc.get("result", sc), dict) else sc
            return salida
        try:
            res = asyncio.run(main())
        finally:
            srv.should_exit = True; th.join(5); sock.close()
        avisos = {l: " ".join(v.get("avisos", [])) for l, v in res.items()}
        self.assertIn("valeurs", avisos["fr"]); self.assertIn("valori", avisos["it"])
        self.assertIn("values", avisos["en"]); self.assertIn("valores", avisos["es"])


if __name__ == "__main__":
    try:
        unittest.main(verbosity=2)
    finally:
        shutil.rmtree(TMP, ignore_errors=True)
