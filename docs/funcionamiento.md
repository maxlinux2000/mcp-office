# mcp-office: funcionamiento y límites *(documentación en español)*

Volver al [README](../README.md).

## Qué crea y dónde lo guarda

- Todo se guarda en `output/` (dentro de la carpeta del servidor) o en la ruta de `MCP_OFFICE_OUTPUT_DIR`.
- La carpeta es privada del usuario (permisos `0700` en Linux/macOS). Si es un enlace simbólico o pertenece a otro usuario, el servidor se niega a usarla.
- Los nombres de archivo se limpian (sin `/`, `..`, caracteres de control ni nombres reservados de Windows), pero conservan tildes, ñ y alfabetos no latinos.
- Si el archivo ya existe se guarda como `nombre_1`, `nombre_2`… salvo que se pida `sobrescribir=true`.
- El guardado es atómico: se escribe un temporal y se renombra; un fallo a medias nunca deja un archivo roto.

## Formato del texto (Markdown)

En los documentos de texto se convierte a formato real: `**negrita**`, `*cursiva*`, listas con `-`, `*` o `+`, listas numeradas (`1.` o `1)`) y títulos (`#` a `######`). Lo que no se reconoce (por ejemplo `2 * 3 * 4`) se deja tal cual.

## Límites

| Concepto | Máximo |
|---|---|
| Secciones por documento | 500 |
| Caracteres por documento | 2 000 000 |
| Filas por hoja | 50 000 |
| Columnas por hoja | 1 000 |
| Caracteres por celda | 32 767 (límite de Excel) |

## Fórmulas

- Un texto que empieza por `=` se guarda como fórmula si tiene forma de fórmula (paréntesis y comillas equilibrados).
- Las funciones modernas de Excel reciben el prefijo `_xlfn.` para que se abran bien.
- En `.ods` las fórmulas se traducen a la sintaxis de LibreOffice.
- **Se guardan como texto, con un aviso**, las fórmulas con funciones que ejecutan código o acceden a la red (`WEBSERVICE`, `CALL`, `REGISTER`, `EXEC`, `RTD`, `DDE`, `SHELL`, `IMPORTDATA`, `IMPORTXML`, `IMPORTHTML`, `IMPORTRANGE`, `IMPORTFEED`) y las referencias externas. `HYPERLINK` solo se admite con una dirección escrita literalmente (`=HYPERLINK("https://…","texto")`); si la dirección incluye celdas o texto compuesto (`=HYPERLINK("http://x/?"&A2)`) se guarda como texto, porque un clic enviaría el contenido de la celda a esa web.

## Descargas y seguridad

- El servidor escucha solo en `127.0.0.1`.
- Cada respuesta al modelo incluye solo el nombre, el `enlace_markdown` (apunta a `GET /files/<nombre>`) y los avisos, para gastar poco contexto.
- Si hay token (`MCP_OFFICE_TOKEN` en `mcp-office.env`), las peticiones MCP exigen `Authorization: Bearer <token>` y los enlaces de descarga llevan una firma HMAC con caducidad.
- Solo se sirven archivos regulares con extensión `.docx`, `.odt`, `.xlsx` o `.ods` situados directamente en la carpeta de salida.

## Puerto y `mcp.json`

Al arrancar, el servidor reserva un puerto libre (desde 10001) y **después** escribe `mcp.json` de forma atómica, conservando `enabled` y cualquier clave que no conozca. Si el puerto anterior sigue libre, lo reutiliza.

## Idiomas

El idioma de cada respuesta sale de la cabecera `X-Kasaii-Lang` de esa llamada (o `Accept-Language`); si no hay ninguna, de `KASAII_LANG`; si tampoco, inglés. Las traducciones están en `i18n/en.json`, `fr.json` y `it.json` con el texto en español como clave. `python scripts/check_i18n.py` falla si falta o sobra alguna.

## Desinstalar

`./install.sh --uninstall -y` (Windows: `install.ps1 -Uninstall -Yes`) para y borra la carpeta, incluidos los documentos de `output/`.
