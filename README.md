🇪🇸 [Español](README.md) · 🇬🇧 [English](README.en.md) · 🇫🇷 [Français](README.fr.md) · 🇮🇹 [Italiano](README.it.md)

<p align="center"><img src="assets/icon.svg" width="96" alt="mcp-office"></p>

# mcp-office

Servidor MCP que crea documentos Word/LibreOffice y hojas de cálculo Excel/LibreOffice, sin conexión, para KASAII.

## Qué hace

Permite que la IA te entregue **documentos de texto** (`.docx`, `.odt`) y **hojas de cálculo** (`.xlsx`, `.ods`) listos para abrir, sin internet y sin tener Office ni LibreOffice instalados.

- Las fórmulas se guardan como fórmulas (y se traducen para `.ods`); las peligrosas (`WEBSERVICE`, DDE, referencias externas…) se guardan como texto y se avisa.
- Nunca sobrescribe un archivo salvo que se pida; los guarda de forma atómica en una carpeta privada de tu usuario.
- Cada respuesta incluye un **enlace de descarga** (con firma y caducidad si hay token).
- Funciona con nombres de archivo con tildes, ñ, caracteres no latinos…
- Las respuestas y avisos salen en el idioma de KASAII: español, inglés, francés o italiano.

## Capturas

![Documento de texto generado](assets/screenshot-1.png)
![Hoja de cálculo generada](assets/screenshot-2.png)

## Instalación desde la tienda de KASAII

Abre KASAII, entra en la tienda de servidores MCP, busca **Office** y pulsa **Instalar**. No hace falta configurar nada: al terminar, pulsa ▶ en 🧠 → Servidores MCP.

## Instalación a mano

Necesitas Python 3.10 o superior (en Debian/Ubuntu: `sudo apt install python3 python3-venv`). El instalador no usa `sudo`, no pregunta nada y deja el servidor en `~/IA/MCP/office/` (o en `$IA_DIR/MCP/office/`).

**Linux / macOS**

```sh
git clone https://github.com/maxlinux2000/mcp-office.git
cd mcp-office
./install.sh            # instala en ~/IA/MCP/office
```

**Windows (PowerShell)**

```powershell
git clone https://github.com/maxlinux2000/mcp-office.git
cd mcp-office
powershell -ExecutionPolicy Bypass -File install.ps1
```

Opciones útiles: `--home RUTA` (otra carpeta), `--token` (genera un token Bearer), `--service` (registra un servicio de arranque; solo para usarlo sin KASAII), `-y` (no interactivo), `--uninstall` (quita todo). Volver a ejecutar el instalador **actualiza** sin perder tu configuración ni tus documentos. Con KASAII:

```sh
kasaii mcp list
kasaii mcp start office
kasaii mcp stop office
```

Sin KASAII puedes arrancarlo con `./start-mcp-office.sh` (Windows: `start-mcp-office.bat`); el puerto libre se elige solo y se anota en `mcp.json`.

## Configuración inicial

No necesita configuración previa. Los ajustes opcionales van en `mcp-office.env`, dentro de la carpeta del servidor (nunca en `/tmp` ni en `~/.config`):

| Variable | Para qué sirve |
|---|---|
| `MCP_OFFICE_TOKEN` | Token Bearer opcional; si existe, las peticiones MCP deben llevarlo y los enlaces de descarga se firman. |
| `MCP_OFFICE_OUTPUT_DIR` | Carpeta de salida (por defecto `output/`, dentro de la carpeta del servidor). |
| `MCP_OFFICE_PORT_MAX` | Último puerto que se probará al buscar uno libre (el primero es 10001). |

El idioma lo pone KASAII (`KASAII_LANG`, o la cabecera `X-Kasaii-Lang` de cada llamada).

## Herramientas

| Herramienta | Qué hace |
|---|---|
| `crear_documento_texto_tool` | Crea un `.docx` y/o `.odt` con título y secciones. |
| `crear_hoja_calculo_tool` | Crea un `.xlsx` y/o `.ods` con columnas, filas y fórmulas. |
| `listar_documentos_generados` | Lista los documentos generados, con su enlace de descarga. |

Más detalles (límites, fórmulas admitidas, seguridad) en [`docs/`](docs/) *(en español)*.

## Requisitos

- Sistemas: Linux, macOS y Windows, en procesadores x64 y ARM64.
- Python 3.10 o superior. Las dependencias (`mcp`, `python-docx`, `openpyxl`, `odfpy`, `pydantic`) se instalan solas en `.venv/`; todas tienen paquetes precompilados para estas plataformas (`odfpy` es Python puro).
- Aproximadamente 100 MB de disco y 250 MB de RAM. No se necesita ningún otro programa ni conexión a internet para usarlo (solo para instalar).

## Licencia

GPL-3.0-or-later. Consulta [`LICENSE`](LICENSE) y [`THIRD_PARTY.md`](THIRD_PARTY.md).
