🇪🇸 [Español](README.md) · 🇬🇧 [English](README.en.md) · 🇫🇷 [Français](README.fr.md) · 🇮🇹 [Italiano](README.it.md)

<p align="center"><img src="assets/icon.svg" width="96" alt="mcp-office"></p>

# mcp-office

MCP server that creates Word/LibreOffice documents and Excel/LibreOffice spreadsheets offline, for KASAII.

## What it does

Lets the AI hand you **text documents** (`.docx`, `.odt`) and **spreadsheets** (`.xlsx`, `.ods`) ready to open, with no internet and without Office or LibreOffice installed.

- Formulas are saved as formulas (and translated for `.ods`); dangerous ones (`WEBSERVICE`, DDE, external references…) are saved as text with a warning.
- It never overwrites a file unless asked, and saves atomically in a private folder of your user.
- Every reply includes a **download link** (signed and expiring when a token is set).
- Works with file names containing accents, ñ, non-Latin characters…
- Replies and warnings come in KASAII's language: Spanish, English, French or Italian.

## Screenshots

![Generated text document](assets/screenshot-1.png)
![Generated spreadsheet](assets/screenshot-2.png)

## Installing from the KASAII store

Open KASAII, go to the MCP server store, find **Office** and press **Install**. Nothing needs configuring: when it finishes, press ▶ in 🧠 → MCP servers.

## Manual installation

You need Python 3.10 or newer (on Debian/Ubuntu: `sudo apt install python3 python3-venv`). The installer does not use `sudo`, asks nothing and leaves the server in `~/IA/MCP/office/` (or `$IA_DIR/MCP/office/`).

**Linux / macOS**

```sh
git clone https://github.com/maxlinux2000/mcp-office.git
cd mcp-office
./install.sh            # installs into ~/IA/MCP/office
```

**Windows (PowerShell)**

```powershell
git clone https://github.com/maxlinux2000/mcp-office.git
cd mcp-office
powershell -ExecutionPolicy Bypass -File install.ps1
```

Useful options: `--home PATH` (another folder), `--token` (generates a Bearer token), `--service` (registers a startup service; only for use without KASAII), `-y` (non-interactive), `--uninstall` (removes everything). Running the installer again **updates** it without losing your settings or your documents. With KASAII:

```sh
kasaii mcp list
kasaii mcp start office
kasaii mcp stop office
```

Without KASAII you can start it with `./start-mcp-office.sh` (Windows: `start-mcp-office.bat`); a free port is chosen automatically and written to `mcp.json`.

## Initial setup

No prior setup is needed. Optional settings go in `mcp-office.env`, inside the server folder (never in `/tmp` or `~/.config`):

| Variable | Purpose |
|---|---|
| `MCP_OFFICE_TOKEN` | Optional Bearer token; if present, MCP requests must carry it and download links are signed. |
| `MCP_OFFICE_OUTPUT_DIR` | Output folder (default `output/`, inside the server folder). |
| `MCP_OFFICE_PORT_MAX` | Last port tried when looking for a free one (the first is 10001). |

The language is set by KASAII (`KASAII_LANG`, or the `X-Kasaii-Lang` header of each call).

## Tools

| Tool | What it does |
|---|---|
| `crear_documento_texto_tool` | Creates a `.docx` and/or `.odt` with a title and sections. |
| `crear_hoja_calculo_tool` | Creates an `.xlsx` and/or `.ods` with columns, rows and formulas. |
| `listar_documentos_generados` | Lists the generated documents, with their download link. |

More details (limits, supported formulas, security) in [`docs/`](docs/) *(in Spanish)*.

## Requirements

- Systems: Linux, macOS and Windows, on x64 and ARM64 processors.
- Python 3.10 or newer. The dependencies (`mcp`, `python-docx`, `openpyxl`, `odfpy`, `pydantic`) install themselves into `.venv/`; all have prebuilt packages for these platforms (`odfpy` is pure Python).
- About 100 MB of disk and 250 MB of RAM. No other program and no internet connection are needed to use it (only to install).

## License

GPL-3.0-or-later. See [`LICENSE`](LICENSE) and [`THIRD_PARTY.md`](THIRD_PARTY.md).
