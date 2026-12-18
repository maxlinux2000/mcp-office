🇪🇸 [Español](README.md) · 🇬🇧 [English](README.en.md) · 🇫🇷 [Français](README.fr.md) · 🇮🇹 [Italiano](README.it.md)

<p align="center"><img src="assets/icon.svg" width="96" alt="mcp-office"></p>

# mcp-office

Server MCP che crea offline documenti Word/LibreOffice e fogli di calcolo Excel/LibreOffice, per KASAII.

## Cosa fa

Permette all'IA di consegnarti **documenti di testo** (`.docx`, `.odt`) e **fogli di calcolo** (`.xlsx`, `.ods`) pronti da aprire, senza internet e senza Office o LibreOffice installati.

- Le formule vengono salvate come formule (e tradotte per `.ods`); quelle pericolose (`WEBSERVICE`, DDE, riferimenti esterni…) vengono salvate come testo con un avviso.
- Non sovrascrive mai un file se non richiesto, e salva in modo atomico in una cartella privata del tuo utente.
- Ogni risposta include un **link di download** (firmato e con scadenza se c'è un token).
- Funziona con nomi di file con accenti, ñ, caratteri non latini…
- Risposte e avvisi escono nella lingua di KASAII: spagnolo, inglese, francese o italiano.

## Schermate

![Documento di testo generato](assets/screenshot-1.png)
![Foglio di calcolo generato](assets/screenshot-2.png)

## Installazione dallo store di KASAII

Apri KASAII, vai allo store dei server MCP, cerca **Office** e premi **Installa**. Non serve configurare nulla: alla fine premi ▶ in 🧠 → Server MCP.

## Installazione manuale

Serve Python 3.10 o superiore (su Debian/Ubuntu: `sudo apt install python3 python3-venv`). L'installer non usa `sudo`, non chiede nulla e lascia il server in `~/IA/MCP/office/` (o `$IA_DIR/MCP/office/`).

**Linux / macOS**

```sh
git clone https://github.com/maxlinux2000/mcp-office.git
cd mcp-office
./install.sh            # installa in ~/IA/MCP/office
```

**Windows (PowerShell)**

```powershell
git clone https://github.com/maxlinux2000/mcp-office.git
cd mcp-office
powershell -ExecutionPolicy Bypass -File install.ps1
```

Opzioni utili: `--home PERCORSO` (un'altra cartella), `--token` (genera un token Bearer), `--service` (registra un servizio di avvio; solo per l'uso senza KASAII), `-y` (non interattivo), `--uninstall` (rimuove tutto). Rieseguire l'installer **aggiorna** senza perdere le tue impostazioni né i tuoi documenti. Con KASAII:

```sh
kasaii mcp list
kasaii mcp start office
kasaii mcp stop office
```

Senza KASAII puoi avviarlo con `./start-mcp-office.sh` (Windows: `start-mcp-office.bat`); una porta libera viene scelta automaticamente e annotata in `mcp.json`.

## Configurazione iniziale

Non serve alcuna configurazione preliminare. Le impostazioni facoltative vanno in `mcp-office.env`, dentro la cartella del server (mai in `/tmp` né in `~/.config`):

| Variabile | A cosa serve |
|---|---|
| `MCP_OFFICE_TOKEN` | Token Bearer facoltativo; se presente, le richieste MCP devono includerlo e i link di download sono firmati. |
| `MCP_OFFICE_OUTPUT_DIR` | Cartella di output (predefinita `output/`, dentro la cartella del server). |
| `MCP_OFFICE_PORT_MAX` | Ultima porta provata nella ricerca di una libera (la prima è 10001). |

La lingua la imposta KASAII (`KASAII_LANG`, o l'intestazione `X-Kasaii-Lang` di ogni chiamata).

## Strumenti

| Strumento | Cosa fa |
|---|---|
| `crear_documento_texto_tool` | Crea un `.docx` e/o `.odt` con titolo e sezioni. |
| `crear_hoja_calculo_tool` | Crea un `.xlsx` e/o `.ods` con colonne, righe e formule. |
| `listar_documentos_generados` | Elenca i documenti generati, con il loro link di download. |

Maggiori dettagli (limiti, formule supportate, sicurezza) in [`docs/`](docs/) *(in spagnolo)*.

## Requisiti

- Sistemi: Linux, macOS e Windows, su processori x64 e ARM64.
- Python 3.10 o superiore. Le dipendenze (`mcp`, `python-docx`, `openpyxl`, `odfpy`, `pydantic`) si installano da sole in `.venv/`; tutte hanno pacchetti precompilati per queste piattaforme (`odfpy` è Python puro).
- Circa 100 MB di disco e 250 MB di RAM. Per usarlo non servono altri programmi né connessione a internet (solo per installarlo).

## Licenza

GPL-3.0-or-later. Vedi [`LICENSE`](LICENSE) e [`THIRD_PARTY.md`](THIRD_PARTY.md).
