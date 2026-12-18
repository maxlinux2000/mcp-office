🇪🇸 [Español](README.md) · 🇬🇧 [English](README.en.md) · 🇫🇷 [Français](README.fr.md) · 🇮🇹 [Italiano](README.it.md)

<p align="center"><img src="assets/icon.svg" width="96" alt="mcp-office"></p>

# mcp-office

Serveur MCP qui crée hors ligne des documents Word/LibreOffice et des feuilles de calcul Excel/LibreOffice, pour KASAII.

## Ce qu'il fait

Permet à l'IA de vous remettre des **documents texte** (`.docx`, `.odt`) et des **feuilles de calcul** (`.xlsx`, `.ods`) prêts à ouvrir, sans internet et sans Office ni LibreOffice installés.

- Les formules sont enregistrées comme formules (et traduites pour `.ods`) ; les formules dangereuses (`WEBSERVICE`, DDE, références externes…) sont enregistrées comme texte avec un avertissement.
- Il n'écrase jamais un fichier sans qu'on le demande, et enregistre de façon atomique dans un dossier privé de votre utilisateur.
- Chaque réponse contient un **lien de téléchargement** (signé et à durée limitée si un jeton est défini).
- Fonctionne avec des noms de fichiers contenant des accents, ñ, des caractères non latins…
- Les réponses et avertissements s'affichent dans la langue de KASAII : espagnol, anglais, français ou italien.

## Captures d'écran

![Document texte généré](assets/screenshot-1.png)
![Feuille de calcul générée](assets/screenshot-2.png)

## Installation depuis la boutique KASAII

Ouvrez KASAII, allez dans la boutique de serveurs MCP, cherchez **Office** et appuyez sur **Installer**. Rien à configurer : à la fin, appuyez sur ▶ dans 🧠 → Serveurs MCP.

## Installation manuelle

Il faut Python 3.10 ou supérieur (sous Debian/Ubuntu : `sudo apt install python3 python3-venv`). L'installateur n'utilise pas `sudo`, ne pose aucune question et place le serveur dans `~/IA/MCP/office/` (ou `$IA_DIR/MCP/office/`).

**Linux / macOS**

```sh
git clone https://github.com/maxlinux2000/mcp-office.git
cd mcp-office
./install.sh            # installe dans ~/IA/MCP/office
```

**Windows (PowerShell)**

```powershell
git clone https://github.com/maxlinux2000/mcp-office.git
cd mcp-office
powershell -ExecutionPolicy Bypass -File install.ps1
```

Options utiles : `--home CHEMIN` (autre dossier), `--token` (génère un jeton Bearer), `--service` (enregistre un service de démarrage ; seulement pour un usage sans KASAII), `-y` (non interactif), `--uninstall` (supprime tout). Relancer l'installateur **met à jour** sans perdre vos réglages ni vos documents. Avec KASAII :

```sh
kasaii mcp list
kasaii mcp start office
kasaii mcp stop office
```

Sans KASAII, vous pouvez le lancer avec `./start-mcp-office.sh` (Windows : `start-mcp-office.bat`) ; un port libre est choisi automatiquement et noté dans `mcp.json`.

## Configuration initiale

Aucune configuration préalable n'est nécessaire. Les réglages facultatifs se placent dans `mcp-office.env`, à l'intérieur du dossier du serveur (jamais dans `/tmp` ni `~/.config`) :

| Variable | Utilité |
|---|---|
| `MCP_OFFICE_TOKEN` | Jeton Bearer facultatif ; s'il existe, les requêtes MCP doivent le fournir et les liens de téléchargement sont signés. |
| `MCP_OFFICE_OUTPUT_DIR` | Dossier de sortie (par défaut `output/`, dans le dossier du serveur). |
| `MCP_OFFICE_PORT_MAX` | Dernier port essayé lors de la recherche d'un port libre (le premier est 10001). |

La langue est fixée par KASAII (`KASAII_LANG`, ou l'en-tête `X-Kasaii-Lang` de chaque appel).

## Outils

| Outil | Ce qu'il fait |
|---|---|
| `crear_documento_texto_tool` | Crée un `.docx` et/ou `.odt` avec titre et sections. |
| `crear_hoja_calculo_tool` | Crée un `.xlsx` et/ou `.ods` avec colonnes, lignes et formules. |
| `listar_documentos_generados` | Liste les documents générés, avec leur lien de téléchargement. |

Plus de détails (limites, formules prises en charge, sécurité) dans [`docs/`](docs/) *(en espagnol)*.

## Prérequis

- Systèmes : Linux, macOS et Windows, sur processeurs x64 et ARM64.
- Python 3.10 ou supérieur. Les dépendances (`mcp`, `python-docx`, `openpyxl`, `odfpy`, `pydantic`) s'installent d'elles-mêmes dans `.venv/` ; toutes ont des paquets précompilés pour ces plateformes (`odfpy` est en Python pur).
- Environ 100 Mo de disque et 250 Mo de RAM. Aucun autre programme ni connexion internet n'est nécessaire pour l'utiliser (seulement pour l'installer).

## Licence

GPL-3.0-or-later. Voir [`LICENSE`](LICENSE) et [`THIRD_PARTY.md`](THIRD_PARTY.md).
