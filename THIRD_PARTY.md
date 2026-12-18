# Third-party software / Software de terceros

mcp-office is licensed under **GPL-3.0-or-later** (see `LICENSE`).
It does **not bundle** any third-party code, fonts, images or icons: the icon (`assets/icon.svg`),
the screenshots and the download icon are original work of the project. The Python libraries below
are **downloaded from PyPI at install time** into `.venv/` (not redistributed in this repository).
All of them are under licenses compatible with GPL-3.0-or-later.

## Direct dependencies (`requirements.txt`)

| Package | Version tested | License |
|---|---|---|
| mcp (Model Context Protocol SDK) | 2.3.0 | MIT |
| python-docx | 1.2.0 | MIT |
| openpyxl | 3.1.5 | MIT |
| odfpy | 1.4.1 | Apache-2.0 / GPL / LGPL (dual; used under Apache-2.0) |
| pydantic | 2.14.4 | MIT |

## Main transitive dependencies (installed by the packages above)

| Package | License |
|---|---|
| starlette, uvicorn, sse-starlette, click, httpx2, httpcore2, idna, lxml, pycparser | BSD-3-Clause |
| anyio, attrs, annotated-types, jsonschema, jsonschema-specifications, referencing, rpds-py, PyJWT, pydantic-core, typing-inspection, et_xmlfile, h11, truststore | MIT |
| cffi | MIT-0 |
| cryptography | Apache-2.0 OR BSD-3-Clause |
| opentelemetry-api, python-multipart | Apache-2.0 |
| typing_extensions | PSF-2.0 |
| defusedxml | PSF License |

The exact set can vary with the platform and the version resolved by `pip`; check it with
`.venv/bin/pip list` (Windows: `.venv\Scripts\pip list`) and `pip show <package>`.

## Not required / No necesario

LibreOffice, Microsoft Office or any other program are **not** needed: the files are written directly
by the libraries above. They are only useful to open the resulting documents.
