# FixedAssetsInvoiceReconciliation

Automation that reconciles fixed-asset purchase documents: it exports them from SAP, looks up each supporting invoice in a case management system over HTTP, extracts the item description from the invoice text and emails the result.

Author: Miguel Angel Gonzalez Higuita

> This is a sanitized portfolio version of an internal automation I built at work. Company names, endpoints, credentials and data were replaced with placeholders, so it will not run against the original systems as-is.

## What it does

- `src/main.py`: exports the fixed-asset documents report from SAP for a date range and builds `documentos_procesados.xlsx`.
- `src/get_factura.py`: for each purchase document, finds the case in the case management system, downloads the invoice PDF, extracts its text and adds it to the workbook (and a Markdown copy).
- `tools/extraer_descripciones.py`: prepares the unique invoice texts and applies the extracted descriptions to the `.md` and `.xlsx` files.
- `src/enviar_correo.py`: sends the final workbook by Outlook with a period summary.
- `tools/flujo_programado.py`: scheduled flow (working-day calendar, period state, orchestrator orders, result classification).

## How it works

- **SAP GUI scripting** through `win32com` for the report export, with a resume mechanism for long runs.
- **Session reuse and HTTP replication**: Selenium with undetected-chromedriver handles the login (including reCAPTCHA with a limited number of retries); the cookies are then copied to a `requests` session and the lookups and downloads are plain HTTP calls, so no browser is needed afterwards.
- **Partial-search handling**: the system's search is partial and case-insensitive, so results are filtered to the exact reference and purchase order.
- **PDF text extraction** with `pdfplumber` and long-text handling for Excel cell limits.
- **Orchestrator integration**: lock file, command-line flags per step, exit codes (including a dedicated one for CAPTCHA failures) and order files consumed by an external job runner.
- **Tests (pytest)**: scheduling rules, the HTTP lookup against a fake case system, and script adaptations with paths redirected to a temporary folder.

## Tech stack

Python, Selenium, undetected-chromedriver, requests, pandas, openpyxl, pdfplumber, pywin32 (SAP GUI scripting and Outlook), tkinter/tkcalendar, pytest.

## Project structure

```
FixedAssetsInvoiceReconciliation/
├── src/
│   ├── main.py
│   ├── get_factura.py
│   └── enviar_correo.py
├── tools/
│   ├── extraer_descripciones.py
│   └── flujo_programado.py
├── test/
│   ├── conftest.py
│   ├── test_consulta_case_http.py
│   ├── test_flujo_programado.py
│   ├── test_scripts_orquestador.py
│   └── test_integracion_orquestador.py
├── requirements.txt
├── .env.example
└── config.example.json
```

## Setup

Windows with SAP GUI (scripting enabled), Chrome and desktop Outlook.

```powershell
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env
copy config.example.json config.json
```

Fill `config.json` with the SAP and case system credentials and set the variables from `.env.example` in your environment (the scripts read them with `os.getenv`; they do not load `.env` by themselves).

## Usage

```powershell
python src\main.py
python src\get_factura.py
python src\enviar_correo.py
```

Each step accepts flags such as `--fecha-inicial dd/mm/aaaa --fecha-final dd/mm/aaaa`, `--no-download-report`, `--no-get-factura` or `--no-send-mail` (see `--help`).

Tests:

```powershell
pytest test
```

Tests that need the external orchestrator (`test_integracion_orquestador.py` and the one in `test_flujo_programado.py` that validates orders) are skipped unless `ORCHESTRATOR_PY` points to it.
