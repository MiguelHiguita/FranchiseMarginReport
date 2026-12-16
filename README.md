# FranchiseMarginReport

A weekly reporting bot for franchise margins. It downloads four reports from a Power BI Report Server dashboard over HTTP (no browser), validates each commercial strategy against a margin table per brand and emails every brand its findings with an Excel attachment.

> This is a sanitized portfolio version of an internal automation I built at work. Company names, endpoints, credentials and data were replaced with placeholders, so it will not run against the original systems as-is.

## What it does

1. Asks for a date range with a small Tkinter calendar window.
2. Downloads four dashboard reports (margin by store, commercial strategies summary, values by discount range, manual discounts).
3. Validates the margin of every commercial strategy against the expected range of its brand and discount level (`TABLA_RANGOS`), identifying the brand from the strategy code or its text.
4. Splits the results per brand and builds one HTML email per brand with the findings (strategies below the minimum margin, critical stores, manual-discount impact) and an Excel attachment; some brands are grouped in a single email.

## How it works

- **Capture once** (`tools/capturar_exportaciones_powerbi.py`): a Playwright-driven Edge session reproduces the filters on the dashboard and intercepts each `POST .../export/xlsx` request. The bodies are saved in `src/exportaciones_powerbi.json` with the dates replaced by markers (`__DESDE_ISO__`, `__HASTA_ISO__`, `__DESDE__`, `__HASTA__`).
- **Replay without a browser** (`src/main.py`): the markers are filled with the selected dates, the model id is fetched from the Report Server API and each body is posted with `requests`. The server returns the `.xlsx`.
- **Windows authentication**: an auth class for `requests` answers the `401 Negotiate/NTLM` challenge through SSPI (`pywin32`) with the current Windows session; no passwords are handled.
- **Fallback for failing visuals**: if a report cannot be exported as a whole, the request is rebuilt without the columns listed in `COLUMNAS_PRESCINDIBLES_POWERBI` (query, projections, export columns and ordering are adjusted), and the real server error is obtained through the `querydata` endpoint.
- **Reporting**: pandas and openpyxl for the Excel files, Outlook COM for the emails, CSS for the HTML body.

## Tech stack

Python 3, requests, pywin32 (SSPI / Outlook COM), pandas, openpyxl, tkcalendar, psutil, Playwright (only for the capture tool), Power BI Report Server.

## Project structure

```
FranchiseMarginReport/
  src/
    main.py
    style.css
    exportaciones_powerbi.example.json
  tools/
    capturar_exportaciones_powerbi.py
  requirements.txt
  .env.example
```

## Setup

1. `python -m venv .venv` and `pip install -r requirements.txt` (then `playwright install` if you will run the capture tool).
2. Set the environment variables listed in `.env.example` (the scripts read `os.environ` and do not load `.env` files by themselves): `REPORT_SERVER_URL` and, optionally, `REPORT_PATH`.
3. Create `src/exportaciones_powerbi.json`: run the capture tool against your own dashboard, or copy `src/exportaciones_powerbi.example.json` and adapt it. The example holds one entry with fictitious tables, columns and filters; the real flow expects four entries with the keys `margen_franquicias`, `resumen_estrategias`, `valores_por_rango` and `descuentos_manuales`.
4. Edit the brand codes, names, margin ranges and email lists at the top of `main.py` (all values are placeholders: `BrandA` ... `BrandH`, `example.com`).

## Usage

```
python tools/capturar_exportaciones_powerbi.py    # only when the dashboard visuals change
python src/main.py
```

The flags at the top of `main.py` enable or disable each stage, and `MODO_PRUEBA = True` sends every email to the test recipients. Folders `input`, `output` and `docs/...` are created on demand next to `src`.

Author: Miguel Angel Gonzalez Higuita
