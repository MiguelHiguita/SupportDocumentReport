# SupportDocumentReport

Cross-checks support documents posted in SAP against the records of an e-invoicing portal, downloaded with a browser bot, and emails the discrepancies.

## What it does

- Exports document data from SAP (`FB03` and a custom support-document monitor) for a date range.
- Downloads the batch export of support documents from the e-invoicing portal with a Selenium-driven Chrome.
- Cross-checks the three sources document by document and builds a workbook with the matches, the issues found and the source data.
- Emails the workbook to the reviewer.

## How it works

- Selenium with undetected-chromedriver, a persistent browser profile (so the CAPTCHA cookies survive), a chromedriver that is downloaded to match the installed Chrome version and a clean shutdown of the browser.
- Retry logic around element interaction, calendar date picking and the download wait; the zipped `.xls` is unzipped and converted with Excel COM.
- SAP GUI Scripting through `win32com` for the SAP exports.
- pandas for the cross-checks, openpyxl for table formatting, Outlook COM for the email.
- Stages can be toggled by constants or command line flags; a lock file coordinates SAP and Outlook usage between bots.

## Tech stack

Python, Selenium, undetected-chromedriver, pandas, openpyxl, pywin32 (SAP GUI Scripting, Excel and Outlook COM), psutil, tkinter/tkcalendar, python-dotenv

## Project structure

```
src/
  main.py                   Main flow: SAP export, portal download, cross, send
input/ output/ zip/ logs/   Created at runtime (not versioned)
```

## Setup

Windows with SAP GUI (scripting enabled) and Outlook is required.

```
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
copy .env.example .env
```

Edit `.env` with your own values. SAP credentials are read from `SAP_USER` and `SAP_PASSWORD`.

No master files are needed. The e-invoicing portal address and credentials come from the environment (`EINVOICE_PORTAL_URL`, `EINVOICE_USER`, `EINVOICE_PASSWORD`). Google Chrome and Microsoft Excel must be installed.

## Usage

```
python src/main.py
python src/main.py --no-enviar-correo --no-ingresar-fecha
```

The flags `--ingresar-fecha`, `--descargar-informes-sap`, `--descargar-informe-einvoice`, `--generar-informe`, `--enviar-correo`, `--fecha-inicial` and `--fecha-final` override the constants at the top of `src/main.py`. Mail recipients in the code are placeholders; set your own before enabling mail sending.

## Note

This is a sanitized portfolio version of an internal automation I built at work. Company names, endpoints, credentials and data were replaced with placeholders, so it will not run against the original systems as-is.

## Author

Miguel Angel Gonzalez Higuita
