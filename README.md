# ask-gemini-report-cli

A Python CLI tool built with `google-genai` to send prompts with attached files (including multi-sheet `.xlsx` workbooks converted to temporary CSVs), log runs at `INFO`/`DEBUG`, export responses as `.txt` and formatted `.pdf` reports (`markdown` + `weasyprint`), and optionally email the text body with generated PDF attachments over SMTP.

## Features

- **Config + CLI overrides:** Loads defaults from `config.json` (`gemini_api_key`, `model`, `prompt`, `files`, `output_file`, `output_pdf`, `log_level`, `log_file`, `email`), supports `GEMINI_API_KEY` environment overrides, and lets CLI flags override paths and behavior.
- **Excel ingestion:** Converts `.xlsx`, `.xlsm`, `.xltx`, and `.xltm` worksheets into temporary CSV files (`openpyxl` with `data_only=True`) inside a `TemporaryDirectory`, uploads them to the Gemini Files API, and cleans up remote handles in `finally` unless `--keep-remote` is passed.
- **Dynamic date paths:** Resolves `{date}` (`YYYY-MM-DD`) and `strftime` tokens at runtime for log and output paths.
- **Formatted PDF export:** Renders Markdown responses (tables, fenced code blocks, headings) into PDFs via `markdown` and `weasyprint`.
- **SMTP delivery with attachments:** Sends the report text in the email body and attaches generated PDFs when available.

## Requirements

- Python 3.10+ (tested on Linux / ARM64)
- System libraries required by `weasyprint` (Debian/Ubuntu):
  ```bash
  sudo apt update && sudo apt install -y \
    libpango-1.0-0 \
    libpangoft2-1.0-0 \
    libharfbuzz0b \
    libffi-dev

## Installation

  ```bash
git clone https://github.com/rbustos567/ask-gemini-report-cli.git
cd ask-gemini-report-cli

python3 -m venv .venv
.venv/bin/pip install --upgrade pip
.venv/bin/pip install google-genai openpyxl markdown weasyprint
```

## Configuration

Copy config.example.json to config.json and fill in your credentials (keep config.json ignored by Git):

```bash
{
  "gemini_api_key": "YOUR_GEMINI_API_KEY",
  "model": "gemini-2.5-pro",
  "prompt": "Analyze the attached files and generate a detailed report.",
  "files": [],
  "output_file": "outputs/{date}_report.txt",
  "output_pdf": "outputs/{date}_report.pdf",
  "log_level": "INFO",
  "log_file": "logs/{date}.log",
  "email": {
    "enabled": false,
    "smtp_host": "smtp.gmail.com",
    "smtp_port": 587,
    "email_from": "sender@example.com",
    "email_pass": "YOUR_APP_PASSWORD",
    "email_to": "recipient@example.com",
    "subject": "Gemini CLI Report"
  }
}
```

## Usage Examples
1. Quick spreadsheet check (no email)
```bash
.venv/bin/python ask_gemini.py \
  -c config.json \
  -f data.xlsx \
  --log-level DEBUG \
  "Summarize the sheets, key metrics, and any anomalies in the attached data."
```

2. Generate both .txt and .pdf reports (no email)
```bash
.venv/bin/python ask_gemini.py \
  -c config.json \
  -f data.xlsx \
  --log-level DEBUG \
  -o "outputs/{date}_report.txt" \
  --output-pdf "outputs/{date}_report.pdf"
```

3. Generate report and send via SMTP with PDF attachment
```bash
.venv/bin/python ask_gemini.py \
  -c config.json \
  -f data.xlsx \
  --log-level DEBUG \
  -o "outputs/{date}_report.txt" \
  --output-pdf "outputs/{date}_report.pdf" \
  --email
```

4. Syntax check

```bash
.venv/bin/python -m py_compile ask_gemini.py
```
