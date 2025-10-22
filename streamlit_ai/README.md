# Streamlit AI v1 — Bulk Lead Upload

Minimal standalone UI that uses GPT-5 Nano to map any XLSX/CSV to the ContactPlusUpload.xlsx schema and produces:

- ready_to_import.xlsx
- needs_review.xlsx (with _issues sheet)

## Prerequisites

- Python 3.11+
- OPENAI_API_KEY in `.env` (auto-loaded)

## Setup

```bash
cd streamlit_ai
cp .env.example .env  # or create .env with your secrets
```

## Run

```bash
./start.sh
```

Open the URL shown (usually http://localhost:8501), upload a vendor file, and download the outputs.

### .env keys

- OPENAI_API_KEY=sk-...
- OPENAI_MODEL=gpt-5-nano  # optional (defaults to gpt-5-nano)


## What this app does (v1.1)

- Preflight checks: file type, size, encoding/delimiter (CSV), friendly errors
- Multi-sheet sampling: picks the sheet with strongest anchors (phone/email/make/model)
- Totals/footer filter: ignores summary/grand total rows
- Sanitization: trims zero-width/nbsp, normalizes newlines/punctuation
- Validation: phone (10 digits), pincode (6 digits), enums, basic email
- Title parsing: caches parsed results from merged titles (e.g., “2022 Hyundai Creta …”)
- Auto speed: batch & parallel tuned from row count; retries w/ backoff on rate limits
- Reanalysis: fix common issues (name/phone) and re-run AI on Needs Review

Outputs:
- ready_to_import.xlsx (clean rows)
- needs_review.xlsx (rows + _issues sheet)
- normalized.jsonl (raw AI rows with _confidence/_reasons)

Notes:
- Old Excel formats (.xls/.xlsb) are not processed; re-export to .xlsx/.csv.
- For huge files (>50MB), split into parts to keep latency low.

