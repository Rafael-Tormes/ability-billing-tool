# Ability KC — Billing Decision Tool

A lightweight billing decision tool for healthcare organizations. Look up contracted rates and CPT codes across payer contracts instantly.

## What's in this repo

- `index.html` — standalone billing UI (no server needed, open in browser)
- `parse_rates.py` — parses a contracted_rates Excel workbook into `rates.json`

## What's NOT in this repo

- `rates.json` — gitignored (contains client contracted rate data)
- `contracted_rates.xlsx` — source data, stays local

## Setup

```bash
pip install openpyxl
```

Edit `EXCEL_PATH` in `parse_rates.py` to point to your contracted_rates Excel, then:

```bash
python3 parse_rates.py
```

This generates `rates.json` in the same directory. Open `index.html` in a browser — done.

## Deploying for a new client

See the full deployment guide in `agent-package/skills/healthcare-billing-flowchart.md`.

The short version: swap in the client's Excel, re-run `parse_rates.py`, done. No code changes needed for standard payer sheet formats.

## Supported payer patterns

- **Standard:** CPT | Description | Billed | Contracted | Paid (most payers)
- **Aetna:** Multi-year contracted columns + percentage-of-billed payment notes
- **BCBS:** Six sub-plan tiers (KC, Out of Area, PCB, Blue Care, Teamsters, Federal)

## Stack

HTML5, CSS3, vanilla JS. Zero dependencies for the UI. `openpyxl` for the parse script.
