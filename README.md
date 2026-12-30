# Web KYC Batch Provisioner

A config-driven **Python + Playwright** automation pipeline that reads messy merchant onboarding forms (vertical Excel `.xlsx` sheets or flat `.csv` files), normalizes fields, fills web portal forms automatically, tracks `MID`/`TID` pairs, and generates daily color-coded Excel reports.

![Demo Preview](docs/demo.png)

## Why I Built This
Manually re-typing merchant KYC sheets into a web portal—abbreviating long business names, reformatting phone numbers, checking sync status popups, and copying `MID-TID` numbers into Excel—takes hours and invites typos.

## Key Features
- **Supports both Excel & CSV** — Handles vertical key-value `.xlsx` forms and standard horizontal `.csv` exports.
- **Interactive batch file picker** — Select all (`a`), single (`2`), multiple (`1,3,5`), or ranges (`2-5`) with automatic **`[DONE]`** duplicate detection.
- **Smart data normalization:**
  - Filters placeholder values (`M`, `O`, `N/A`, `-`, blanks).
  - Progressively shortens business names to **≤ 25 characters** (`and` → `&`, `General` → `Gen`, `Electronics` → `Elec`, `Company` → `Co`, etc.).
  - Formats mobile numbers consistently (`+92-3XXXXXXXXX`).
  - Converts Excel percentage cells (`0.0025` / `0.00%`) cleanly to `0.25`.
- **Label-based Playwright automation** — Works reliably even on forms without `id` or `name` attributes.
- **Persistent login session** — Keeps cookies locally in `browser_profile/` (never stores passwords in code).
- **Daily Excel report (`kyc_results_YYYY-MM-DD.xlsx`)** — Stores `MID`/`TID` as text (no scientific notation) and color-codes `SYNCED` (green) / `ERROR` (red).

## Quick Start
```bash
pip install -r requirements.txt
python -m playwright install chromium
cp config.example.json config.json
python provisioner.py
```

## Security Note
Never commit `config.json`, `browser_profile/`, or real merchant `.xlsx` / `.csv` files. All sensitive artifacts are excluded via `.gitignore`.

## License
MIT License
