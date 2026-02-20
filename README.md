# Slide Doctor

Slide Doctor is a Python-based utility that keeps VC pitch decks pristine and current without hours of manual slide editing. It combines formatting fixes, portfolio metric updates, and clean exports so fund managers like Eli Gordon at Hustle & Trust Ventures can refresh decks in minutes instead of days.

## Why it exists
- **Fonts break** when decks move between machines and Helvetica often replaces Verdana, destroying the brand look.
- **Alignment drifts** for logos, footers, and charts every time someone auto-generates slides or copies content.
- **Manual updates** to ARR, valuation, and customer counts are tedious and error-prone.

Slide Doctor scans a `.pptx`, detects these issues, fixes formatting, pulls metrics from structured CSVs, updates slide text, and delivers clean PDFs.

## Quick start
```bash
cd /home/ubuntu/projects/slide-doctor
pip install -r requirements.txt
slide-doctor fix path/to/deck.pptx           # apply formatting hygiene
slide-doctor update path/to/deck.pptx -m templates/portfolio_metrics.csv --fund templates/fund_overview.csv
slide-doctor export path/to/deck.pptx -p output.pdf --compress --diff diff-report.txt
```

## Templates
Templates live in `templates/` and mirror the Google Sheet structure:
- `portfolio_metrics.csv`: list of companies (name, logo, sector, stage, geography, funding dates, MOIC, ARR, customers, co-investors, ARR ramp values, etc.)
- `fund_overview.csv`: high-level fund KPIs (name, size, vintage, deployment rate, total companies, weighted MOIC)
- `updates_log.csv`: tracking table for manual change notes (company, metric, new value, date). This CSV is helpful for logging activity between exports.

## CLI Usage
- `slide-doctor fix deck.pptx` — scans for font swaps, alignment drift, text size variety, and stretched images.
- `slide-doctor audit deck.pptx` — reports formatting issues without mutating the file.
- `slide-doctor update deck.pptx --metrics templates/portfolio_metrics.csv [--fund templates/fund_overview.csv]` — injects fresh metrics, updates ARR ramp charts, and then re-runs formatting fixes.
- `slide-doctor export deck.pptx --pdf deck.pdf [--compress] [--diff diff.txt] [--compare before.pptx]` — exports to PDF via LibreOffice, optionally compresses it via Ghostscript, and writes a before/after text diff.

## Internals
- `slide_doctor/formatter.py` scans each slide for Helvetica/Arial font runs and snaps elements to a consistent grid before normalizing text sizing and reapplying proper image aspect ratios.
- `slide_doctor/updater.py` loads metric CSVs, matches slides by company name, updates placeholders like `ARR`, `Customers`, `Valuation`, and refreshes ARR ramp charts when comma/pipe-separated values are present.
- `slide_doctor/exporter.py` uses LibreOffice headless conversion + Ghostscript compression and records text diffs to demonstrate what changed during deck maintenance.
- `slide_doctor/cli.py` wires the commands together and ensures deck paths exist before executing.

## Requirements
- Python 3.10+
- `python-pptx`, `Pillow` (see `requirements.txt`)
- LibreOffice (for PDF export)
- Ghostscript (`gs`) for optional compression

## Notes
- All formatting fixes are logged to the console so you can confirm Verdana is enforced, objects snap back to the grid, and charts retain their aspect.
- CSV templates can be replaced with direct Google Sheets exports once the fund manager is comfortable with the schema.
