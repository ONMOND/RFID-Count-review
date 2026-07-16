# Inventory Comparison Dashboard

A local Streamlit web app to reconcile inventory counts between one Nedap iD Cloud file and up to four Microsoft Dynamics 365 inventory journal files, and to compare multiple D365 journal files directly.

## What It Does

- Uploads and compares:
  - 1 Nedap `.xlsx` or `.csv` file
  - Up to 4 D365 `.xlsx` files (Store, VM, NSL, DAM)
- Includes a separate D365 comparison tab where you can upload 2 or more D365 `.xlsx` journal files
- Compares D365 files by `Item number`, `Product name`, and `Size`
- Reports per-file quantities for `On-hand` and `Counted` across all submitted files
- Auto-detects D365 virtual location mapping from filename, with manual sidebar override
- Aggregates counts and performs an outer-join reconciliation by Product ID and location bucket
- When a D365 file has no Barcode/EAN/GTIN, matches on a composite variant key (`Item number` + `Size`, plus `Color` when both sources carry it) to preserve GTIN-level, size-aware granularity instead of collapsing every size of a style into one bucket
- Computes delta and status:
  - `Match` when delta is 0
  - `Surplus` when delta is positive
  - `Missing` when delta is negative
- Provides dashboard KPIs, filters, searchable table, and discrepancy highlighting
- Exports filtered outputs as CSV, Excel, discrepancy-only Excel, and PDF report

## Tech Stack

- Streamlit
- pandas
- openpyxl
- reportlab

## Project Structure

- `inspect_data.py`: main Streamlit app
- `requirements.txt`: Python dependencies

## Local Setup

1. Create and activate a virtual environment:

```bash
python3 -m venv .venv
source .venv/bin/activate
```

2. Install dependencies:

```bash
pip install -r requirements.txt
```

3. Run the app:

```bash
streamlit run inspect_data.py
```

4. Open in browser:

- http://localhost:8501

## Usage Flow

1. Use the `Nedap vs D365` tab to upload the Nedap file and up to 4 D365 files
2. Confirm or override location mapping in the sidebar
3. Review KPIs, takeaways, and reconciliation table
4. Apply filters and search
5. Export report outputs for validation and remediation follow-up
6. Use the `Compare D365 Files` tab to upload 2 or more D365 journal files
7. Review item overlap, quantity differences, and per-file `On-hand` and `Counted` values
8. Export the comparison view as CSV or Excel

## Notes

- If more than 4 D365 files are uploaded, only the first 4 are processed.
- Nedap uploads support `.xlsx` and `.csv`; D365 uploads use `.xlsx`.
- D365 inventory journals usually omit a Barcode/EAN/GTIN. In that case the app reconstructs the variant identity from `Item number` + `Size` (a GTIN encodes item, size, and color, and the color is already embedded in the D365/Nedap article code). `Color` is only added to the key when both the Nedap and D365 files provide a distinct color column.
- Size values are normalized before matching: D365 records the default bra cup explicitly (e.g. `M A-C`) while Nedap omits it (e.g. `M`), so the default `A-C` cup is stripped so the same physical variant reconciles. Larger cups (e.g. `M D-DD`) are kept by both systems and remain distinct.
- The tables include a separate `Gender` column (Men/Women/Unisex/Kids/Youth), sourced from the Nedap `Gender` field and, when absent, inferred from the item code. Same-name men's and women's styles are different item numbers/GTINs, not duplicates; the Gender column keeps them distinguishable.
- The D365 comparison tab expects these columns in each uploaded file: `Item number`, `Product name`, `Size`, `On-hand`, and `Counted`.
