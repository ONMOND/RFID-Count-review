# Inventory Comparison Dashboard

A local Streamlit web app to reconcile inventory counts between one Nedap iD Cloud file and up to four Microsoft Dynamics 365 inventory journal files, and to compare multiple D365 journal files directly.

## What It Does

- Uploads and compares:
  - 1 Nedap `.xlsx` or `.csv` file
  - Up to 4 D365 `.xlsx` files (Store, VM, NSL, DAM)
- Includes a separate D365 comparison tab where you can upload 2 or more D365 `.xlsx` journal files
- Compares D365 files by `Item number`, `Product name`, and `Size`
- Reports per-file quantities for `On-hand` and `Counted` across all submitted files
- Detects D365 warehouses from filenames or `Warehouse`/location columns, with manual sidebar override when every journal is identifiable, and shows D365 `On-hand` and `Counted` totals by warehouse
- Treats D365 `On-hand` as the expected inventory (reconciliation baseline), the Nedap file as the physical RFID scan, and D365 `Counted` as what D365 has recorded from the count. The variance (Delta) = Scanned − Expected. Summary shows **Expected (D365 On-hand)**, **Counted (D365)**, and **Scanned (Nedap)**
- Aggregates counts and performs an outer-join reconciliation by Product ID across total inventory. Nedap does not provide a key that maps scans to D365 warehouses such as `MICV-NSL`, so the app does not calculate or imply Nedap variance by warehouse
- When a D365 file has no Barcode/EAN/GTIN, matches on a composite variant key (`Item number` + `Size`, plus `Color` when both sources carry it) to preserve GTIN-level, size-aware granularity instead of collapsing every size of a style into one bucket
- Computes delta and status:
  - `Match` when delta is 0
  - `Surplus` when delta is positive
  - `Missing` when delta is negative
- Provides a concise executive summary, filters, searchable tables, and discrepancy highlighting
- Detects items whose Nedap `Size` uses a different vocabulary than D365 (gender-prefixed foot ranges, kids ranges, dual-gender ranges, or `N/A`) and, by default, reconciles those items at **item level** (all sizes combined) so they no longer produce false size-level discrepancies; a sidebar toggle switches this off. The unified table identifies each row's matching level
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
2. When D365 warehouses are identifiable, confirm or override their mapping in the sidebar and review the D365-only warehouse totals
3. Review KPIs, takeaways, and reconciliation table
4. Apply filters and search
5. Export report outputs for validation and remediation follow-up
6. Use the `Compare D365 Files` tab to upload 2 or more D365 journal files
7. Review item overlap, quantity differences, and per-file `On-hand` and `Counted` values
8. Export the comparison view as CSV or Excel

## Notes

- If more than 4 D365 files are uploaded, only the first 4 are processed.
- The D365 journal has two quantity columns: `On-hand` = expected inventory (the reconciliation baseline) and `Counted` = what D365 recorded from the physical count. The Nedap file is the RFID scan (physical). The reconciliation Delta compares the Nedap scan against D365 `On-hand`; `Counted` is surfaced as a separate metric/column (in some journals `Counted` may still equal `On-hand` if the count has not been posted in D365 yet).
- Executive Summary item metrics use the reconciliation key (item number plus size where available). Matched Items have a net item delta of zero; Mismatched Items include both D365-expected and Nedap-only keys. Match Rate is Matched Items divided by all compared keys.
- Matched Quantity is the row-level overlap (`min(Scanned, Expected)`). Total Surplus is the sum of positive deltas, Total Deficits is the absolute sum of negative deltas, and Net Variance is Surplus minus Deficits. Units to Investigate (Mismatched Qty) is Surplus plus Deficits. Discrepancy Lines counts reconciled rows with a non-zero delta.
- Nedap uploads support `.xlsx` and `.csv`; D365 uploads use `.xlsx`.
- D365 inventory journals usually omit a Barcode/EAN/GTIN. In that case the app reconstructs the variant identity from `Item number` + `Size` (a GTIN encodes item, size, and color, and the color is already embedded in the D365/Nedap article code). `Color` is only added to the key when both the Nedap and D365 files provide a distinct color column.
- Size values are normalized before matching: D365 records the default bra cup explicitly (e.g. `M A-C`) while Nedap omits it (e.g. `M`), so the default `A-C` cup is stripped so the same physical variant reconciles. Larger cups (e.g. `M D-DD`) are kept by both systems and remain distinct.
- The tables include a separate `Gender` column (Men/Women/Unisex/Kids/Youth), sourced from the Nedap `Gender` field and, when absent, inferred from the item code. Same-name men's and women's styles are different item numbers/GTINs, not duplicates; the Gender column keeps them distinguishable.
- Some items (socks, kids, one-size accessories) use different size vocabularies across systems: Nedap records granular, gender-prefixed foot ranges (e.g. `W 8 - 10.5, M 7 - 9`), kids ranges (e.g. `12.5K-1K`), or `N/A`, while D365 stores generic sizes (`XS/S/M/L`) or a single value. Because these cannot be matched on `Size`, the app reconciles such items at **item level** (item number with all sizes combined; rows show `(all sizes)`), which removes phantom size-level discrepancies while conserving totals. The sidebar toggle controls this behavior, and the unified table's `Matching Level` column identifies affected rows.
- The D365 comparison tab expects these columns in each uploaded file: `Item number`, `Product name`, `Size`, `On-hand`, and `Counted`.
