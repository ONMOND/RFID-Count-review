# Inventory Comparison Dashboard

A local Streamlit web app to reconcile inventory counts between one Nedap iD Cloud file and up to four Microsoft Dynamics 365 inventory journal files.

## What It Does

- Uploads and compares:
  - 1 Nedap `.xlsx` file
  - Up to 4 D365 `.xlsx` files (Store, VM, NSL, DAM)
- Auto-detects D365 virtual location mapping from filename, with manual sidebar override
- Aggregates counts and performs an outer-join reconciliation by Product ID and location bucket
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

1. Upload Nedap file
2. Upload D365 files (max 4)
3. Confirm or override location mapping in sidebar
4. Review KPIs, takeaways, and reconciliation table
5. Apply filters and search
6. Export report outputs for validation and remediation follow-up

## Notes

- If more than 4 D365 files are uploaded, only the first 4 are processed.
- The app expects Excel files with standard quantity and product identifier columns.
