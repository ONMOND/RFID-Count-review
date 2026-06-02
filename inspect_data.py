import re
from datetime import datetime
from io import BytesIO
from pathlib import Path
from typing import Dict, Iterable, Optional, Set, Tuple

import pandas as pd
import streamlit as st
from openpyxl import load_workbook
from pandas.io.formats.style import Styler
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import mm
from reportlab.platypus import Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

LOCATION_OPTIONS = ["Store", "VM", "NSL", "DAM"]
VARIANT_KEY_CANDIDATES = ["barcode", "ean", "ean_13", "ean_14", "gtin"]

# Explicit D365 column name constants — used for exact-first header resolution.
# These must match the literal header strings in the D365 journal export (after strip).
D365_ITEM = "Item number"
D365_NAME = "Product name"
D365_SIZE = "Size"
D365_WH = "Warehouse"
D365_EXPECTED = "On-hand"
D365_COUNTED = "Counted"
D365_QUANTITY = "Quantity"
# Priority order for the inventory count column — checked left to right by exact name.
D365_QTY_PRIORITY = [D365_COUNTED, D365_QUANTITY, D365_EXPECTED]
DISPOSITION_TO_LOCATION = {
    "sellable": "Store",
    "on_display": "VM",
    "lent": "NSL",
    "damaged": "DAM",
}
LOCATION_TO_DISPOSITION = {
    "Store": "sellable",
    "VM": "on_display",
    "NSL": "lent",
    "DAM": "damaged",
}

SOURCE_PENDING_JOURNAL = "Pending D365 Journal Posting / Inter-disposition Shift"
SOURCE_MISALIGNMENT = "Disposition Misalignment"
SOURCE_OVERCOUNT = "Nedap Physical Over-count"
SOURCE_LEDGER_DEFICIT = "D365 Ledger Discrepancy"
SOURCE_MATCH = "Balanced Match"

ROOT_CAUSE_ALL = "All"
ROOT_CAUSE_PENDING = "Pending Journal / Inter-disposition"
ROOT_CAUSE_MISALIGNMENT = "Disposition Misalignments"
ROOT_CAUSE_DEFICIT = "Pure Floor Deficits"
ROOT_CAUSE_SURPLUS = "Pure Floor Surplus"

ACTION_PENDING_JOURNAL = (
    "Inter-disposition Shift: Physical tags match total system assets but are in the wrong "
    "sub-location. Action: Post all pending D365 inventory journals to automatically balance "
    "the virtual buckets."
)
ACTION_DEFICIT = (
    "Missing Item: System expected stock but no tags were scanned. "
    "Action: Use iD Cloud Find Mode to search for this specific variation on the shop floor and backrooms."
)
ACTION_SURPLUS = (
    "Unregistered Tag: Physically scanned but missing from the D365 ledger. "
    "Action: Use iD Cloud Identify feature to check item history or verify if it belongs to an unreceived Transfer Order."
)
ACTION_DEFICIT_PARTIAL = (
    "Ledger Deficit: Fewer tags scanned than D365 expects at this location. "
    "Action: Perform a targeted recount and trace any open outbound movements or transfer orders."
)
ACTION_SURPLUS_PARTIAL = (
    "Physical Over-count: More tags scanned than D365 expects at this location. "
    "Action: Validate inbound posting timing and confirm whether a journal is pending."
)
ACTION_MATCH = "No action required. Counts are fully aligned."

EXAMPLE_NEDAP_FILE = "count-MICV-Store-ONIT_Milan_Vittorio_Emanuele-202606010637_UTC.xlsx"
EXAMPLE_D365_FILES = [
    "Store-Inventory journal lines_639159916570556155.xlsx",
    "VM-Inventory journal lines_639159916316647310.xlsx",
    "NSL-Inventory journal lines_639159915867268993.xlsx",
]


def inject_custom_css() -> None:
    st.markdown(
        """
        <style>
            .stApp {
                background:
                    radial-gradient(circle at 0% 0%, rgba(11, 102, 106, 0.10) 0%, rgba(255, 255, 255, 0) 32%),
                    radial-gradient(circle at 100% 100%, rgba(255, 163, 102, 0.08) 0%, rgba(255, 255, 255, 0) 36%),
                    #f7f8f6;
            }
            [data-testid="stMetricValue"] {
                color: #103c3d;
                font-weight: 700;
            }
            [data-testid="stMetricLabel"] {
                color: #4a5759;
                font-size: 0.9rem;
            }
            .status-chip {
                display: inline-block;
                padding: 0.15rem 0.55rem;
                border-radius: 999px;
                font-size: 0.75rem;
                font-weight: 600;
            }
            .status-match {
                background-color: #e8f5e9;
                color: #2e7d32;
            }
            .status-surplus {
                background-color: #fff4db;
                color: #8f6200;
            }
            .status-missing {
                background-color: #fde9ea;
                color: #a1303b;
            }
            .status-misalignment {
                background-color: #f2e8ff;
                color: #5a2f82;
            }
        </style>
        """,
        unsafe_allow_html=True,
    )


def normalize_text(value: str) -> str:
    return re.sub(r"\s+", " ", str(value or "").strip().lower())


def normalize_key(value: str) -> str:
    return re.sub(r"[^a-z0-9]", "", normalize_text(value))


def normalize_identifier(value) -> str:
    if pd.isna(value):
        return ""
    text = str(value).strip()
    if text.endswith(".0") and text.replace(".", "", 1).isdigit():
        text = text[:-2]
    return text


def format_dt(value) -> str:
    if value is None or value == "":
        return "-"
    if isinstance(value, pd.Timestamp):
        value = value.to_pydatetime()
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d %H:%M")
    return str(value)


def parse_datetime_from_filename(filename: str) -> Optional[datetime]:
    match = re.search(r"(20\d{2})(\d{2})(\d{2})(\d{2})(\d{2})", filename)
    if match:
        return datetime.strptime("".join(match.groups()), "%Y%m%d%H%M")

    match = re.search(r"(20\d{2})[-_](\d{2})[-_](\d{2})", filename)
    if match:
        return datetime.strptime("-".join(match.groups()), "%Y-%m-%d")
    return None


def extract_nedap_rfid_timestamp(file_path: Path) -> Optional[datetime]:
    try:
        wb = load_workbook(file_path, read_only=True, data_only=True)
        if "Summary" not in wb.sheetnames:
            return None
        ws = wb["Summary"]
        for row in ws.iter_rows(min_row=1, max_row=40, min_col=1, max_col=8, values_only=True):
            row_values = [str(v) for v in row if v is not None]
            row_text = " | ".join(row_values)
            if "RFID count" in row_text:
                ts_match = re.search(r"(\d{1,2}/\d{1,2}/\d{4})\s+at\s+(\d{2}:\d{2})", row_text)
                if ts_match:
                    return datetime.strptime(
                        f"{ts_match.group(1)} {ts_match.group(2)}",
                        "%m/%d/%Y %H:%M",
                    )
    except Exception:
        return None
    return None


def extract_workbook_properties(file_path: Path) -> Tuple[Optional[datetime], Optional[datetime]]:
    try:
        wb = load_workbook(file_path, read_only=True, data_only=True)
        return wb.properties.created, wb.properties.modified
    except Exception:
        return None, None


def extract_d365_journal_date_range(file_path: Path) -> str:
    try:
        df = pd.read_excel(file_path, nrows=100000)
        date_col = find_first_column(df.columns, ["date", "journal date", "posting date", "created date"])
        if not date_col:
            return "-"
        dates = pd.to_datetime(df[date_col], errors="coerce").dropna()
        if dates.empty:
            return "-"
        min_date = dates.min()
        max_date = dates.max()
        if min_date.date() == max_date.date():
            return min_date.strftime("%Y-%m-%d")
        return f"{min_date.strftime('%Y-%m-%d')} to {max_date.strftime('%Y-%m-%d')}"
    except Exception:
        return "-"


@st.cache_data(show_spinner=False)
def build_embedded_validation_timeline(base_dir: str) -> pd.DataFrame:
    base_path = Path(base_dir)
    entries = []

    all_files = [(EXAMPLE_NEDAP_FILE, "Nedap iD Cloud")] + [(f, "D365 Journal") for f in EXAMPLE_D365_FILES]
    for name, source in all_files:
        file_path = base_path / name
        if not file_path.exists():
            entries.append(
                {
                    "File": name,
                    "Source": source,
                    "Detected Count/Journal Time": "File not found in workspace",
                    "From Filename": "-",
                    "Workbook Created": "-",
                    "Workbook Modified": "-",
                    "File Modified": "-",
                }
            )
            continue

        filename_dt = parse_datetime_from_filename(name)
        wb_created, wb_modified = extract_workbook_properties(file_path)
        if source == "Nedap iD Cloud":
            content_time = extract_nedap_rfid_timestamp(file_path)
            content_time_text = format_dt(content_time)
        else:
            content_time_text = extract_d365_journal_date_range(file_path)

        entries.append(
            {
                "File": name,
                "Source": source,
                "Detected Count/Journal Time": content_time_text,
                "From Filename": format_dt(filename_dt),
                "Workbook Created": format_dt(wb_created),
                "Workbook Modified": format_dt(wb_modified),
                "File Modified": format_dt(datetime.fromtimestamp(file_path.stat().st_mtime)),
            }
        )

    return pd.DataFrame(entries)


def find_first_column(columns: Iterable[str], candidates: Iterable[str]) -> Optional[str]:
    normalized = {normalize_key(col): col for col in columns}
    candidate_keys = [normalize_key(c) for c in candidates]

    for candidate in candidate_keys:
        if candidate in normalized:
            return normalized[candidate]

    for candidate in candidate_keys:
        for normalized_col, original_col in normalized.items():
            if candidate and candidate in normalized_col:
                return original_col
    return None


def auto_detect_location(filename: str) -> str:
    name = normalize_text(filename)
    rules = [
        (r"\bstore\b|sellable", "Store"),
        (r"\bvm\b|display", "VM"),
        (r"\bnsl\b|lent", "NSL"),
        (r"\bdam\b|damaged", "DAM"),
    ]
    for pattern, location in rules:
        if re.search(pattern, name):
            return location
    return "Store"


def normalize_location(value: str) -> str:
    value_norm = normalize_text(value)
    if value_norm in ("store", "sellable"):
        return "Store"
    if value_norm in ("vm", "on_display", "display"):
        return "VM"
    if value_norm in ("nsl", "lent"):
        return "NSL"
    if value_norm in ("dam", "damaged"):
        return "DAM"
    return "Store"


def map_disposition_to_location(disposition: str) -> str:
    disposition_norm = normalize_text(disposition)
    return DISPOSITION_TO_LOCATION.get(disposition_norm, normalize_location(disposition_norm))


def build_variant_label(color: str, size: str) -> str:
    parts = [str(color or "").strip(), str(size or "").strip()]
    parts = [p for p in parts if p and p.lower() != "nan"]
    return " / ".join(parts)


def load_nedap_file(file_obj, key_mode: str = "variant") -> pd.DataFrame:
    try:
        sheets = pd.ExcelFile(file_obj).sheet_names
        sheet_name = "Items counted" if "Items counted" in sheets else sheets[0]
        df = pd.read_excel(file_obj, sheet_name=sheet_name)
    except Exception as exc:
        raise ValueError(f"Unable to read Nedap file: {exc}") from exc

    # Strip all header whitespace immediately (same defence as D365 loader).
    df.columns = df.columns.str.strip()

    if key_mode == "item":
        variant_col = find_first_column(df.columns, ["code", "item number", "product id", "sku", "item"])
    else:
        variant_col = find_first_column(df.columns, VARIANT_KEY_CANDIDATES)

    if not variant_col:
        # Safe fallback for test files where only style/SKU identifiers are available.
        variant_col = find_first_column(df.columns, ["code", "item number", "product id", "sku", "item"])
    # Use unambiguous full-word stems only \u2014 avoid "count" substring which matches "Discount" etc.
    qty_col = find_first_column(df.columns, ["quantity", "counted", "qty"])
    disposition_col = find_first_column(df.columns, ["disposition", "status", "state", "virtual location"])
    desc_col = find_first_column(df.columns, ["article", "product name", "style", "option", "item name"])
    color_col = find_first_column(df.columns, ["color", "colour"])
    size_col = find_first_column(df.columns, ["size"])

    if not variant_col or not qty_col:
        raise ValueError(
            "Nedap file must include a variant key column (Barcode/EAN/EAN_13/EAN_14/GTIN) and quantity column."
        )

    working = pd.DataFrame(
        {
            "GTIN/Barcode": df[variant_col].apply(normalize_identifier),
            "Nedap Count": pd.to_numeric(df[qty_col], errors="coerce").fillna(0),
            "Item Description": (df[desc_col].astype(str).str.strip() if desc_col else ""),
            "Variant (Color/Size)": (
                df.apply(
                    lambda row: build_variant_label(
                        row[color_col] if color_col else "",
                        row[size_col] if size_col else "",
                    ),
                    axis=1,
                )
            ),
        }
    )

    if disposition_col:
        working["Location/Disposition"] = df[disposition_col].astype(str).apply(map_disposition_to_location)
    else:
        working["Location/Disposition"] = "Store"

    working = working[working["GTIN/Barcode"].ne("")]

    # Flatten to one row per (GTIN, Location_Bucket) before the merge.
    return (
        working.groupby(["GTIN/Barcode", "Location/Disposition"], as_index=False)
        .agg(
            {
                "Nedap Count": "sum",
                "Item Description": "first",
                "Variant (Color/Size)": "first",
            }
        )
    )


def _resolve_d365_qty_col(columns: pd.Index) -> Optional[str]:
    """Return the inventory count column from a D365 header list.

    Resolution order (strict → fuzzy):
    1. Exact string match against D365_QTY_PRIORITY constants.
    2. Fuzzy match via find_first_column as a last resort, but using only
       unambiguous full-word candidates (never the substring 'count' which
       would false-match 'Discount', 'Size', etc.).
    """
    col_map = {col.strip(): col for col in columns}
    for candidate in D365_QTY_PRIORITY:
        if candidate in col_map:
            return col_map[candidate]
    # Fuzzy fallback — only full-word stems, no 'count' substring.
    return find_first_column(columns, ["counted", "quantity", "onhand", "on hand"])


def load_d365_file(file_obj, mapped_location: str) -> Tuple[pd.DataFrame, str]:
    try:
        df = pd.read_excel(file_obj)
    except Exception as exc:
        raise ValueError(f"Unable to read D365 file '{file_obj.name}': {exc}") from exc

    # Strip all header whitespace immediately — prevents index-shifting from
    # leading/trailing spaces that cause fuzzy column resolution to misfire.
    df.columns = df.columns.str.strip()

    # --- Key column (GTIN/Barcode or Item number fallback) ---
    variant_col = find_first_column(df.columns, VARIANT_KEY_CANDIDATES)
    # Exact-first lookup for Item number before any fuzzy fallback.
    fallback_item_col = (
        D365_ITEM if D365_ITEM in df.columns
        else find_first_column(df.columns, ["item number", "item", "sku", "product id", "code"])
    )

    # --- Quantity column: strict priority, never partial-substring match ---
    qty_col = _resolve_d365_qty_col(df.columns)

    # --- Descriptor columns: exact-first, then fuzzy ---
    desc_col = (
        D365_NAME if D365_NAME in df.columns
        else find_first_column(df.columns, ["product name", "item name", "article", "option"])
    )
    color_col = find_first_column(df.columns, ["color", "colour"])
    # Size must resolve to the literal Size column only — never falls back to a
    # numeric column like Counted/Quantity that could share a short normalized key.
    size_col = D365_SIZE if D365_SIZE in df.columns else find_first_column(df.columns, ["size"])

    key_mode = "variant"
    if not variant_col and fallback_item_col:
        variant_col = fallback_item_col
        key_mode = "item"
        st.warning(
            f"D365 file '{file_obj.name}' has no Barcode/EAN/GTIN column. Using '{fallback_item_col}' as variant key fallback."
        )

    if not variant_col or not qty_col:
        raise ValueError(
            f"D365 file '{file_obj.name}' must include a variant key column "
            f"(Barcode/EAN/EAN_13/EAN_14/GTIN or Item number fallback) and a quantity column "
            f"('{D365_COUNTED}', '{D365_QUANTITY}', or '{D365_EXPECTED}')."
        )

    working = pd.DataFrame(
        {
            "GTIN/Barcode": df[variant_col].apply(normalize_identifier),
            "D365 Count": pd.to_numeric(df[qty_col], errors="coerce").fillna(0),
            "Item Description": (df[desc_col].astype(str).str.strip() if desc_col else ""),
            "Variant (Color/Size)": (
                df.apply(
                    lambda row: build_variant_label(
                        row[color_col] if color_col else "",
                        row[size_col] if size_col else "",
                    ),
                    axis=1,
                )
            ),
            "Location/Disposition": mapped_location,
        }
    )

    working = working[working["GTIN/Barcode"].ne("")]
    # Flatten to one row per (GTIN, Location_Bucket) before the merge.
    aggregated = (
        working.groupby(["GTIN/Barcode", "Location/Disposition"], as_index=False)
        .agg(
            {
                "D365 Count": "sum",
                "Item Description": "first",
                "Variant (Color/Size)": "first",
            }
        )
    )
    return aggregated, key_mode


def get_reconciliation_status(delta: float) -> str:
    if delta == 0:
        return "Match"
    if delta > 0:
        return "Surplus"
    return "Missing"


def format_delta(value: float) -> str:
    value = int(value)
    if value > 0:
        return f"+{value}"
    return str(value)


def compute_discrepancy_source(df: pd.DataFrame) -> pd.DataFrame:
    working = df.copy()

    # Net delta per GTIN across all locations.
    net_delta = working.groupby("GTIN/Barcode")["Delta"].transform("sum")
    has_positive = working.groupby("GTIN/Barcode")["Delta"].transform(lambda s: (s > 0).any())
    has_negative = working.groupby("GTIN/Barcode")["Delta"].transform(lambda s: (s < 0).any())

    # GTINs where individual buckets are non-zero but net store-wide delta is zero
    # are inter-disposition shifts, not real inventory errors.
    net_zero_shift = working["Delta"].ne(0) & net_delta.eq(0)

    working["Discrepancy Source"] = SOURCE_MATCH
    working.loc[net_zero_shift, "Discrepancy Source"] = SOURCE_PENDING_JOURNAL

    # Remaining non-zero rows (net imbalance exists) — classify by direction.
    remaining = working["Discrepancy Source"].eq(SOURCE_MATCH)
    misaligned_mask = remaining & working["Delta"].ne(0) & has_positive & has_negative
    working.loc[misaligned_mask, "Discrepancy Source"] = SOURCE_MISALIGNMENT
    working.loc[
        working["Discrepancy Source"].eq(SOURCE_MATCH) & working["Delta"].gt(0),
        "Discrepancy Source",
    ] = SOURCE_OVERCOUNT
    working.loc[
        working["Discrepancy Source"].eq(SOURCE_MATCH) & working["Delta"].lt(0),
        "Discrepancy Source",
    ] = SOURCE_LEDGER_DEFICIT

    working["Root Cause Group"] = "Balanced"
    working.loc[working["Discrepancy Source"].eq(SOURCE_PENDING_JOURNAL), "Root Cause Group"] = ROOT_CAUSE_PENDING
    working.loc[working["Discrepancy Source"].eq(SOURCE_MISALIGNMENT), "Root Cause Group"] = ROOT_CAUSE_MISALIGNMENT
    working.loc[working["Discrepancy Source"].eq(SOURCE_LEDGER_DEFICIT), "Root Cause Group"] = ROOT_CAUSE_DEFICIT
    working.loc[working["Discrepancy Source"].eq(SOURCE_OVERCOUNT), "Root Cause Group"] = ROOT_CAUSE_SURPLUS
    return working


def build_location_delta_maps(df: pd.DataFrame) -> Tuple[Dict[str, Set[str]], Dict[str, Set[str]]]:
    positive_map: Dict[str, Set[str]] = {}
    negative_map: Dict[str, Set[str]] = {}

    for key, group in df.groupby("GTIN/Barcode"):
        positive_map[key] = set(group.loc[group["Delta"] > 0, "Location/Disposition"].astype(str).tolist())
        negative_map[key] = set(group.loc[group["Delta"] < 0, "Location/Disposition"].astype(str).tolist())

    return positive_map, negative_map


def suggested_retail_action(row: pd.Series, _positive_map: Dict[str, Set[str]], _negative_map: Dict[str, Set[str]]) -> str:
    source = row["Discrepancy Source"]

    if source == SOURCE_PENDING_JOURNAL:
        return ACTION_PENDING_JOURNAL

    if row["Nedap Count"] == 0 and row["D365 Count"] > 0:
        return ACTION_DEFICIT

    if row["Nedap Count"] > 0 and row["D365 Count"] == 0:
        return ACTION_SURPLUS

    if row["Delta"] < 0:
        return ACTION_DEFICIT_PARTIAL

    if row["Delta"] > 0:
        return ACTION_SURPLUS_PARTIAL

    return ACTION_MATCH


def build_styled_table(df: pd.DataFrame) -> Styler:
    def row_style(row: pd.Series):
        source = row["Discrepancy Source"]
        if source == SOURCE_PENDING_JOURNAL:
            return ["background-color: #f2e8ff; color: #5a2f82;"] * len(row)
        if source == SOURCE_MISALIGNMENT:
            return ["background-color: #e8eaff; color: #3730a3;"] * len(row)
        if source == SOURCE_OVERCOUNT:
            return ["background-color: #fff7e6; color: #8f6200;"] * len(row)
        if source == SOURCE_LEDGER_DEFICIT:
            return ["background-color: #fdeff0; color: #a1303b;"] * len(row)
        return ["background-color: #eef8ef; color: #2e7d32;"] * len(row)

    return (
        df.style.apply(row_style, axis=1)
        .format({"Nedap Count": "{:.0f}", "D365 Count": "{:.0f}", "Delta": format_delta})
        .hide(axis="index")
    )


def to_excel_bytes(df: pd.DataFrame, sheet_name: str = "Reconciliation") -> bytes:
    buffer = BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=sheet_name, index=False)
    return buffer.getvalue()


def _format_pdf_value(column: str, value) -> str:
    if pd.isna(value):
        return ""
    if column in {"Nedap Count", "D365 Count", "Abs Delta"}:
        return f"{int(value):,}"
    if column == "Delta":
        v = int(value)
        return f"+{v:,}" if v > 0 else f"{v:,}"
    return str(value)


def _table_from_dataframe(df: pd.DataFrame, columns: Iterable[str], max_rows: int, styles) -> Table:
    table_columns = [col for col in columns if col in df.columns]
    headers = [Paragraph(f"<b>{col}</b>", styles["table_header"]) for col in table_columns]
    rows = [headers]

    for _, row in df.head(max_rows).iterrows():
        rows.append([Paragraph(_format_pdf_value(col, row[col]), styles["table_cell"]) for col in table_columns])

    if len(rows) == 1:
        rows.append(
            [Paragraph("No data available", styles["table_cell"])]
            + [Paragraph("", styles["table_cell"]) for _ in table_columns[1:]]
        )

    col_widths_map = {
        "GTIN/Barcode": 26 * mm,
        "Item Description": 42 * mm,
        "Variant (Color/Size)": 25 * mm,
        "Location/Disposition": 21 * mm,
        "Nedap Count": 16 * mm,
        "D365 Count": 16 * mm,
        "Delta": 14 * mm,
        "Abs Delta": 14 * mm,
        "Discrepancy Source": 28 * mm,
        "Suggested Retail Action": 58 * mm,
    }
    col_widths = [col_widths_map.get(col, 20 * mm) for col in table_columns]

    table = Table(rows, colWidths=col_widths, repeatRows=1)
    style_commands = [
        ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor("#103c3d")),
        ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("FONTNAME", (0, 0), (-1, 0), "Helvetica-Bold"),
        ("FONTSIZE", (0, 0), (-1, 0), 8),
        ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#d9dee3")),
        ("VALIGN", (0, 0), (-1, -1), "TOP"),
        ("FONTSIZE", (0, 1), (-1, -1), 7),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#f8fafb")]),
    ]

    if "Discrepancy Source" in table_columns:
        source_idx = table_columns.index("Discrepancy Source")
        source_color_map = {
            SOURCE_PENDING_JOURNAL: "#f2e8ff",
            SOURCE_MISALIGNMENT: "#e8eaff",
            SOURCE_OVERCOUNT: "#fff7e6",
            SOURCE_LEDGER_DEFICIT: "#fdeff0",
            SOURCE_MATCH: "#eef8ef",
        }
        for idx, source in enumerate(df.head(max_rows)["Discrepancy Source"].tolist(), start=1):
            bg = source_color_map.get(source)
            if bg:
                style_commands.append(("BACKGROUND", (0, idx), (-1, idx), colors.HexColor(bg)))
            style_commands.append(("FONTNAME", (source_idx, idx), (source_idx, idx), "Helvetica-Bold"))

    table.setStyle(TableStyle(style_commands))
    return table


def to_pdf_bytes(
    view_df: pd.DataFrame,
    discrepancy_df: pd.DataFrame,
    nedap_file_name: str,
    d365_file_names: Iterable[str],
    location_filter_values: Iterable[str],
    statuses: Iterable[str],
    root_cause_filter: str,
    search_term: str,
    total_nedap: int,
    total_d365: int,
    net_variance: int,
    match_rate: float,
    discrepancy_rate: float,
    units_to_investigate: int,
    top_location: str,
    top_location_units: int,
) -> bytes:
    buffer = BytesIO()
    doc = SimpleDocTemplate(
        buffer,
        pagesize=A4,
        leftMargin=10 * mm,
        rightMargin=10 * mm,
        topMargin=10 * mm,
        bottomMargin=10 * mm,
    )

    base_styles = getSampleStyleSheet()
    styles = {
        "title": ParagraphStyle(
            "title",
            parent=base_styles["Title"],
            fontName="Helvetica-Bold",
            fontSize=16,
            textColor=colors.HexColor("#103c3d"),
            spaceAfter=8,
        ),
        "sub": ParagraphStyle(
            "sub",
            parent=base_styles["Normal"],
            fontName="Helvetica",
            fontSize=8,
            textColor=colors.HexColor("#5c6770"),
            spaceAfter=6,
        ),
        "h2": ParagraphStyle(
            "h2",
            parent=base_styles["Heading2"],
            fontName="Helvetica-Bold",
            fontSize=11,
            textColor=colors.HexColor("#103c3d"),
            spaceBefore=6,
            spaceAfter=3,
        ),
        "normal": ParagraphStyle(
            "normal",
            parent=base_styles["Normal"],
            fontName="Helvetica",
            fontSize=8,
            leading=10,
        ),
        "table_header": ParagraphStyle(
            "table_header",
            parent=base_styles["Normal"],
            fontName="Helvetica-Bold",
            fontSize=7,
            textColor=colors.white,
        ),
        "table_cell": ParagraphStyle(
            "table_cell",
            parent=base_styles["Normal"],
            fontName="Helvetica",
            fontSize=7,
            leading=9,
        ),
    }

    story = []
    report_timestamp = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    story.append(Paragraph("Inventory Reconciliation Report", styles["title"]))
    story.append(Paragraph(f"Generated at: {report_timestamp}", styles["sub"]))

    story.append(Paragraph("Scope", styles["h2"]))
    story.append(Paragraph(f"Nedap File: {nedap_file_name}", styles["normal"]))
    story.append(Paragraph("D365 Files:", styles["normal"]))
    for name in d365_file_names:
        story.append(Paragraph(f"- {name}", styles["normal"]))

    story.append(Spacer(1, 4))
    story.append(Paragraph("Applied Filters", styles["h2"]))
    filter_table = Table(
        [
            [Paragraph("<b>Locations</b>", styles["table_cell"]), Paragraph(", ".join(location_filter_values), styles["table_cell"])],
            [Paragraph("<b>Statuses</b>", styles["table_cell"]), Paragraph(", ".join(statuses), styles["table_cell"])],
            [Paragraph("<b>Root Cause</b>", styles["table_cell"]), Paragraph(root_cause_filter, styles["table_cell"])],
            [Paragraph("<b>Search Term</b>", styles["table_cell"]), Paragraph(search_term if search_term else "(none)", styles["table_cell"])],
        ],
        colWidths=[28 * mm, 160 * mm],
    )
    filter_table.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#d9dee3")),
                ("BACKGROUND", (0, 0), (0, -1), colors.HexColor("#f1f5f7")),
                ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ]
        )
    )
    story.append(filter_table)

    story.append(Spacer(1, 6))
    story.append(Paragraph("Executive Summary", styles["h2"]))
    summary_table = Table(
        [
            ["Total Items Scanned (Nedap)", f"{total_nedap:,}"],
            ["Total Expected (D365)", f"{total_d365:,}"],
            ["Net Variance (Delta Units)", f"{net_variance:+,}"],
            ["Overall Match Rate", f"{match_rate:.1f}%"],
            ["Discrepancy Rate (filtered scope)", f"{discrepancy_rate:.1f}%"],
            ["Units to Investigate", f"{units_to_investigate:,}"],
            ["Highest Impact Location", f"{top_location} ({top_location_units:,} units)"],
        ],
        colWidths=[70 * mm, 118 * mm],
    )
    summary_table.setStyle(
        TableStyle(
            [
                ("GRID", (0, 0), (-1, -1), 0.4, colors.HexColor("#d9dee3")),
                ("ROWBACKGROUNDS", (0, 0), (-1, -1), [colors.white, colors.HexColor("#f8fafb")]),
                ("FONTNAME", (0, 0), (0, -1), "Helvetica-Bold"),
                ("FONTSIZE", (0, 0), (-1, -1), 8),
            ]
        )
    )
    story.append(summary_table)

    story.append(Spacer(1, 6))
    story.append(Paragraph("Priority Discrepancies (Top 30)", styles["h2"]))
    # Exclude inter-disposition shifts — they are net-zero and not real inventory gaps.
    discrepancy_pdf = discrepancy_df[discrepancy_df["Discrepancy Source"].ne(SOURCE_PENDING_JOURNAL)].copy()
    discrepancy_pdf["Abs Delta"] = discrepancy_pdf["Delta"].abs()
    discrepancy_pdf = discrepancy_pdf.sort_values("Abs Delta", ascending=False)
    story.append(
        _table_from_dataframe(
            discrepancy_pdf,
            columns=[
                "GTIN/Barcode",
                "Item Description",
                "Variant (Color/Size)",
                "Location/Disposition",
                "Nedap Count",
                "D365 Count",
                "Delta",
                "Abs Delta",
                "Discrepancy Source",
            ],
            max_rows=30,
            styles=styles,
        )
    )

    story.append(Spacer(1, 6))
    story.append(Paragraph("Operational Actions (Top 20)", styles["h2"]))
    story.append(
        _table_from_dataframe(
            discrepancy_df,
            columns=[
                "GTIN/Barcode",
                "Location/Disposition",
                "Discrepancy Source",
                "Suggested Retail Action",
            ],
            max_rows=20,
            styles=styles,
        )
    )

    if len(view_df) > 30:
        story.append(Spacer(1, 4))
        story.append(
            Paragraph(
                f"Note: filtered scope contains {len(view_df):,} rows. PDF includes top rows for readability.",
                styles["sub"],
            )
        )

    doc.build(story)
    return buffer.getvalue()


def main() -> None:
    st.set_page_config(page_title="Inventory Reconciliation", page_icon="📦", layout="wide")
    inject_custom_css()

    st.title("Inventory Reconciliation Dashboard")
    st.caption("Variant-level reconciliation by GTIN/Barcode across Nedap iD Cloud and D365 journals.")

    with st.expander("Embedded Validation Dataset"):
        st.write("Nedap example:")
        st.code(EXAMPLE_NEDAP_FILE)
        st.write("D365 examples:")
        st.code("\n".join(EXAMPLE_D365_FILES))
        st.write("Detected timing signals (from file data, metadata, and filename when available):")
        st.dataframe(
            build_embedded_validation_timeline(str(Path(__file__).resolve().parent)),
            width="stretch",
            hide_index=True,
        )

    c1, c2 = st.columns([1, 1.4])
    with c1:
        nedap_file = st.file_uploader(
            "Upload Nedap iD Cloud Count File",
            type=["xlsx"],
            accept_multiple_files=False,
            key="nedap_upload",
        )

    with c2:
        d365_files = st.file_uploader(
            "Upload D365 Inventory Journal Files (Max 4: Store, VM, NSL, DAM)",
            type=["xlsx"],
            accept_multiple_files=True,
            key="d365_upload",
        )

    if len(d365_files) > 4:
        st.warning("You uploaded more than 4 D365 files. Only the first 4 files will be used.")
        d365_files = d365_files[:4]

    if not nedap_file or not d365_files:
        st.info("Please upload your Nedap and D365 files to begin...")
        return

    st.sidebar.header("Mapping & Filters")

    file_location_map: Dict[str, str] = {}
    for idx, file_obj in enumerate(d365_files):
        auto_location = auto_detect_location(file_obj.name)
        default_idx = LOCATION_OPTIONS.index(auto_location)
        selected_location = st.sidebar.selectbox(
            f"{file_obj.name}",
            LOCATION_OPTIONS,
            index=default_idx,
            key=f"map_{idx}",
            help="Auto-detected by filename; override if needed.",
        )
        file_location_map[file_obj.name] = selected_location

    d365_aggregates = []
    d365_key_modes: Set[str] = set()
    for file_obj in d365_files:
        mapped_location = file_location_map[file_obj.name]
        try:
            d365_part, key_mode = load_d365_file(file_obj, mapped_location)
            d365_aggregates.append(d365_part)
            d365_key_modes.add(key_mode)
        except ValueError as exc:
            st.error(str(exc))
            return

    nedap_key_mode = "item" if "item" in d365_key_modes else "variant"
    if nedap_key_mode == "item":
        st.info("Reconciliation key mode: using item-level key alignment to match D365 fallback files.")
    try:
        nedap_agg = load_nedap_file(nedap_file, key_mode=nedap_key_mode)
    except ValueError as exc:
        st.error(str(exc))
        return

    # Final flat D365 aggregate: one row per (GTIN, Location_Bucket).
    d365_master = pd.concat(d365_aggregates, ignore_index=True)
    d365_agg = (
        d365_master.groupby(["GTIN/Barcode", "Location/Disposition"], as_index=False)
        .agg(
            {
                "D365 Count": "sum",
                "Item Description": "first",
                "Variant (Color/Size)": "first",
            }
        )
    )

    # Clean outer join on composite key only — no extra columns to cause fan-out.
    reconciled = pd.merge(
        nedap_agg,
        d365_agg,
        on=["GTIN/Barcode", "Location/Disposition"],
        how="outer",
        suffixes=("_Nedap", "_D365"),
    )

    # Fill all NaN immediately to prevent arithmetic errors.
    reconciled["Nedap Count"] = reconciled["Nedap Count"].fillna(0)
    reconciled["D365 Count"] = reconciled["D365 Count"].fillna(0)
    reconciled["Item Description"] = (
        reconciled["Item Description_Nedap"]
        .fillna(reconciled["Item Description_D365"])
        .fillna("")
    )
    reconciled["Variant (Color/Size)"] = (
        reconciled["Variant (Color/Size)_Nedap"]
        .fillna(reconciled["Variant (Color/Size)_D365"])
        .fillna("")
    )
    reconciled["Location/Disposition"] = reconciled["Location/Disposition"].fillna("Store")

    reconciled["Delta"] = reconciled["Nedap Count"] - reconciled["D365 Count"]
    reconciled["Status"] = reconciled["Delta"].apply(get_reconciliation_status)

    reconciled = compute_discrepancy_source(reconciled)

    view_df = reconciled[
        [
            "GTIN/Barcode",
            "Item Description",
            "Variant (Color/Size)",
            "Location/Disposition",
            "Nedap Count",
            "D365 Count",
            "Delta",
            "Discrepancy Source",
            "Root Cause Group",
            "Status",
        ]
    ].copy()

    view_df["Suggested Retail Action"] = view_df.apply(
        lambda row: suggested_retail_action(row, {}, {}),
        axis=1,
    )

    view_df = view_df.sort_values(by="Delta", key=lambda s: s.abs(), ascending=False)

    total_nedap = int(view_df["Nedap Count"].sum())
    total_d365 = int(view_df["D365 Count"].sum())
    net_variance = int(view_df["Delta"].sum())
    match_rate = (view_df["Status"].eq("Match").mean() * 100) if not view_df.empty else 0

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Total Items Scanned (Nedap)", f"{total_nedap:,}")
    m2.metric("Total Expected (D365)", f"{total_d365:,}")
    m3.metric("Net Variance (Delta Units)", f"{net_variance:+,}")
    m4.metric("Overall Match Rate %", f"{match_rate:.1f}%")

    location_options = ["All"] + LOCATION_OPTIONS
    selected_locations = []
    st.sidebar.subheader("Location Segment")
    for loc in location_options:
        checked = st.sidebar.checkbox(loc, value=(loc == "All"))
        if checked:
            selected_locations.append(loc)

    if "All" in selected_locations or not selected_locations:
        location_filter_values = LOCATION_OPTIONS
    else:
        location_filter_values = selected_locations

    statuses = st.sidebar.multiselect(
        "Status Filter",
        ["Match", "Surplus", "Missing"],
        default=["Match", "Surplus", "Missing"],
    )

    root_cause_filter = st.sidebar.selectbox(
        "Filter by Root Cause",
        [ROOT_CAUSE_ALL, ROOT_CAUSE_PENDING, ROOT_CAUSE_MISALIGNMENT, ROOT_CAUSE_DEFICIT, ROOT_CAUSE_SURPLUS],
        index=0,
    )

    search_term = st.sidebar.text_input("Live Search (GTIN / Barcode / Item Name)")

    filtered = view_df[
        view_df["Location/Disposition"].isin(location_filter_values)
        & view_df["Status"].isin(statuses)
    ]

    if root_cause_filter != ROOT_CAUSE_ALL:
        filtered = filtered[filtered["Root Cause Group"].eq(root_cause_filter)]

    if search_term.strip():
        term = normalize_text(search_term)
        filtered = filtered[
            filtered["GTIN/Barcode"].astype(str).str.lower().str.contains(term)
            | filtered["Item Description"].astype(str).str.lower().str.contains(term)
            | filtered["Variant (Color/Size)"].astype(str).str.lower().str.contains(term)
        ]

    filtered = filtered.sort_values(by="Delta", key=lambda s: s.abs(), ascending=False)

    discrepancy_df = filtered[filtered["Status"].ne("Match")].copy()
    discrepancy_lines = len(discrepancy_df)
    discrepancy_rate = (discrepancy_lines / len(filtered) * 100) if len(filtered) else 0
    units_to_investigate = int(discrepancy_df["Delta"].abs().sum()) if not discrepancy_df.empty else 0

    if not discrepancy_df.empty:
        location_impact = (
            discrepancy_df.assign(Abs_Delta=discrepancy_df["Delta"].abs())
            .groupby("Location/Disposition", as_index=False)["Abs_Delta"]
            .sum()
            .sort_values("Abs_Delta", ascending=False)
        )
        top_location = str(location_impact.iloc[0]["Location/Disposition"])
        top_location_units = int(location_impact.iloc[0]["Abs_Delta"])
    else:
        top_location = "None"
        top_location_units = 0

    st.subheader("Main Takeaways")
    t1, t2, t3 = st.columns(3)
    t1.metric("Discrepancy Lines", f"{discrepancy_lines:,}", delta=f"{discrepancy_rate:.1f}% of filtered scope")
    t2.metric("Units to Investigate", f"{units_to_investigate:,}")
    t3.metric("Highest Impact Location", top_location, delta=f"{top_location_units:,} units")

    if not discrepancy_df.empty:
        st.caption("Top discrepancy lines for rapid remediation follow-up")
        st.dataframe(discrepancy_df.head(10), width="stretch", hide_index=True)
    else:
        st.success("No discrepancies in the current filtered scope. All lines are matched.")

    st.subheader("Core Data Reconciliation Table")
    st.caption("Variant-level alignment by GTIN/Barcode with cross-disposition intelligence and suggested actions.")

    display_df = filtered[
        [
            "GTIN/Barcode",
            "Item Description",
            "Variant (Color/Size)",
            "Location/Disposition",
            "Nedap Count",
            "D365 Count",
            "Delta",
            "Discrepancy Source",
            "Suggested Retail Action",
        ]
    ]

    st.dataframe(
        build_styled_table(display_df),
        width="stretch",
        hide_index=True,
    )

    st.markdown(
        " &nbsp; ".join(
            [
                '<span class="status-chip" style="background:#f2e8ff;color:#5a2f82">Pending Journal / Inter-disposition Shift</span>',
                '<span class="status-chip" style="background:#e8eaff;color:#3730a3">Disposition Misalignment</span>',
                '<span class="status-chip" style="background:#fff7e6;color:#8f6200">Physical Over-count</span>',
                '<span class="status-chip" style="background:#fdeff0;color:#a1303b">Ledger Discrepancy</span>',
                '<span class="status-chip" style="background:#eef8ef;color:#2e7d32">Balanced Match</span>',
            ]
        ),
        unsafe_allow_html=True,
    )

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    st.subheader("Export Current View")
    st.caption("Exports include the same filtered scope shown above, ready for validation and follow-up.")

    e1, e2, e3, e4 = st.columns(4)
    with e1:
        st.download_button(
            label="Download Filtered View (CSV)",
            data=display_df.to_csv(index=False).encode("utf-8"),
            file_name=f"inventory_reconciliation_filtered_{timestamp}.csv",
            mime="text/csv",
        )
    with e2:
        st.download_button(
            label="Download Filtered View (Excel)",
            data=to_excel_bytes(display_df, sheet_name="Filtered_View"),
            file_name=f"inventory_reconciliation_filtered_{timestamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with e3:
        st.download_button(
            label="Download Discrepancies Only",
            data=to_excel_bytes(discrepancy_df, sheet_name="Discrepancies"),
            file_name=f"inventory_discrepancies_only_{timestamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with e4:
        st.download_button(
            label="Download PDF Report",
            data=to_pdf_bytes(
                view_df=display_df,
                discrepancy_df=discrepancy_df,
                nedap_file_name=nedap_file.name,
                d365_file_names=[f.name for f in d365_files],
                location_filter_values=location_filter_values,
                statuses=statuses,
                root_cause_filter=root_cause_filter,
                search_term=search_term,
                total_nedap=total_nedap,
                total_d365=total_d365,
                net_variance=net_variance,
                match_rate=match_rate,
                discrepancy_rate=discrepancy_rate,
                units_to_investigate=units_to_investigate,
                top_location=top_location,
                top_location_units=top_location_units,
            ),
            file_name=f"inventory_reconciliation_report_{timestamp}.pdf",
            mime="application/pdf",
        )


if __name__ == "__main__":
    main()
