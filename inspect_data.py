import re
from datetime import datetime
from io import BytesIO
from typing import Dict, Iterable, List, Optional, Set, Tuple

import pandas as pd
import streamlit as st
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
# LOCATION_TO_DISPOSITION removed — no longer used after Nedap Disposition column
# was eliminated from the flat join.

SOURCE_PENDING_JOURNAL = "Net-Zero Cross-Location Variance"
SOURCE_SYMMETRICAL_TRANSFER = "Inter-Location Displacement (Symmetrical Transfer)"
SOURCE_MISALIGNMENT = "Disposition Misalignment"
SOURCE_OVERCOUNT = "Nedap Over-count"
SOURCE_LEDGER_DEFICIT = "D365 Ledger Discrepancy"
SOURCE_MATCH = "Balanced Match"

ROOT_CAUSE_ALL = "All"
ROOT_CAUSE_PENDING = "Cross-Location Net-Zero Variances"
ROOT_CAUSE_MISALIGNMENT = "Disposition Misalignments"
ROOT_CAUSE_DEFICIT = "Pure Floor Deficits"
ROOT_CAUSE_SURPLUS = "Pure Floor Surplus"

ACTION_SYMMETRICAL_TRANSFER = "🔄 Balanced shift found across buckets. No physical action required on the floor; simply post pending journals."
ACTION_MATCH = "No action required. Counts are fully aligned."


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


def detect_location_label(value: str) -> Optional[str]:
    name = normalize_text(value)
    rules = [
        (r"\bstore\b|sellable", "Store"),
        (r"\bvm\b|display", "VM"),
        (r"\bnsl\b|lent", "NSL"),
        (r"\bdam\b|damaged", "DAM"),
    ]
    for pattern, location in rules:
        if re.search(pattern, name):
            return location
    return None


def auto_detect_location(filename: str) -> Optional[str]:
    return detect_location_label(filename)


def detect_d365_file_location(file_obj) -> Optional[str]:
    filename_location = auto_detect_location(file_obj.name)
    if filename_location:
        return filename_location

    try:
        file_obj.seek(0)
        df = pd.read_excel(file_obj)
        df.columns = df.columns.astype(str).str.strip()
        location_col = find_first_column(df.columns, [D365_WH, "warehouse", "inventory location", "location"])
        if not location_col:
            return None
        detected = {
            location
            for location in df[location_col].dropna().map(detect_location_label)
            if location is not None
        }
        return next(iter(detected)) if len(detected) == 1 else None
    except Exception:
        return None
    finally:
        file_obj.seek(0)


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


GENDER_CODE_MAP = {"M": "Men", "W": "Women", "U": "Unisex", "K": "Kids", "Y": "Youth"}


def clean_gender(value) -> str:
    """Normalize an explicit gender value, mapping blanks/NaN to an empty string."""
    text = str(value or "").strip()
    return "" if text.lower() in ("", "nan") else text


def derive_gender_from_code(code) -> str:
    """Infer gender from the 2nd character of an On Running item/article code.

    The article code encodes gender in position 2 (M=Men, W=Women, U=Unisex,
    K=Kids, Y=Youth). Only unambiguous letter codes are mapped; anything else
    (e.g. a digit) returns an empty string so no wrong value is invented. Used as a
    fallback so D365-only rows (no Nedap Gender column) still show a gender.
    """
    text = str(code or "").strip()
    if len(text) >= 2:
        return GENDER_CODE_MAP.get(text[1].upper(), "")
    return ""


VARIANT_KEY_SEPARATOR = " :: "

# On Running bras record the base A-C cup explicitly in D365 ("M A-C") while Nedap
# omits it ("M"). Larger cups (e.g. "M D-DD") are written by both systems, so only
# the default A-C cup is dropped to align the two representations without collapsing
# genuinely different variants.
DEFAULT_CUP_SUFFIX = re.compile(r"\s+A-C$", re.IGNORECASE)


def normalize_size(value) -> str:
    """Canonicalize a size token so equivalent D365/Nedap variants align.

    Handles whitespace/case, strips numeric ".0" artifacts, and removes the
    default A-C cup suffix that D365 records but Nedap omits.
    """
    text = normalize_identifier(value)
    if not text or text.lower() == "nan":
        return ""
    text = re.sub(r"\s+", " ", text).strip().upper()
    return DEFAULT_CUP_SUFFIX.sub("", text).strip()


def classify_size_anomaly(size) -> str:
    """Flag Nedap sizes that use a different vocabulary than D365 and may not match.

    Nedap records gender-prefixed foot-size ranges (e.g. "W 8 - 10.5, M 7 - 9"),
    kids ranges (e.g. "12.5K-1K"), plain numeric ranges (e.g. "1.5-3"), or N/A for
    one-size accessories, whereas D365 uses generic sizes (XS/S/M/L or a single
    value). Returns a short anomaly label, or "" for a standard/unambiguous size.
    """
    text = str(size or "").strip()
    if text == "" or text.lower() in ("nan", "n/a", "na", "none"):
        return "No size / N/A"
    upper = text.upper()
    has_w = re.search(r"\bW\s*\d", upper) is not None
    has_m = re.search(r"\bM\s*\d", upper) is not None
    if "," in text and (has_w or has_m):
        return "Dual-gender range"
    if has_w or has_m:
        return "Gender-prefixed range"
    if re.search(r"\d\s*K\b", upper) or re.search(r"K\s*-\s*\d", upper):
        return "Kids range"
    if re.search(r"\d\s*-\s*\d", text):
        return "Numeric range"
    return ""


def collapse_size_incompatible(df: pd.DataFrame, rollup_items: Set[str], count_cols) -> pd.DataFrame:
    """Roll size-incompatible items up to item level so their variants reconcile.

    For items whose sizes use different vocabularies across Nedap and D365 (socks,
    kids, one-size accessories), the size portion of the key is dropped and all
    sizes are summed per item number, avoiding false size-level orphans. Other rows
    pass through unchanged. Adds a boolean "Size Rollup" marker.
    """
    if isinstance(count_cols, str):
        count_cols = [count_cols]
    count_cols = list(count_cols)
    working = df.copy()
    item = working["GTIN/Barcode"].astype(str).str.split(" :: ", n=1).str[0]
    is_rollup = item.isin(rollup_items)
    working["Size Rollup"] = is_rollup.values
    if is_rollup.any():
        working.loc[is_rollup, "GTIN/Barcode"] = item[is_rollup].values
    passthrough = [
        c for c in working.columns
        if c not in (["GTIN/Barcode", "Location/Disposition", "Size Rollup"] + count_cols)
    ]
    agg = {c: "sum" for c in count_cols}
    agg["Size Rollup"] = "max"
    agg.update({c: "first" for c in passthrough})
    return working.groupby(["GTIN/Barcode", "Location/Disposition"], as_index=False).agg(agg)


def collapse_to_overall_inventory(df: pd.DataFrame, count_cols) -> pd.DataFrame:
    """Combine location rows when D365 does not provide reliable location identity."""
    if isinstance(count_cols, str):
        count_cols = [count_cols]
    count_cols = list(count_cols)
    working = df.copy()
    working["Location/Disposition"] = "All"
    passthrough = [
        column
        for column in working.columns
        if column not in (["GTIN/Barcode", "Location/Disposition"] + count_cols)
    ]
    agg = {column: "sum" for column in count_cols}
    agg.update({column: "first" for column in passthrough})
    return working.groupby(["GTIN/Barcode", "Location/Disposition"], as_index=False).agg(agg)


def build_item_variant_key(item, size="", color="") -> str:
    """Approximate a GTIN-level variant key when no barcode/GTIN is available.

    A GTIN encodes item + size + color, so matching on the item number alone
    collapses every size (and color) of a style into one bucket. This composes
    item number + normalized size (+ color) into a single upper-cased key so the
    same physical variant lines up across Nedap and D365 exports. Returns "" when
    the item component is missing so the row is dropped upstream.
    """
    item_text = normalize_identifier(item)
    if not item_text or item_text.lower() == "nan":
        return ""
    parts = [item_text.upper()]
    size_text = normalize_size(size)
    if size_text:
        parts.append(size_text)
    color_text = normalize_identifier(color)
    if color_text and color_text.lower() != "nan":
        parts.append(color_text.upper())
    return VARIANT_KEY_SEPARATOR.join(parts)


def detect_variant_components(columns: Iterable[str]) -> Set[str]:
    """Return the optional variant attributes (size/color) present in a header."""
    components: Set[str] = set()
    if find_first_column(columns, ["size"]):
        components.add("size")
    if find_first_column(columns, ["color", "colour"]):
        components.add("color")
    return components


def peek_source_columns(file_obj, source: str) -> pd.Index:
    """Read only the header row so the match key can be negotiated before load."""
    file_obj.seek(0)
    file_name = str(getattr(file_obj, "name", "")).lower()
    if source == "nedap" and file_name.endswith(".csv"):
        df = pd.read_csv(file_obj, sep=None, engine="python", nrows=0)
    elif source == "nedap":
        sheets = pd.ExcelFile(file_obj).sheet_names
        sheet_name = "Items counted" if "Items counted" in sheets else sheets[0]
        file_obj.seek(0)
        df = pd.read_excel(file_obj, sheet_name=sheet_name, nrows=0)
    else:
        df = pd.read_excel(file_obj, nrows=0)
    file_obj.seek(0)
    return df.columns.str.strip()


def load_nedap_file(file_obj, key_mode: str = "variant", variant_components: Optional[Set[str]] = None) -> pd.DataFrame:
    try:
        file_obj.seek(0)
        file_name = str(getattr(file_obj, "name", "")).lower()
        if file_name.endswith(".csv"):
            df = pd.read_csv(file_obj, sep=None, engine="python")
        else:
            sheets = pd.ExcelFile(file_obj).sheet_names
            sheet_name = "Items counted" if "Items counted" in sheets else sheets[0]
            file_obj.seek(0)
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
    gender_col = find_first_column(df.columns, ["gender"])
    code_col = find_first_column(df.columns, ["code", "item number", "product id", "sku", "item"])
    color_col = find_first_column(df.columns, ["color", "colour"])
    size_col = find_first_column(df.columns, ["size"])

    if not variant_col or not qty_col:
        raise ValueError(
            "Nedap file must include a variant key column (Barcode/EAN/EAN_13/EAN_14/GTIN) and quantity column."
        )

    if disposition_col:
        nedap_input_disposition = df[disposition_col].astype(str).str.strip()
    else:
        nedap_input_disposition = pd.Series([""] * len(df), index=df.index)

    if key_mode == "item":
        components = variant_components if variant_components is not None else {"size"}
        use_size = "size" in components and size_col is not None
        use_color = "color" in components and color_col is not None
        variant_key_series = df.apply(
            lambda row: build_item_variant_key(
                row[variant_col],
                row[size_col] if use_size else "",
                row[color_col] if use_color else "",
            ),
            axis=1,
        )
    else:
        variant_key_series = df[variant_col].apply(normalize_identifier)

    if desc_col:
        item_description = df[desc_col].astype(str).str.strip()
    else:
        item_description = pd.Series([""] * len(df), index=df.index)

    if gender_col:
        gender_series = df[gender_col].map(clean_gender)
        if code_col is not None:
            derived_gender = df[code_col].map(derive_gender_from_code)
            gender_series = gender_series.where(gender_series.ne(""), derived_gender)
    elif code_col is not None:
        gender_series = df[code_col].map(derive_gender_from_code)
    else:
        gender_series = pd.Series([""] * len(df), index=df.index)

    working = pd.DataFrame(
        {
            "GTIN/Barcode": variant_key_series,
            "Nedap Count": pd.to_numeric(df[qty_col], errors="coerce").fillna(0),
            "Nedap Input Disposition": nedap_input_disposition,
            "Item Description": item_description,
            "Gender": gender_series,
            "Nedap Size": (df[size_col].astype(str).str.strip() if size_col else ""),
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
                "Nedap Input Disposition": "first",
                "Item Description": "first",
                "Gender": "first",
                "Nedap Size": "first",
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


def load_d365_file(file_obj, mapped_location: str, variant_components: Optional[Set[str]] = None) -> Tuple[pd.DataFrame, str, pd.DataFrame]:
    try:
        file_obj.seek(0)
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

    # --- Quantity columns: On-hand is the expected baseline; Counted is what D365
    # recorded from the physical (RFID) count. Reconciliation compares the Nedap
    # scan against On-hand (expected) and surfaces Counted separately.
    on_hand_col = (
        D365_EXPECTED if D365_EXPECTED in df.columns
        else find_first_column(df.columns, ["on-hand", "on hand", "onhand"])
    )
    counted_col = (
        D365_COUNTED if D365_COUNTED in df.columns
        else find_first_column(df.columns, ["counted"])
    )
    # Expected baseline: prefer On-hand, else fall back to any available quantity column.
    expected_col = on_hand_col or _resolve_d365_qty_col(df.columns)
    qty_col = expected_col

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

    if not variant_col or not qty_col:
        raise ValueError(
            f"D365 file '{file_obj.name}' must include a variant key column "
            f"(Barcode/EAN/EAN_13/EAN_14/GTIN or Item number fallback) and a quantity column "
            f"('{D365_COUNTED}', '{D365_QUANTITY}', or '{D365_EXPECTED}')."
        )

    if key_mode == "item":
        components = variant_components if variant_components is not None else {"size"}
        use_size = "size" in components and size_col is not None
        use_color = "color" in components and color_col is not None
        variant_key_series = df.apply(
            lambda row: build_item_variant_key(
                row[variant_col],
                row[size_col] if use_size else "",
                row[color_col] if use_color else "",
            ),
            axis=1,
        )
    else:
        variant_key_series = df[variant_col].apply(normalize_identifier)

    if fallback_item_col:
        gender_series = df[fallback_item_col].map(derive_gender_from_code)
    else:
        gender_series = pd.Series([""] * len(df), index=df.index)

    working = pd.DataFrame(
        {
            "GTIN/Barcode": variant_key_series,
            "D365 Count": pd.to_numeric(df[expected_col], errors="coerce").fillna(0),
            "D365 Counted": (
                pd.to_numeric(df[counted_col], errors="coerce").fillna(0)
                if counted_col else pd.to_numeric(df[expected_col], errors="coerce").fillna(0)
            ),
            "D365 Expected Location": mapped_location,
            "Item Description": (df[desc_col].astype(str).str.strip() if desc_col else ""),
            "Gender": gender_series,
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
                "D365 Counted": "sum",
                "D365 Expected Location": "first",
                "Item Description": "first",
                "Gender": "first",
                "Variant (Color/Size)": "first",
            }
        )
    )

    audit_profile = pd.DataFrame(columns=["Size Numeric", "Quantity Numeric"])
    if size_col:
        audit_profile = pd.DataFrame(
            {
                "Size Numeric": pd.to_numeric(df[size_col], errors="coerce"),
                "Quantity Numeric": pd.to_numeric(df[qty_col], errors="coerce"),
            }
        )

    return aggregated, key_mode, audit_profile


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


def suggested_retail_action(row: pd.Series) -> str:
    source = row["Discrepancy Source"]

    if source == SOURCE_PENDING_JOURNAL:
        d365_expected_location = str(row.get("D365 Expected Location", row.get("Location/Disposition", ""))).strip() or "-"
        return (
            f"This item has offsetting variance across locations (net zero globally) while D365 expects this line in `{d365_expected_location}`. "
            "Action: Verify location mapping and posting alignment in D365 before taking floor action."
        )

    if source == SOURCE_SYMMETRICAL_TRANSFER:
        return ACTION_SYMMETRICAL_TRANSFER

    if row["Nedap Count"] == 0 and row["D365 Count"] > 0:
        d365_expected_location = str(row.get("D365 Expected Location", row.get("Location/Disposition", ""))).strip() or "-"
        return (
            f"Item missing from physical count for `{d365_expected_location}`. "
            f"Action: Use iD Cloud 'Find Mode' to search."
        )

    if row["Nedap Count"] > 0 and row["D365 Count"] == 0:
        d365_expected_location = str(row.get("D365 Expected Location", row.get("Location/Disposition", ""))).strip() or "-"
        return (
            f"Item found on floor but not in D365 `{d365_expected_location}` ledger. "
            f"Action: Investigate unreceived Transfer Orders."
        )

    if row["Delta"] < 0:
        d365_expected_location = str(row.get("D365 Expected Location", row.get("Location/Disposition", ""))).strip() or "-"
        return (
            f"Ledger Deficit: Fewer tags scanned than D365 expects at `{d365_expected_location}`. "
            f"Action: Perform a targeted recount and trace any open outbound movements or transfer orders."
        )

    if row["Delta"] > 0:
        d365_expected_location = str(row.get("D365 Expected Location", row.get("Location/Disposition", ""))).strip() or "-"
        return (
            f"Physical Over-count: More tags scanned than D365 expects at `{d365_expected_location}`. "
            f"Action: Validate inbound posting timing and confirm whether a journal is pending."
        )

    return ACTION_MATCH


def _clean_action_text(value: str) -> str:
    text = str(value or "").strip()
    if not text:
        return ""

    # Strip lightweight markdown artifacts and loose escapes for plain-text output.
    text = text.replace("\\", "")
    text = re.sub(r"\[(.*?)\]\((.*?)\)", r"\1", text)
    text = text.replace("[", "").replace("]", "")
    text = text.replace("`", "")
    text = text.replace("*", "")
    text = re.sub(r"\s+", " ", text).strip()

    chunks = [chunk.strip() for chunk in re.split(r"(?<=[.!?])\s+", text) if chunk.strip()]
    if not chunks:
        return text

    deduped = []
    seen = set()
    for chunk in chunks:
        key = normalize_text(chunk)
        if key in seen:
            continue
        seen.add(key)
        deduped.append(chunk)
    return " ".join(deduped)


def verify_reconciliation_integrity(view_df: pd.DataFrame, d365_audit_df: pd.DataFrame) -> Tuple[pd.DataFrame, bool]:
    working = view_df.copy()
    if "Virtual Location" not in working.columns and "Location/Disposition" in working.columns:
        working["Virtual Location"] = working["Location/Disposition"]

    if "Nedap Input Disposition" not in working.columns and "Location/Disposition" in working.columns:
        working["Nedap Input Disposition"] = ""

    if "D365 Expected Location" not in working.columns and "Location/Disposition" in working.columns:
        working["D365 Expected Location"] = working["Location/Disposition"]

    # A) Symmetrical Offset Sifting (Cross-Bucket Balance Check)
    non_zero = working[working["Delta"].ne(0)]
    group_cols = ["GTIN/Barcode", "Item Description", "Variant (Color/Size)"]
    for _, group in non_zero.groupby(group_cols, dropna=False):
        if group["Virtual Location"].nunique() < 2:
            continue

        positive_rows = list(group[group["Delta"] > 0].sort_values("Delta", ascending=False).index)
        negative_rows = list(group[group["Delta"] < 0].sort_values("Delta", ascending=True).index)
        paired_rows = []
        used_negative = set()
        for pos_idx in positive_rows:
            pos_delta = abs(float(working.at[pos_idx, "Delta"]))
            neg_idx = next(
                (
                    candidate_idx
                    for candidate_idx in negative_rows
                    if candidate_idx not in used_negative and abs(float(working.at[candidate_idx, "Delta"])) == pos_delta
                ),
                None,
            )
            if neg_idx is None:
                continue
            used_negative.add(neg_idx)
            paired_rows.extend([pos_idx, neg_idx])

            positive_location = str(working.at[pos_idx, "Virtual Location"])
            negative_location = str(working.at[neg_idx, "Virtual Location"])
            working.at[pos_idx, "Discrepancy Source"] = SOURCE_PENDING_JOURNAL
            working.at[neg_idx, "Discrepancy Source"] = SOURCE_PENDING_JOURNAL
            working.at[pos_idx, "Root Cause Group"] = ROOT_CAUSE_PENDING
            working.at[neg_idx, "Root Cause Group"] = ROOT_CAUSE_PENDING
            working.at[pos_idx, "D365 Expected Location"] = negative_location
            working.at[neg_idx, "D365 Expected Location"] = positive_location

        if not paired_rows:
            continue

    # Recompute the suggested action text from corrected row values.
    if "Suggested Retail Action" in working.columns:
        working["Suggested Retail Action"] = working.apply(suggested_retail_action, axis=1)

    # B) Mathematical Plausibility & Column Shifting Audit
    if not d365_audit_df.empty:
        comparable = d365_audit_df.dropna(subset=["Size Numeric", "Quantity Numeric"]).copy()
        if len(comparable) >= 10:
            mirror_ratio = (comparable["Size Numeric"] == comparable["Quantity Numeric"]).mean()
            if mirror_ratio > 0.8:
                st.warning(
                    "Data Ingestion Disruption: Quantity metrics show high correlation with item sizes. "
                    "Please check column mappings before relying on these figures."
                )
                return working, False

    # C) Dynamic Text De-duplication Layer
    if "Suggested Retail Action" in working.columns:
        working["Suggested Retail Action"] = working["Suggested Retail Action"].apply(_clean_action_text)

    return working, True


def build_styled_table(df: pd.DataFrame) -> Styler:
    def row_style(row: pd.Series):
        source = row["Discrepancy Source"]
        if source == SOURCE_SYMMETRICAL_TRANSFER:
            return ["background-color: #e6f4ff; color: #0f4c81;"] * len(row)
        if source == SOURCE_PENDING_JOURNAL:
            return ["background-color: #f2e8ff; color: #5a2f82;"] * len(row)
        if source == SOURCE_MISALIGNMENT:
            return ["background-color: #e8eaff; color: #3730a3;"] * len(row)
        if source == SOURCE_OVERCOUNT:
            return ["background-color: #fff7e6; color: #8f6200;"] * len(row)
        if source == SOURCE_LEDGER_DEFICIT:
            return ["background-color: #fdeff0; color: #a1303b;"] * len(row)
        return ["background-color: #eef8ef; color: #2e7d32;"] * len(row)

    count_fmt = {
        col: "{:.0f}"
        for col in ("Nedap Count", "Nedap Scanned", "D365 On-hand", "D365 Counted", "D365 Count")
        if col in df.columns
    }
    if "Delta" in df.columns:
        count_fmt["Delta"] = format_delta
    return (
        df.style.apply(row_style, axis=1)
        .format(count_fmt)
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
    if column in {"Nedap Count", "D365 Count", "D365 On-hand", "D365 Counted", "Abs Delta"}:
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

    # Usable A4 width: 210mm - 10mm left - 10mm right = 190mm.
    # Widths below are preferred defaults; we auto-scale down if the selected
    # column set exceeds printable width to avoid right-edge clipping.
    col_widths_map = {
        "GTIN/Barcode": 26 * mm,
        "Item number": 26 * mm,
        "Item Description": 36 * mm,
        "Gender": 16 * mm,
        "Variant (Color/Size)": 22 * mm,
        "Virtual Location": 20 * mm,
        "Nedap Input Disposition": 24 * mm,
        "Location/Disposition": 18 * mm,
        "Nedap Count": 15 * mm,
        "D365 Count": 15 * mm,
        "D365 On-hand": 16 * mm,
        "D365 Counted": 16 * mm,
        "Delta": 13 * mm,
        "Abs Delta": 13 * mm,
        "Discrepancy Source": 32 * mm,
        "Suggested Retail Action": 114 * mm,
    }
    col_widths = [col_widths_map.get(col, 20 * mm) for col in table_columns]

    usable_width = 190 * mm
    total_width = sum(col_widths)
    if total_width > usable_width and total_width > 0:
        scale = usable_width / total_width
        col_widths = [width * scale for width in col_widths]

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
            SOURCE_SYMMETRICAL_TRANSFER: "#e6f4ff",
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
    summary_metrics: Iterable[Tuple[str, str]],
    location_breakdown: pd.DataFrame,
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
    filter_rows = []
    if location_filter_values:
        filter_rows.append(
            [Paragraph("<b>Locations</b>", styles["table_cell"]), Paragraph(", ".join(location_filter_values), styles["table_cell"])]
        )
    filter_rows.extend(
        [
            [Paragraph("<b>Statuses</b>", styles["table_cell"]), Paragraph(", ".join(statuses), styles["table_cell"])],
            [Paragraph("<b>Root Cause</b>", styles["table_cell"]), Paragraph(root_cause_filter, styles["table_cell"])],
            [Paragraph("<b>Search Term</b>", styles["table_cell"]), Paragraph(search_term if search_term else "(none)", styles["table_cell"])],
        ]
    )
    filter_table = Table(
        filter_rows,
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
        [[label, value] for label, value in summary_metrics],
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

    if location_breakdown is not None and not location_breakdown.empty:
        story.append(Spacer(1, 6))
        story.append(Paragraph("Virtual Location Breakdown", styles["h2"]))
        story.append(
            _table_from_dataframe(
                location_breakdown,
                columns=list(location_breakdown.columns),
                max_rows=len(location_breakdown),
                styles=styles,
            )
        )

    story.append(Spacer(1, 6))
    story.append(Paragraph("Priority Discrepancies (Top 30)", styles["h2"]))
    discrepancy_pdf = discrepancy_df[
        ~discrepancy_df["Discrepancy Source"].isin([SOURCE_PENDING_JOURNAL, SOURCE_SYMMETRICAL_TRANSFER])
    ].copy()
    discrepancy_pdf["Abs Delta"] = discrepancy_pdf["Delta"].abs()
    discrepancy_pdf = discrepancy_pdf.sort_values("Abs Delta", ascending=False)
    discrepancy_pdf = discrepancy_pdf.rename(
        columns={"GTIN/Barcode": "Item number", "D365 Count": "D365 On-hand"}
    )
    story.append(
        _table_from_dataframe(
            discrepancy_pdf,
            columns=[
                "Item number",
                "Item Description",
                "Gender",
                "Variant (Color/Size)",
                "Nedap Count",
                "D365 On-hand",
                "D365 Counted",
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
    actions_pdf = discrepancy_df.rename(columns={"GTIN/Barcode": "Item number"})
    story.append(
        _table_from_dataframe(
            actions_pdf,
            columns=[
                "Item number",
                "Gender",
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


def load_d365_compare_file(file_obj, file_label: str) -> Tuple[pd.DataFrame, Dict[str, object]]:
    try:
        file_obj.seek(0)
        df = pd.read_excel(file_obj)
    except Exception as exc:
        raise ValueError(f"Unable to read D365 comparison file '{file_obj.name}': {exc}") from exc

    df.columns = df.columns.str.strip()

    item_col = D365_ITEM if D365_ITEM in df.columns else find_first_column(df.columns, ["item number", "item", "sku"])
    name_col = D365_NAME if D365_NAME in df.columns else find_first_column(df.columns, ["product name", "item name"])
    size_col = D365_SIZE if D365_SIZE in df.columns else find_first_column(df.columns, ["size"])
    on_hand_col = D365_EXPECTED if D365_EXPECTED in df.columns else find_first_column(df.columns, ["on-hand", "on hand"])
    counted_col = D365_COUNTED if D365_COUNTED in df.columns else find_first_column(df.columns, ["counted"])

    required = {
        "Item number": item_col,
        "Product name": name_col,
        "Size": size_col,
        "On-hand": on_hand_col,
        "Counted": counted_col,
    }
    missing = [label for label, column in required.items() if not column]
    if missing:
        raise ValueError(
            f"D365 comparison file '{file_obj.name}' is missing required column(s): {', '.join(missing)}."
        )

    working = pd.DataFrame(
        {
            "Item number": df[item_col].apply(normalize_identifier),
            "Product name": df[name_col].fillna("").astype(str).str.strip(),
            "Size": df[size_col].fillna("").astype(str).str.strip(),
            f"{file_label} On-hand": pd.to_numeric(df[on_hand_col], errors="coerce").fillna(0),
            f"{file_label} Counted": pd.to_numeric(df[counted_col], errors="coerce").fillna(0),
            f"{file_label} Present": True,
        }
    )

    working = working[working["Item number"].ne("")]
    grouped = (
        working.groupby(["Item number", "Product name", "Size"], as_index=False)
        .agg(
            {
                f"{file_label} On-hand": "sum",
                f"{file_label} Counted": "sum",
                f"{file_label} Present": "max",
            }
        )
    )

    summary = {
        "File": file_label,
        "Filename": file_obj.name,
        "Unique item keys": int(len(grouped)),
        "Total On-hand": int(grouped[f"{file_label} On-hand"].sum()),
        "Total Counted": int(grouped[f"{file_label} Counted"].sum()),
    }
    return grouped, summary


def build_d365_comparison(file_objs) -> Tuple[pd.DataFrame, pd.DataFrame, Iterable[str], Iterable[str], Iterable[str]]:
    merged = None
    summaries = []
    file_labels = []

    for idx, file_obj in enumerate(file_objs, start=1):
        file_label = f"File {idx}"
        file_labels.append(file_label)
        part, summary = load_d365_compare_file(file_obj, file_label)
        summaries.append(summary)
        if merged is None:
            merged = part
        else:
            merged = pd.merge(
                merged,
                part,
                on=["Item number", "Product name", "Size"],
                how="outer",
            )

    if merged is None:
        merged = pd.DataFrame(columns=["Item number", "Product name", "Size"])

    on_hand_cols = [f"{label} On-hand" for label in file_labels]
    counted_cols = [f"{label} Counted" for label in file_labels]
    present_cols = [f"{label} Present" for label in file_labels]

    for col in on_hand_cols + counted_cols:
        if col in merged.columns:
            merged[col] = merged[col].fillna(0).astype(int)
    for col in present_cols:
        if col in merged.columns:
            merged[col] = merged[col].eq(True)

    merged["Files Present"] = merged[present_cols].sum(axis=1) if present_cols else 0
    merged["Present In All Files"] = merged["Files Present"].eq(len(file_labels))
    if counted_cols:
        merged["Counted Range"] = merged[counted_cols].max(axis=1) - merged[counted_cols].min(axis=1)
    else:
        merged["Counted Range"] = 0
    if on_hand_cols:
        merged["On-hand Range"] = merged[on_hand_cols].max(axis=1) - merged[on_hand_cols].min(axis=1)
    else:
        merged["On-hand Range"] = 0

    if len(file_labels) == 2:
        merged["Counted Delta (File 2 - File 1)"] = merged[f"{file_labels[1]} Counted"] - merged[f"{file_labels[0]} Counted"]
        merged["On-hand Delta (File 2 - File 1)"] = merged[f"{file_labels[1]} On-hand"] - merged[f"{file_labels[0]} On-hand"]

    merged = merged.sort_values(
        by=["Present In All Files", "Counted Range", "On-hand Range", "Item number"],
        ascending=[True, False, False, True],
    )

    return merged, pd.DataFrame(summaries), file_labels, on_hand_cols, counted_cols


def render_reconciliation_tab() -> None:
    c1, c2 = st.columns([1, 1.4])
    with c1:
        nedap_file = st.file_uploader(
            "Nedap count file (.xlsx or .csv)",
            type=["xlsx", "csv"],
            accept_multiple_files=False,
            key="nedap_upload",
        )

    with c2:
        d365_files = st.file_uploader(
            "D365 journal files (max 4: Store, VM, NSL, DAM)",
            type=["xlsx"],
            accept_multiple_files=True,
            key="d365_upload",
        )

    if len(d365_files) > 4:
        st.warning("More than 4 D365 files uploaded; using the first 4.")
        d365_files = d365_files[:4]

    if not nedap_file or not d365_files:
        st.info("Upload a Nedap file and at least one D365 file to begin.")
        return

    detected_file_locations = {
        file_obj.name: detect_d365_file_location(file_obj) for file_obj in d365_files
    }
    d365_locations_identifiable = all(detected_file_locations.values())
    location_variance_available = False

    st.sidebar.header("Mapping & Filters" if d365_locations_identifiable else "Filters")

    file_location_map: Dict[str, str] = {}
    if d365_locations_identifiable:
        for idx, file_obj in enumerate(d365_files):
            detected_location = detected_file_locations[file_obj.name]
            default_idx = LOCATION_OPTIONS.index(detected_location)
            selected_location = st.sidebar.selectbox(
                f"{file_obj.name}",
                LOCATION_OPTIONS,
                index=default_idx,
                key=f"map_{idx}_{normalize_key(file_obj.name)}_{detected_location}",
                help="Detected from the D365 filename or Warehouse/location column; override if needed.",
            )
            file_location_map[file_obj.name] = selected_location
    else:
        file_location_map = {file_obj.name: "All" for file_obj in d365_files}
        st.sidebar.info(
            "Location analysis is unavailable because one or more D365 journals do not identify a location. "
            "Counts are reconciled across all locations."
        )

    rollup_incompatible = st.sidebar.checkbox(
        "Reconcile size-incompatible items at item level",
        value=True,
        help=(
            "Socks, kids, and one-size accessories often use different size labels in Nedap vs D365. "
            "When on, these items match by item number (all sizes combined) to avoid false discrepancies."
        ),
    )
    # Negotiate the match key before loading. A D365 export without a barcode/GTIN
    # falls back to the item number, but matching on the item number alone collapses
    # every size of a style into one bucket. We rebuild a GTIN-equivalent key from
    # item number + size (+ color) so each physical variant reconciles correctly.
    # Color is only added when every matched source carries a distinct color column;
    # otherwise color is already embedded in the article/item number and size alone
    # reconstructs the variant.
    try:
        d365_column_map = {f.name: peek_source_columns(f, "d365") for f in d365_files}
    except Exception as exc:
        st.error(f"Unable to read a D365 file header: {exc}")
        return

    item_mode_columns = [
        cols
        for cols in d365_column_map.values()
        if not find_first_column(cols, VARIANT_KEY_CANDIDATES)
    ]
    variant_components: Optional[Set[str]] = None
    if item_mode_columns:
        try:
            nedap_columns = peek_source_columns(nedap_file, "nedap")
        except Exception as exc:
            st.error(f"Unable to read the Nedap file header: {exc}")
            return
        component_sets = [detect_variant_components(nedap_columns)]
        component_sets.extend(detect_variant_components(cols) for cols in item_mode_columns)
        variant_components = set.intersection(*component_sets)

    d365_aggregates = []
    d365_audit_profiles = []
    d365_key_modes: Set[str] = set()
    for file_obj in d365_files:
        mapped_location = file_location_map[file_obj.name]
        try:
            d365_part, key_mode, audit_profile = load_d365_file(
                file_obj, mapped_location, variant_components=variant_components
            )
            d365_aggregates.append(d365_part)
            d365_audit_profiles.append(audit_profile)
            d365_key_modes.add(key_mode)
        except ValueError as exc:
            st.error(str(exc))
            return

    nedap_key_mode = "item" if "item" in d365_key_modes else "variant"
    try:
        nedap_agg = load_nedap_file(
            nedap_file, key_mode=nedap_key_mode, variant_components=variant_components
        )
    except ValueError as exc:
        st.error(str(exc))
        return

    d365_master = pd.concat(d365_aggregates, ignore_index=True)
    d365_agg = (
        d365_master.groupby(["GTIN/Barcode", "Location/Disposition"], as_index=False)
        .agg(
            {
                "D365 Count": "sum",
                "D365 Counted": "sum",
                "Item Description": "first",
                "Gender": "first",
                "Variant (Color/Size)": "first",
            }
        )
    )
    d365_location_breakdown = (
        d365_agg.groupby("Location/Disposition", as_index=False)
        .agg({"D365 Count": "sum", "D365 Counted": "sum"})
        .rename(
            columns={
                "Location/Disposition": "D365 Warehouse",
                "D365 Count": "Expected (On-hand)",
                "D365 Counted": "Counted",
            }
        )
    )

    # Nedap does not carry a key that maps a scan to a D365 warehouse. Reconcile
    # both sources overall so warehouse rows cannot create false variances.
    nedap_agg = collapse_to_overall_inventory(nedap_agg, ["Nedap Count"])
    d365_agg = collapse_to_overall_inventory(d365_agg, ["D365 Count", "D365 Counted"])

    # --- Size-incompatibility handling ---------------------------------------
    # Flag Nedap sizes that use a different vocabulary than D365 (socks, kids,
    # one-size accessories). Snapshot the per-size detail for the diagnostic report,
    # then optionally roll those items up to item level so they reconcile.
    nedap_agg["Size Anomaly"] = nedap_agg["Nedap Size"].map(classify_size_anomaly)
    rollup_items = set(
        nedap_agg.loc[nedap_agg["Size Anomaly"].ne(""), "GTIN/Barcode"]
        .astype(str).str.split(" :: ", n=1).str[0]
    )
    d365_item_set = set(d365_agg["GTIN/Barcode"].astype(str).str.split(" :: ", n=1).str[0])
    size_anomaly_detail = nedap_agg[nedap_agg["Size Anomaly"].ne("")].copy()
    size_anomaly_detail["Item also in D365"] = (
        size_anomaly_detail["GTIN/Barcode"].astype(str).str.split(" :: ", n=1).str[0]
        .isin(d365_item_set).map({True: "Yes", False: "No"})
    )
    nedap_agg = nedap_agg.drop(columns=["Size Anomaly"])

    if rollup_incompatible and rollup_items:
        nedap_agg = collapse_size_incompatible(nedap_agg, rollup_items, ["Nedap Count"])
        d365_agg = collapse_size_incompatible(d365_agg, rollup_items, ["D365 Count", "D365 Counted"])
    else:
        nedap_agg["Size Rollup"] = False
        d365_agg["Size Rollup"] = False

    reconciled = pd.merge(
        nedap_agg,
        d365_agg,
        on=["GTIN/Barcode", "Location/Disposition"],
        how="outer",
        suffixes=("_Nedap", "_D365"),
    )

    reconciled["Nedap Count"] = reconciled["Nedap Count"].fillna(0)
    reconciled["D365 Count"] = reconciled["D365 Count"].fillna(0)
    if "D365 Counted" in reconciled.columns:
        reconciled["D365 Counted"] = reconciled["D365 Counted"].fillna(0)
    else:
        reconciled["D365 Counted"] = 0
    reconciled["Item Description"] = (
        reconciled["Item Description_Nedap"]
        .fillna(reconciled["Item Description_D365"])
        .fillna("")
    )
    reconciled["Nedap Variant"] = reconciled["Variant (Color/Size)_Nedap"].fillna("")
    reconciled["D365 Variant"] = reconciled["Variant (Color/Size)_D365"].fillna("")
    reconciled["Variant (Color/Size)"] = (
        reconciled["Variant (Color/Size)_Nedap"]
        .fillna(reconciled["Variant (Color/Size)_D365"])
        .fillna("")
    )
    reconciled["Gender"] = (
        reconciled["Gender_Nedap"]
        .fillna(reconciled["Gender_D365"])
        .fillna("")
    )
    if "Nedap Size" not in reconciled.columns:
        reconciled["Nedap Size"] = ""
    else:
        reconciled["Nedap Size"] = reconciled["Nedap Size"].fillna("")
    if "Size Rollup_Nedap" in reconciled.columns:
        reconciled["Size Rollup"] = (
            reconciled["Size Rollup_Nedap"]
            .fillna(reconciled["Size Rollup_D365"])
            .fillna(False)
            .astype(bool)
        )
    else:
        reconciled["Size Rollup"] = False
    reconciled.loc[reconciled["Size Rollup"], "Variant (Color/Size)"] = "(all sizes)"
    reconciled.loc[reconciled["Size Rollup"], "Nedap Size"] = "(multiple sizes)"
    reconciled["Location/Disposition"] = reconciled["Location/Disposition"].fillna("Store")

    if "Nedap Input Disposition" not in reconciled.columns:
        reconciled["Nedap Input Disposition"] = reconciled["Location/Disposition"]
    else:
        reconciled["Nedap Input Disposition"] = reconciled["Nedap Input Disposition"].fillna(reconciled["Location/Disposition"])

    if "D365 Expected Location" not in reconciled.columns:
        reconciled["D365 Expected Location"] = reconciled["Location/Disposition"]
    else:
        reconciled["D365 Expected Location"] = reconciled["D365 Expected Location"].fillna(reconciled["Location/Disposition"])

    reconciled["Delta"] = reconciled["Nedap Count"] - reconciled["D365 Count"]
    reconciled["Status"] = reconciled["Delta"].apply(get_reconciliation_status)

    reconciled = compute_discrepancy_source(reconciled)

    view_df = reconciled[
        [
            "GTIN/Barcode",
            "Item Description",
            "Gender",
            "Variant (Color/Size)",
            "Nedap Variant",
            "D365 Variant",
            "Nedap Size",
            "Size Rollup",
            "Location/Disposition",
            "Nedap Input Disposition",
            "D365 Expected Location",
            "Nedap Count",
            "D365 Count",
            "D365 Counted",
            "Delta",
            "Discrepancy Source",
            "Root Cause Group",
            "Status",
        ]
    ].copy()

    view_df["Virtual Location"] = view_df["D365 Expected Location"].fillna(view_df["Location/Disposition"])
    view_df["Nedap Input Disposition"] = view_df["Nedap Input Disposition"].fillna(view_df["Location/Disposition"])
    view_df["D365 Expected Location"] = view_df["D365 Expected Location"].fillna(view_df["Location/Disposition"])
    incompatible_item = (
        view_df["GTIN/Barcode"].astype(str).str.split(" :: ", n=1).str[0].isin(rollup_items)
    )
    view_df["Matching Level"] = "Variant level"
    view_df.loc[incompatible_item & view_df["Size Rollup"], "Matching Level"] = "Item level (sizes differ)"
    view_df.loc[incompatible_item & ~view_df["Size Rollup"], "Matching Level"] = "Size mismatch unresolved"

    view_df["Suggested Retail Action"] = view_df.apply(suggested_retail_action, axis=1)

    d365_audit_df = (
        pd.concat(d365_audit_profiles, ignore_index=True)
        if d365_audit_profiles
        else pd.DataFrame(columns=["Size Numeric", "Quantity Numeric"])
    )
    view_df, integrity_ok = verify_reconciliation_integrity(view_df, d365_audit_df)
    if not integrity_ok:
        return

    view_df = view_df.sort_values(by="Delta", key=lambda s: s.abs(), ascending=False)

    total_expected = int(view_df["D365 Count"].sum())
    total_counted = int(view_df["D365 Counted"].sum())
    total_scanned = int(view_df["Nedap Count"].sum())
    unique_expected_items = int(view_df.loc[view_df["D365 Count"].gt(0), "GTIN/Barcode"].nunique())
    unique_scanned_items = int(view_df.loc[view_df["Nedap Count"].gt(0), "GTIN/Barcode"].nunique())

    item_rollup = (
        view_df.groupby("GTIN/Barcode", as_index=False)
        .agg({"Nedap Count": "sum", "D365 Count": "sum"})
    )
    item_rollup["Item Delta"] = item_rollup["Nedap Count"] - item_rollup["D365 Count"]

    surplus_rows = view_df[view_df["Status"].eq("Surplus")]
    missing_rows = view_df[view_df["Status"].eq("Missing")]

    total_matched_items = int(item_rollup["Item Delta"].eq(0).sum())
    total_mismatched_items = int(item_rollup["Item Delta"].ne(0).sum())
    total_overages = int(surplus_rows["Delta"].clip(lower=0).sum())
    total_underages = int(missing_rows["Delta"].abs().sum())
    total_mismatched_quantity = int(total_overages + total_underages)
    total_matched_quantity = int(view_df[["Nedap Count", "D365 Count"]].min(axis=1).sum())
    total_discrepancy_lines = int(view_df["Status"].ne("Match").sum())
    total_compared_items = int(len(item_rollup))
    match_rate = (total_matched_items / total_compared_items * 100) if total_compared_items else 0.0

    def pct_qty(value: int) -> str:
        return f"{(value / total_expected * 100):.1f}%" if total_expected else "0.0%"

    def pct_items(value: int) -> str:
        return f"{(value / total_compared_items * 100):.1f}%" if total_compared_items else "0.0%"

    st.subheader("Executive Summary")
    st.caption(
        "D365 On-hand = expected (baseline) · Nedap = physical scan · D365 Counted = D365's recorded count · "
        "Variance = Scanned − Expected."
    )
    net_variance = int(view_df["Delta"].sum())
    s1, s2, s3, s4 = st.columns(4)
    s1.metric(
        "Net Variance",
        f"{net_variance:+,}",
        delta=f"{(net_variance / total_expected * 100 if total_expected else 0):+.1f}% of expected",
        delta_color="off",
        help="Total scanned units minus total expected units.",
    )
    s2.metric(
        "Units to Investigate",
        f"{total_mismatched_quantity:,}",
        delta=f"{pct_qty(total_mismatched_quantity)} of expected",
        delta_color="off",
        help="Total surplus plus total deficits.",
    )
    s3.metric(
        "Match Rate",
        f"{match_rate:.1f}%",
        delta=f"{total_matched_items:,} balanced items",
        delta_color="off",
        help="Balanced item keys divided by all compared item keys.",
    )
    s4.metric(
        "Mismatched Items",
        f"{total_mismatched_items:,}",
        delta=f"{pct_items(total_mismatched_items)} of compared",
        delta_color="off",
        help="Compared item keys whose scanned and expected quantities differ.",
    )

    with st.expander("Supporting metrics"):
        supporting_metrics = pd.DataFrame(
            [
                ("Expected Units (D365)", f"{total_expected:,}", "Reconciliation baseline"),
                ("Counted Units (D365)", f"{total_counted:,}", f"{pct_qty(total_counted)} of expected"),
                ("Scanned Units (Nedap)", f"{total_scanned:,}", f"{pct_qty(total_scanned)} of expected"),
                ("Balanced / Matched Quantity", f"{total_matched_quantity:,}", f"{pct_qty(total_matched_quantity)} of expected"),
                ("Total Surplus", f"{total_overages:,}", f"{pct_qty(total_overages)} of expected"),
                ("Total Deficits", f"{total_underages:,}", f"{pct_qty(total_underages)} of expected"),
                ("Unique Items Expected", f"{unique_expected_items:,}", "D365 item keys"),
                ("Unique Items Scanned", f"{unique_scanned_items:,}", "Nedap item keys"),
                ("Balanced / Matched Items", f"{total_matched_items:,}", f"{pct_items(total_matched_items)} of compared"),
                (
                    "Discrepancy Lines",
                    f"{total_discrepancy_lines:,}",
                    f"{(total_discrepancy_lines / len(view_df) * 100 if len(view_df) else 0):.1f}% of lines",
                ),
            ],
            columns=["Metric", "Value", "Context"],
        )
        st.dataframe(supporting_metrics, width="stretch", hide_index=True)

    breakdown = (
        view_df.assign(
            Matched_Qty=view_df[["Nedap Count", "D365 Count"]].min(axis=1),
            Overage_Qty=view_df["Delta"].where(view_df["Delta"].gt(0), 0),
            Underage_Qty=view_df["Delta"].abs().where(view_df["Delta"].lt(0), 0),
        )
        .groupby("Virtual Location", as_index=False)
        .agg({"Matched_Qty": "sum", "Overage_Qty": "sum", "Underage_Qty": "sum", "Delta": "sum"})
        .rename(columns={"Matched_Qty": "Matched Qty", "Overage_Qty": "Overage Qty", "Underage_Qty": "Underage Qty", "Delta": "Net Variance"})
    )
    if not breakdown.empty:
        breakdown["Virtual Location"] = pd.Categorical(breakdown["Virtual Location"], categories=LOCATION_OPTIONS, ordered=True)
        breakdown = breakdown.sort_values("Virtual Location")

    if d365_locations_identifiable:
        d365_location_breakdown["D365 Warehouse"] = pd.Categorical(
            d365_location_breakdown["D365 Warehouse"], categories=LOCATION_OPTIONS, ordered=True
        )
        d365_location_breakdown = d365_location_breakdown.sort_values("D365 Warehouse")
        st.caption("D365 inventory by warehouse")
        st.dataframe(
            d365_location_breakdown,
            width="stretch",
            hide_index=True,
        )
        st.caption(
            "Nedap scans are not assigned to D365 warehouses, so variance is calculated only for total inventory."
        )

    if location_variance_available:
        location_options = ["All"] + LOCATION_OPTIONS
        selected_locations = []
        st.sidebar.subheader("Locations")
        for loc in location_options:
            checked = st.sidebar.checkbox(loc, value=(loc == "All"))
            if checked:
                selected_locations.append(loc)

        if "All" in selected_locations or not selected_locations:
            location_filter_values = LOCATION_OPTIONS
        else:
            location_filter_values = selected_locations
    else:
        location_filter_values = ["All"]

    statuses = st.sidebar.multiselect(
        "Status",
        ["Match", "Surplus", "Missing"],
        default=["Match", "Surplus", "Missing"],
    )

    root_cause_options = [ROOT_CAUSE_ALL, ROOT_CAUSE_DEFICIT, ROOT_CAUSE_SURPLUS]
    if location_variance_available:
        root_cause_options[1:1] = [ROOT_CAUSE_PENDING, ROOT_CAUSE_MISALIGNMENT]
    root_cause_filter = st.sidebar.selectbox("Root cause", root_cause_options, index=0)

    search_term = st.sidebar.text_input("Search item number or description")

    filtered = view_df[
        view_df["Virtual Location"].isin(location_filter_values)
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
            .groupby("Virtual Location", as_index=False)["Abs_Delta"]
            .sum()
            .sort_values("Abs_Delta", ascending=False)
        )
        top_location = str(location_impact.iloc[0]["Virtual Location"])
        top_location_units = int(location_impact.iloc[0]["Abs_Delta"])
    else:
        top_location = "None"
        top_location_units = 0

    total_nedap = total_scanned
    total_d365 = total_expected
    net_variance = int(view_df["Delta"].sum())

    st.subheader("Filtered View Highlights")
    st.caption("Updates with the sidebar filters.")
    t1, t2 = st.columns(2)
    t1.metric("Discrepancy Lines", f"{discrepancy_lines:,}", delta=f"{discrepancy_rate:.1f}% of lines")
    if location_variance_available:
        t2.metric("Top Impact Location", top_location, delta=f"{top_location_units:,} units")
    else:
        t2.metric("Filtered Units to Investigate", f"{units_to_investigate:,}")

    reconciled_items = (
        int(
            size_anomaly_detail.loc[size_anomaly_detail["Item also in D365"].eq("Yes"), "GTIN/Barcode"]
            .astype(str).str.split(" :: ", n=1).str[0].nunique()
        )
        if not size_anomaly_detail.empty else 0
    )
    if reconciled_items:
        if rollup_incompatible:
            st.info(
                f"{reconciled_items:,} items use different size vocabularies in Nedap and D365. "
                "They are combined at item level and identified in the Matching Level column."
            )
        else:
            st.warning(
                f"{reconciled_items:,} items have unresolved Nedap/D365 size differences. "
                "Enable item-level reconciliation in the sidebar or review their Matching Level."
            )

    st.subheader("Reconciled Items")
    st.caption(
        "Includes balanced matches for a complete audit trail. Use the Status filter to show only Surplus or Missing rows."
    )

    display_df = filtered[
        [
            "GTIN/Barcode",
            "Item Description",
            "Gender",
            "Matching Level",
            "Nedap Variant",
            "D365 Variant",
            "Nedap Count",
            "D365 Count",
            "D365 Counted",
            "Delta",
            "Status",
            "Discrepancy Source",
            "Suggested Retail Action",
        ]
    ].rename(
        columns={
            "GTIN/Barcode": "Item number",
            "Nedap Count": "Nedap Scanned",
            "D365 Count": "D365 On-hand",
        }
    )
    display_df["Item number"] = display_df["Item number"].astype(str).str.split(" :: ", n=1).str[0]

    st.dataframe(
        build_styled_table(display_df),
        width="stretch",
        hide_index=True,
    )

    discrepancy_legend = []
    if location_variance_available:
        discrepancy_legend.extend(
            [
                '<span class="status-chip" style="background:#e6f4ff;color:#0f4c81">Net-Zero Cross-Location Variance</span>',
                '<span class="status-chip" style="background:#e8eaff;color:#3730a3">Disposition Misalignment</span>',
            ]
        )
    discrepancy_legend.extend(
        [
            '<span class="status-chip" style="background:#fff7e6;color:#8f6200">Nedap Over-count</span>',
            '<span class="status-chip" style="background:#fdeff0;color:#a1303b">Ledger Discrepancy</span>',
            '<span class="status-chip" style="background:#eef8ef;color:#2e7d32">Balanced Match</span>',
        ]
    )
    st.markdown(" &nbsp; ".join(discrepancy_legend), unsafe_allow_html=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    st.subheader("Export")
    st.caption("Exports match the filtered view above.")

    e1, e2, e3, e4 = st.columns(4)
    with e1:
        st.download_button(
            label="Filtered view (CSV)",
            data=display_df.to_csv(index=False).encode("utf-8"),
            file_name=f"inventory_reconciliation_filtered_{timestamp}.csv",
            mime="text/csv",
        )
    with e2:
        st.download_button(
            label="Filtered view (Excel)",
            data=to_excel_bytes(display_df, sheet_name="Filtered_View"),
            file_name=f"inventory_reconciliation_filtered_{timestamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with e3:
        discrepancy_export = display_df[display_df["Status"].ne("Match")]
        st.download_button(
            label="Discrepancies only (Excel)",
            data=to_excel_bytes(discrepancy_export, sheet_name="Discrepancies"),
            file_name=f"inventory_discrepancies_only_{timestamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    with e4:
        st.download_button(
            label="PDF report",
            data=to_pdf_bytes(
                view_df=display_df,
                discrepancy_df=discrepancy_df,
                nedap_file_name=nedap_file.name,
                d365_file_names=[f.name for f in d365_files],
                location_filter_values=(location_filter_values if location_variance_available else []),
                statuses=statuses,
                root_cause_filter=root_cause_filter,
                search_term=search_term,
                summary_metrics=[
                    ("Total Expected Units (D365 On-hand)", f"{total_expected:,}"),
                    ("Total Counted Units (D365)", f"{total_counted:,}"),
                    ("Total Scanned Units (Nedap)", f"{total_scanned:,}"),
                    ("Total Unique Items Expected", f"{unique_expected_items:,}"),
                    ("Total Unique Items Scanned", f"{unique_scanned_items:,}"),
                    ("Total Matched Items", f"{total_matched_items:,} ({pct_items(total_matched_items)})"),
                    ("Total Matched Quantity", f"{total_matched_quantity:,} ({pct_qty(total_matched_quantity)})"),
                    ("Total Mismatched Items", f"{total_mismatched_items:,} ({pct_items(total_mismatched_items)})"),
                    ("Total Mismatched Quantity", f"{total_mismatched_quantity:,} ({pct_qty(total_mismatched_quantity)})"),
                    ("Total Overages [Surplus]", f"{total_overages:,} ({pct_qty(total_overages)})"),
                    ("Total Underages [Deficits]", f"{total_underages:,} ({pct_qty(total_underages)})"),
                    ("Net Variance", f"{net_variance:+,}"),
                    ("Match Rate %", f"{match_rate:.1f}%"),
                    ("Discrepancy Lines (Filtered)", f"{discrepancy_lines:,} ({discrepancy_rate:.1f}% of filtered scope)"),
                    ("Units to Investigate (Filtered)", f"{units_to_investigate:,}"),
                    *(
                        [("Highest Impact Location", f"{top_location} ({top_location_units:,} units)")]
                        if location_variance_available else []
                    ),
                ],
                location_breakdown=(
                    breakdown[["Virtual Location", "Matched Qty", "Overage Qty", "Underage Qty", "Net Variance"]]
                    if location_variance_available else pd.DataFrame()
                ),
            ),
            file_name=f"inventory_reconciliation_report_{timestamp}.pdf",
            mime="application/pdf",
        )


def render_d365_compare_tab() -> None:
    st.subheader("Compare D365 Journals")
    st.caption(
        "Upload 2+ D365 journals to compare the same items by Item number, Product name, and Size."
    )

    compare_files = st.file_uploader(
        "D365 journal files (2 or more)",
        type=["xlsx"],
        accept_multiple_files=True,
        key="d365_compare_upload",
    )

    if not compare_files:
        st.info("Upload 2+ D365 journal files to compare.")
        return

    if len(compare_files) < 2:
        st.info("Add one more D365 file to start the comparison.")
        return

    try:
        comparison_df, summary_df, file_labels, on_hand_cols, counted_cols = build_d365_comparison(compare_files)
    except ValueError as exc:
        st.error(str(exc))
        return

    st.caption("Uploaded files")
    st.dataframe(summary_df, width="stretch", hide_index=True)

    common_items = int(comparison_df["Present In All Files"].sum())
    partial_items = int(len(comparison_df) - common_items)
    counted_variance_items = int(comparison_df["Counted Range"].gt(0).sum())
    on_hand_variance_items = int(comparison_df["On-hand Range"].gt(0).sum())

    m1, m2, m3, m4 = st.columns(4)
    m1.metric("Item Keys", f"{len(comparison_df):,}")
    m2.metric("Present In All Files", f"{common_items:,}")
    m3.metric("Missing In Some Files", f"{partial_items:,}")
    m4.metric("Counted Differences", f"{counted_variance_items:,}")

    m5, m6 = st.columns(2)
    m5.metric("On-hand Differences", f"{on_hand_variance_items:,}")
    m6.metric("Files Compared", f"{len(file_labels):,}")

    f1, f2, f3 = st.columns([1, 1, 1.4])
    presence_filter = f1.selectbox(
        "Presence",
        ["All items", "Only items present in all files", "Only items missing in some files"],
        key="compare_presence_filter",
    )
    difference_filter = f2.selectbox(
        "Quantity",
        ["All rows", "Counted differences only", "On-hand differences only", "Any quantity difference"],
        key="compare_difference_filter",
    )
    search_term = f3.text_input(
        "Search (item, name, or size)",
        key="compare_search_term",
    )

    filtered = comparison_df.copy()
    if presence_filter == "Only items present in all files":
        filtered = filtered[filtered["Present In All Files"]]
    elif presence_filter == "Only items missing in some files":
        filtered = filtered[~filtered["Present In All Files"]]

    if difference_filter == "Counted differences only":
        filtered = filtered[filtered["Counted Range"].gt(0)]
    elif difference_filter == "On-hand differences only":
        filtered = filtered[filtered["On-hand Range"].gt(0)]
    elif difference_filter == "Any quantity difference":
        filtered = filtered[
            filtered["Counted Range"].gt(0) | filtered["On-hand Range"].gt(0)
        ]

    if search_term.strip():
        term = normalize_text(search_term)
        filtered = filtered[
            filtered["Item number"].astype(str).str.lower().str.contains(term)
            | filtered["Product name"].astype(str).str.lower().str.contains(term)
            | filtered["Size"].astype(str).str.lower().str.contains(term)
        ]

    display_columns = [
        "Item number",
        "Product name",
        "Size",
        "Files Present",
        "Present In All Files",
    ] + on_hand_cols + counted_cols + ["On-hand Range", "Counted Range"]

    if len(file_labels) == 2:
        display_columns.extend([
            "On-hand Delta (File 2 - File 1)",
            "Counted Delta (File 2 - File 1)",
        ])

    display_df = filtered[display_columns].copy()
    display_df["Present In All Files"] = display_df["Present In All Files"].map({True: "Yes", False: "No"})

    st.subheader("Comparison Table")
    st.caption("Each file keeps its own On-hand and Counted quantities for side-by-side review.")
    st.dataframe(display_df, width="stretch", hide_index=True)

    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    x1, x2 = st.columns(2)
    with x1:
        st.download_button(
            label="Comparison (CSV)",
            data=display_df.to_csv(index=False).encode("utf-8"),
            file_name=f"d365_inventory_comparison_{timestamp}.csv",
            mime="text/csv",
        )
    with x2:
        st.download_button(
            label="Comparison (Excel)",
            data=to_excel_bytes(display_df, sheet_name="D365_Comparison"),
            file_name=f"d365_inventory_comparison_{timestamp}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )


def main() -> None:
    st.set_page_config(page_title="Inventory Reconciliation", page_icon="📦", layout="wide")
    inject_custom_css()

    st.title("Inventory Reconciliation Dashboard")
    st.caption("Reconcile a Nedap count against D365, or compare D365 journals directly.")

    reconciliation_tab, compare_tab = st.tabs(["Nedap vs D365", "Compare D365 Files"])
    with reconciliation_tab:
        render_reconciliation_tab()
    with compare_tab:
        render_d365_compare_tab()


if __name__ == "__main__":
    main()
