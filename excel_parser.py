"""
excel_parser.py
Parses the order Excel sheet into structured line items.

Key behaviours:
  - Header row is auto-detected by scanning for known column names.
    Row number is NOT assumed — works regardless of how many title/blank
    rows appear above the header.
  - SKU prefix is derived from Acc Name (case-sensitive):
      "5000" present anywhere in string  → Q8568  (5000m variant)
      "5000" absent                      → P8568  (2500m variant)
  - Full SKU = prefix + Shadeno*  e.g. P8568T100704
"""

import pandas as pd
from typing import Optional


class ExcelParseError(Exception):
    pass


REQUIRED_COLUMNS = {"IONO", "Acc Name", "Shadeno*", "Color", "PO Qty*"}


def _detect_header_row(file) -> int:
    """
    Scan up to the first 20 rows looking for one that contains
    all REQUIRED_COLUMNS. Returns the 0-based row index.
    """
    df_probe = pd.read_excel(file, header=None, nrows=20, dtype=str)
    for i, row in df_probe.iterrows():
        values = {str(v).strip() for v in row if pd.notna(v) and str(v).strip()}
        if REQUIRED_COLUMNS.issubset(values):
            return i
    raise ExcelParseError(
        f"Header row not found. Expected columns: {', '.join(REQUIRED_COLUMNS)}. "
        "Please check the uploaded file."
    )


def _resolve_sku_prefix(acc_name: str) -> Optional[str]:
    """
    Case-sensitive SKU prefix resolution from Acc Name string.
    The sole distinguishing factor is whether '5000' appears in the string:
      '5000' present  → Q8568  (5000m variant)
      '5000' absent   → P8568  (2500m variant)
    Returns 'Q8568', 'P8568', or None if acc_name is blank.
    """
    if not acc_name:
        return None
    return "Q8568" if "5000" in acc_name else "P8568"


def parse_order_excel(file) -> tuple[list[dict], list[str]]:
    """
    Parse an uploaded Excel file.

    Returns:
        (rows, warnings)
        rows: list of dicts —
            iono, style_no, acc_name, shade_no, color, quantity, sku
        warnings: user-facing warning strings
    """
    warnings: list[str] = []

    # ── 1. Detect header ──────────────────────────────────────────────────────
    try:
        header_row = _detect_header_row(file)
    except ExcelParseError:
        raise
    except Exception as e:
        raise ExcelParseError(f"Could not open file: {e}")

    # ── 2. Load from header row onwards ───────────────────────────────────────
    try:
        if hasattr(file, "seek"):
            file.seek(0)
        df = pd.read_excel(file, header=header_row, dtype=str)
    except Exception as e:
        raise ExcelParseError(f"Failed to read data from file: {e}")

    df.columns = [str(c).strip() for c in df.columns]
    df.dropna(how="all", inplace=True)

    # ── 3. Parse each data row ────────────────────────────────────────────────
    rows:    list[dict] = []
    skipped: int        = 0

    for idx, row in df.iterrows():

        def cell(col: str) -> str:
            v = row.get(col, "")
            s = str(v).strip()
            return "" if s in ("", "nan", "None") else s

        iono     = cell("IONO")
        style_no = cell("Style No")
        acc_name = cell("Acc Name")
        shade_no = cell("Shadeno*")
        color    = cell("Color")
        qty_raw  = cell("PO Qty*")

        # Skip entirely blank rows
        if not any([iono, acc_name, shade_no, color, qty_raw]):
            continue

        # Check required fields
        missing = [
            f for f, v in [
                ("IONO", iono), ("Acc Name", acc_name),
                ("Shadeno*", shade_no), ("Color", color), ("PO Qty*", qty_raw)
            ] if not v
        ]
        if missing:
            warnings.append(f"Row {idx + 1}: skipped — missing: {', '.join(missing)}")
            skipped += 1
            continue

        # Parse quantity
        try:
            quantity = float(qty_raw.replace(",", ""))
            if quantity <= 0:
                raise ValueError("zero or negative")
        except ValueError:
            warnings.append(
                f"Row {idx + 1} (IONO {iono}): invalid quantity '{qty_raw}', skipped."
            )
            skipped += 1
            continue

        # Resolve SKU prefix (case-sensitive)
        prefix = _resolve_sku_prefix(acc_name)
        if prefix is None:
            warnings.append(
                f"Row {idx + 1} (IONO {iono}): cannot determine SKU prefix "
                f"from Acc Name '{acc_name}', skipped."
            )
            skipped += 1
            continue

        rows.append({
            "iono":     iono,
            "style_no": style_no,
            "acc_name": acc_name,
            "shade_no": shade_no,
            "color":    color,
            "quantity": quantity,
            "sku":      f"{prefix}{shade_no}",
        })

    if not rows:
        raise ExcelParseError(
            "No valid rows found after parsing. "
            "Check that the file has data below the header row."
        )

    if skipped:
        warnings.append(f"{skipped} row(s) skipped in total — see details above.")

    return rows, warnings
