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


REQUIRED_ORDER_COLUMNS = {"IONO", "Acc Name", "Shadeno*", "Color", "PO Qty*"}
REQUIRED_BILL_COLUMNS = {
    "INVOICE NUMBER", "INVOICE TYPE", "INVOICE DATE",
    "K1 CODE", "K2 CODE", "K3 CODE", "CUSTOMER NAME", "QTY"
}


def _detect_header_row(file, required_columns: set) -> int:
    """
    Scan up to the first 20 rows looking for one that contains
    all required_columns. Returns the 0-based row index.
    Raises ExcelParseError("File format doesn't match") if not found.
    """
    try:
        df_probe = pd.read_excel(file, header=None, nrows=20, dtype=str)
        for i, row in df_probe.iterrows():
            values = {str(v).strip() for v in row if pd.notna(v) and str(v).strip()}
            if required_columns.issubset(values):
                return i
    except ExcelParseError:
        raise
    except Exception:
        raise ExcelParseError("File format doesn't match")

    raise ExcelParseError("File format doesn't match")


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
    Parse an uploaded Order Excel file.

    Returns:
        (rows, warnings)
        rows: list of dicts —
            iono, style_no, acc_name, shade_no, color, quantity, sku
        warnings: user-facing warning strings
    """
    warnings: list[str] = []

    try:
        header_row = _detect_header_row(file, REQUIRED_ORDER_COLUMNS)
    except ExcelParseError:
        raise
    except Exception:
        raise ExcelParseError("File format doesn't match")

    try:
        if hasattr(file, "seek"):
            file.seek(0)
        df = pd.read_excel(file, header=header_row, dtype=str)
    except Exception:
        raise ExcelParseError("File format doesn't match")

    df.columns = [str(c).strip() for c in df.columns]
    if not REQUIRED_ORDER_COLUMNS.issubset(set(df.columns)):
        raise ExcelParseError("File format doesn't match")

    df.dropna(how="all", inplace=True)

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

        if not any([iono, acc_name, shade_no, color, qty_raw]):
            continue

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
        raise ExcelParseError("File format doesn't match")

    if skipped:
        warnings.append(f"{skipped} row(s) skipped in total — see details above.")

    return rows, warnings


def parse_bill_excel(file) -> tuple[dict[str, list[dict]], list[str]]:
    """
    Parse an uploaded Bill Excel file into structured line items grouped by invoice number.

    Returns:
        (invoice_groups, warnings)
        invoice_groups: dict mapping invoice_number (str) -> list of row dicts:
            {
                "invoice_number": str,
                "invoice_type":   str,
                "invoice_date":   str,
                "k1_code":        str,
                "k2_code":        str,
                "k3_code":        str,
                "customer_name":  str,
                "quantity":       float,
                "sku":            str,
            }
        warnings: user-facing warning strings
    """
    warnings: list[str] = []

    try:
        header_row = _detect_header_row(file, REQUIRED_BILL_COLUMNS)
    except ExcelParseError:
        raise
    except Exception:
        raise ExcelParseError("File format doesn't match")

    try:
        if hasattr(file, "seek"):
            file.seek(0)
        df = pd.read_excel(file, header=header_row, dtype=str)
    except Exception:
        raise ExcelParseError("File format doesn't match")

    df.columns = [str(c).strip() for c in df.columns]
    if not REQUIRED_BILL_COLUMNS.issubset(set(df.columns)):
        raise ExcelParseError("File format doesn't match")

    df.dropna(how="all", inplace=True)

    invoice_groups: dict[str, list[dict]] = {}
    skipped: int = 0

    for idx, row in df.iterrows():

        def cell(col: str) -> str:
            v = row.get(col, "")
            s = str(v).strip()
            return "" if s in ("", "nan", "None") else s

        inv_num   = cell("INVOICE NUMBER")
        inv_type  = cell("INVOICE TYPE")
        inv_date  = cell("INVOICE DATE")
        k1_code   = cell("K1 CODE")
        k2_code   = cell("K2 CODE")
        k3_code   = cell("K3 CODE")
        cust_name = cell("CUSTOMER NAME")
        qty_raw   = cell("QTY")

        if not any([inv_num, inv_type, inv_date, k1_code, k2_code, k3_code, cust_name, qty_raw]):
            continue

        missing = [
            f for f, v in [
                ("INVOICE NUMBER", inv_num), ("K1 CODE", k1_code), ("QTY", qty_raw)
            ] if not v
        ]
        if missing:
            warnings.append(f"Row {idx + 1}: skipped — missing: {', '.join(missing)}")
            skipped += 1
            continue

        try:
            quantity = float(qty_raw.replace(",", ""))
            if quantity <= 0:
                raise ValueError("zero or negative")
        except ValueError:
            warnings.append(
                f"Row {idx + 1} (Invoice {inv_num}): invalid quantity '{qty_raw}', skipped."
            )
            skipped += 1
            continue

        sku     = f"{k1_code}{k3_code}" if k3_code else k1_code
        sku_alt = f"{k1_code}-{k3_code}" if k3_code else k1_code

        formatted_date = inv_date
        if inv_date:
            try:
                formatted_date = str(pd.to_datetime(inv_date).date())
            except Exception:
                formatted_date = inv_date

        item = {
            "invoice_number": inv_num,
            "invoice_type":   inv_type,
            "invoice_date":   formatted_date,
            "k1_code":        k1_code,
            "k2_code":        k2_code,
            "k3_code":        k3_code,
            "customer_name":  cust_name,
            "quantity":       quantity,
            "sku":            sku,
            "sku_alt":        sku_alt,
        }

        if inv_num not in invoice_groups:
            invoice_groups[inv_num] = []
        invoice_groups[inv_num].append(item)

    if not invoice_groups:
        raise ExcelParseError("File format doesn't match")

    if skipped:
        warnings.append(f"{skipped} row(s) skipped in total — see details above.")

    return invoice_groups, warnings

