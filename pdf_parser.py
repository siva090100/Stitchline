"""
pdf_parser.py
Parses supplier tax-invoice PDFs (Vardhman format) into bill line items.

Produces the same structure parse_bill_excel used to return, so the rest of
the bill flow (SKU lookup, validation, item mastering, bill creation) is
unchanged.

Column mapping from the PDF to the old Excel columns:
  Invoice No : P426027139        → INVOICE NUMBER
  "Tax Invoice"                  → INVOICE TYPE
  Date : 11-Nov-2026             → INVOICE DATE (→ 2026-11-11)
  Buyer (Bill To) name           → CUSTOMER NAME
  Item line "Q8548 AWN / 120 / 27 / . / Cone-Neutral white  55081000  100.000 ..."
      Item Code   Q8548          → K1 CODE
      Ticket      120            → K2 CODE
      Shade       AWN            → K3 CODE
      Qty         100.000        → QTY
  Also captured (extra): HSN, rate, value, brand, tex.
"""

import re
from datetime import datetime

import pdfplumber


class PDFParseError(Exception):
    pass


_NUM = r"-?[\d,]+(?:\.\d+)?"

# One line item, as it appears on the first text line of each row.
_ITEM_RE = re.compile(
    r"^(?P<sr>\d+)\s+"
    r"(?P<head>\S+(?:\s+\S+)*?)\s*/\s*"      # "<item code> <shade>"
    r"(?P<ticket>[^/]*?)\s*/\s*"
    r"(?P<tex>[^/]*?)\s*/\s*"
    r"(?P<brand>[^/]*?)\s*/\s*"
    r"(?P<uom_desc>.+?)\s+"
    r"(?P<hsn>\d{6,8})\s+"
    r"(?P<qty>" + _NUM + r")\s+"
    r"(?P<per_uom>" + _NUM + r")\s+"
    r"(?P<cases>\d+)\s+"
    r"(?P<net_wt>" + _NUM + r")\s+"
    r"(?P<rate>" + _NUM + r")\s+"
    r"(?P<value>" + _NUM + r")"
)
_INVOICE_NO_RE = re.compile(r"Invoice\s*No\s*:\s*(\S+)", re.I)
_DATE_RE       = re.compile(r"Invoice\s*No\s*:\s*\S+\s+Date\s*:\s*(\S+)", re.I)
_TYPE_RE       = re.compile(r"\b(Tax Invoice|Bill of Supply|Credit Note|Debit Note)\b", re.I)
_BUYER_RE      = re.compile(r"Name & Address of Buyer.*?\n\s*(?:\d+\s+)?(.+)", re.I)


def _to_float(s: str) -> float:
    return float(s.replace(",", ""))


def _format_date(raw: str) -> str:
    for fmt in ("%d-%b-%Y", "%d-%m-%Y", "%d/%m/%Y", "%d.%m.%Y", "%Y-%m-%d"):
        try:
            return str(datetime.strptime(raw, fmt).date())
        except ValueError:
            continue
    return raw


def _customer_name(first_page) -> str:
    # The buyer and consignee blocks sit side by side, so plain text merges
    # them on one line; the table cell for the buyer block is clean.
    for table in first_page.extract_tables():
        for row in table:
            for cell in row:
                if cell and "Address of Buyer" in cell:
                    m = _BUYER_RE.search(cell)
                    if m:
                        return m.group(1).strip()
    return ""


def _parse_single_pdf(file, label: str) -> tuple[str, list[dict], list[str]]:
    warnings: list[str] = []
    try:
        if hasattr(file, "seek"):
            file.seek(0)
        with pdfplumber.open(file) as pdf:
            pages_text = [(p.extract_text() or "") for p in pdf.pages]
            customer = _customer_name(pdf.pages[0]) if pdf.pages else ""
    except Exception:
        raise PDFParseError(f"{label}: could not read PDF")

    full_text = "\n".join(pages_text)

    m_no = _INVOICE_NO_RE.search(full_text)
    if not m_no:
        raise PDFParseError(f"{label}: invoice number not found — file format doesn't match")
    inv_num = m_no.group(1).strip()

    m_date = _DATE_RE.search(full_text)
    inv_date = _format_date(m_date.group(1).strip()) if m_date else ""
    if not inv_date:
        warnings.append(f"{label}: invoice date not found.")

    m_type = _TYPE_RE.search(full_text)
    inv_type = m_type.group(1).title() if m_type else ""

    items: list[dict] = []
    seen_sr: set[str] = set()
    for line in full_text.splitlines():
        m = _ITEM_RE.match(line.strip())
        if not m or m.group("sr") in seen_sr:
            continue
        seen_sr.add(m.group("sr"))

        head = m.group("head").split()
        k1_code = head[0]
        k3_code = "".join(head[1:])
        k2_code = m.group("ticket").strip()

        try:
            quantity = _to_float(m.group("qty"))
            if quantity <= 0:
                raise ValueError
        except ValueError:
            warnings.append(f"{label} line {m.group('sr')}: invalid quantity '{m.group('qty')}', skipped.")
            continue

        items.append({
            "invoice_number": inv_num,
            "invoice_type":   inv_type,
            "invoice_date":   inv_date,
            "k1_code":        k1_code,
            "k2_code":        k2_code,
            "k3_code":        k3_code,
            "customer_name":  customer,
            "quantity":       quantity,
            "sku":            f"{k1_code}{k3_code}" if k3_code else k1_code,
            "sku_alt":        f"{k1_code}-{k3_code}" if k3_code else k1_code,
            "hsn":            m.group("hsn"),
            "pdf_rate":       _to_float(m.group("rate")),
            "brand":          m.group("brand").strip(),
            "tex":            m.group("tex").strip(),
        })

    if not items:
        raise PDFParseError(f"{label}: no line items found — file format doesn't match")

    # Sanity check: highest serial number should equal the number of items read.
    max_sr = max(int(s) for s in seen_sr)
    if max_sr != len(seen_sr):
        missing = sorted(set(range(1, max_sr + 1)) - {int(s) for s in seen_sr})
        warnings.append(
            f"{label} (Invoice {inv_num}): could not read line(s) {', '.join(map(str, missing))} — please check."
        )

    return inv_num, items, warnings


def parse_bill_pdfs(files) -> tuple[dict[str, list[dict]], list[str]]:
    """
    Parse one or more uploaded invoice PDFs.

    Returns:
        (invoice_groups, warnings) — same shape parse_bill_excel returned:
        invoice_groups maps invoice_number -> list of line-item dicts.
    """
    if not isinstance(files, (list, tuple)):
        files = [files]

    invoice_groups: dict[str, list[dict]] = {}
    warnings: list[str] = []
    errors: list[str] = []

    for f in files:
        label = getattr(f, "name", "PDF")
        try:
            inv_num, items, w = _parse_single_pdf(f, label)
        except PDFParseError as e:
            errors.append(str(e))
            continue
        warnings.extend(w)
        if inv_num in invoice_groups:
            warnings.append(f"{label}: invoice {inv_num} already loaded from another file — skipped duplicate.")
            continue
        invoice_groups[inv_num] = items

    warnings = errors + warnings
    if not invoice_groups:
        raise PDFParseError("; ".join(errors) or "File format doesn't match")

    return invoice_groups, warnings
