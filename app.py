"""
app.py — Order & Bill Upload Portal
Streamlit frontend for uploading Excel order sheets and invoice PDFs
and creating Sales Orders and Bills in Zoho Books / Inventory.
"""

import io
import math
import os
from datetime import date

import pandas as pd
import streamlit as st

from excel_parser import ExcelParseError, parse_order_excel
from pdf_parser import PDFParseError, parse_bill_pdfs
from zoho_api import ZohoAPI, ZohoAPIError, ZohoAuthError

# ── Page config ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Stitchline International — Order & Bill Portal",
    page_icon="🧵",
    layout="centered",
)

st.markdown("""
<style>
    .stApp { background-color: #f8f7f4; }
    .main .block-container { max-width: 760px; padding-top: 1.75rem; }

    .portal-header {
        background: #1a1a2e; color: white;
        padding: 1.2rem 1.5rem; border-radius: 12px;
        margin-bottom: 1.5rem;
    }
    .portal-header h1 { font-size: 1.2rem; margin: 0 0 2px; font-weight: 600; }
    .portal-header p  { font-size: 0.8rem; margin: 0; opacity: 0.6; }

    .step-label {
        font-size: 0.72rem; font-weight: 700;
        letter-spacing: 0.07em; text-transform: uppercase;
        color: #888; margin-bottom: 0.3rem; margin-top: 0.8rem;
    }
    .chip-blue {
        display: inline-block; background: #e6f1fb; color: #185fa5;
        border-radius: 20px; padding: 3px 10px;
        font-size: 0.78rem; margin: 2px 2px;
    }
    .chip-amber {
        display: inline-block; background: #faeeda; color: #854f0b;
        border-radius: 20px; padding: 3px 10px;
        font-size: 0.78rem; margin: 2px 2px;
    }
    .chip-red {
        display: inline-block; background: #fce8e6; color: #a51d24;
        border-radius: 20px; padding: 3px 10px;
        font-size: 0.78rem; margin: 2px 2px;
    }
    .chip-green {
        display: inline-block; background: #eaf3de; color: #2e6612;
        border-radius: 20px; padding: 3px 10px;
        font-size: 0.78rem; margin: 2px 2px;
    }
    .success-box {
        background: #eaf3de; border: 1px solid #c0dd97;
        border-radius: 10px; padding: 1.2rem 1.5rem; text-align: center;
        margin-top: 1rem;
    }
    .success-box h3 { color: #3b6d11; margin: 0 0 6px; }
    .success-box p  { color: #444; margin: 0; font-size: 0.9rem; }

    .error-box {
        background: #fce8e6; border: 1px solid #f5c2c7;
        border-radius: 10px; padding: 1rem 1.2rem;
        margin-top: 1rem; margin-bottom: 1rem;
    }
    .error-box h4 { color: #a51d24; margin: 0 0 4px; font-size: 0.95rem; }
    .error-box p  { color: #555; margin: 0; font-size: 0.85rem; }
</style>
""", unsafe_allow_html=True)

# ── Header ────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="portal-header">
    <h1>Stitchline International 🧵 Order & Bill Upload Portal</h1>
    <p>Sales order & Bill creation · Zoho Integration</p>
</div>
""", unsafe_allow_html=True)


# ── Credentials ───────────────────────────────────────────────────────────────
def _load_creds() -> dict:
    keys = ["ZOHO_CLIENT_ID", "ZOHO_CLIENT_SECRET",
            "ZOHO_REFRESH_TOKEN", "ZOHO_ORG_ID"]
    return {k: (st.secrets.get(k) or os.getenv(k, "")) for k in keys}


creds = _load_creds()
if not all(creds.values()):
    st.error(
        "Zoho credentials are not configured. "
        "Add them to `.streamlit/secrets.toml` (local) "
        "or the Secrets panel (Streamlit Cloud)."
    )
    st.stop()

st.session_state.zoho = ZohoAPI(
    client_id     = creds["ZOHO_CLIENT_ID"],
    client_secret = creds["ZOHO_CLIENT_SECRET"],
    refresh_token = creds["ZOHO_REFRESH_TOKEN"],
    org_id        = creds["ZOHO_ORG_ID"],
)

api: ZohoAPI = st.session_state.zoho

# ── Navigation Tabs ───────────────────────────────────────────────────────────
tab_so, tab_bill = st.tabs(["📦 Sales Order Creation", "📄 Bill Generation"])

# ══════════════════════════════════════════════════════════════════════════════
# TAB 1 — Sales Order Creation
# ══════════════════════════════════════════════════════════════════════════════
with tab_so:
    st.markdown('<p class="step-label">Step 1 — Company</p>', unsafe_allow_html=True)

    if "so_contact_matches" not in st.session_state:
        st.session_state.so_contact_matches = []
    if "so_selected_contact" not in st.session_state:
        st.session_state.so_selected_contact = None

    col_input, col_btn = st.columns([4, 1])
    with col_input:
        customer_query = st.text_input(
            "Company name",
            placeholder="Type a company name then click Search…",
            help="Search is case-sensitive and matches against company names in Zoho.",
            label_visibility="collapsed",
            key="so_customer_query",
        )
    with col_btn:
        search_clicked = st.button("Search", use_container_width=True, key="so_search_btn")

    if search_clicked:
        if not customer_query or len(customer_query) < 2:
            st.warning("Enter at least 2 characters before searching.")
        else:
            with st.spinner("Searching companies…"):
                try:
                    st.session_state.so_contact_matches = api.search_contacts(customer_query)
                    st.session_state.so_selected_contact = None
                except ZohoAuthError as e:
                    st.error(f"Authentication error: {e}")
                    st.stop()
                except ZohoAPIError as e:
                    st.error(f"Company search error: {e}")
                    st.session_state.so_contact_matches = []

    if st.session_state.so_contact_matches:
        options = {c["contact_name"]: c for c in st.session_state.so_contact_matches}
        chosen  = st.selectbox("Select company", list(options.keys()), key="so_company_select")
        st.session_state.so_selected_contact = options[chosen]
        st.markdown(
            f'<span class="chip-blue">✓ {st.session_state.so_selected_contact["contact_name"]}</span>',
            unsafe_allow_html=True,
        )
    elif search_clicked and customer_query:
        st.warning(
            "No companies found. Search is case-sensitive — "
            "check the exact spelling as it appears in Zoho."
        )

    so_selected_contact = st.session_state.so_selected_contact

    st.markdown("---")

    st.markdown('<p class="step-label">Step 2 — Order details</p>', unsafe_allow_html=True)

    col1, col2 = st.columns(2)
    with col1:
        order_ref  = st.text_input("Reference number (optional)", placeholder="e.g. PO-2026-0043", key="so_ref")
    with col2:
        order_date = st.date_input("Order date", value=date.today(), format="DD/MM/YYYY", key="so_date")

    st.markdown("---")

    st.markdown('<p class="step-label">Step 3 — Upload order sheet</p>', unsafe_allow_html=True)

    uploaded_so_file = st.file_uploader(
        "Upload Excel file (.xlsx or .xls)",
        type=["xlsx", "xls"],
        help="Required columns: IONO, Acc Name, Shadeno*, Color, PO Qty*  "
             "The header row is detected automatically.",
        key="so_file_uploader",
    )

    so_parsed_rows: list[dict] | None = None
    so_sku_cache:   dict              = {}

    if uploaded_so_file:
        try:
            so_parsed_rows, parse_warnings = parse_order_excel(uploaded_so_file)
        except ExcelParseError as e:
            st.error(f"Could not parse file: {e}")
            so_parsed_rows = None

        if so_parsed_rows is not None:
            for w in parse_warnings:
                st.markdown(f'<span class="chip-amber">⚠ {w}</span>', unsafe_allow_html=True)

            st.markdown(f"**{len(so_parsed_rows)} valid rows parsed**")
            preview = pd.DataFrame(so_parsed_rows)[
                ["iono", "style_no", "acc_name", "shade_no", "color", "quantity", "sku"]
            ].copy()
            preview.columns = ["IONO", "Style No", "Acc Name", "Shade No", "Color", "Qty", "SKU"]
            preview["Qty"] = preview["Qty"].astype(int)
            st.dataframe(preview, use_container_width=True, hide_index=True)

            unique_skus = list(dict.fromkeys(r["sku"] for r in so_parsed_rows))
            st.markdown(
                f'<span class="chip-blue">'
                f'{len(unique_skus)} unique SKU(s) to look up across {len(so_parsed_rows)} rows'
                f'</span>',
                unsafe_allow_html=True,
            )

            with st.spinner(f"Looking up {len(unique_skus)} SKU(s) in Zoho Inventory…"):
                try:
                    so_sku_cache = api.get_items_bulk(unique_skus)
                except ZohoAuthError as e:
                    st.error(f"Auth error during item lookup: {e}")
                    so_parsed_rows = None
                    so_sku_cache   = {}
                except ZohoAPIError as e:
                    st.error(f"Items API error: {e}")
                    so_parsed_rows = None
                    so_sku_cache   = {}

            if so_sku_cache:
                for sku, item in so_sku_cache.items():
                    if item:
                        matched = item.get("matched_sku", sku)
                        st.markdown(
                            f'<span class="chip-blue">'
                            f'✓ {sku} → matched as {matched} (rate: {item["rate"]}, unit: {item["unit"]})'
                            f'</span>',
                            unsafe_allow_html=True,
                        )
                    else:
                        st.markdown(
                            f'<span class="chip-amber">✗ Not found in Zoho: {sku}</span>',
                            unsafe_allow_html=True,
                        )

    st.markdown("---")

    st.markdown('<p class="step-label">Step 4 — Create sales order</p>', unsafe_allow_html=True)

    so_matched_rows   = []
    so_unmatched_rows = []

    if so_parsed_rows and so_sku_cache:
        for r in so_parsed_rows:
            if so_sku_cache.get(r["sku"]):
                so_matched_rows.append(r)
            else:
                so_unmatched_rows.append(r)

    if so_unmatched_rows:
        st.markdown("### ⚠️ Unmatched Sales Order Line Items")
        st.markdown(
            f'<span class="chip-amber">'
            f'⚠ {len(so_unmatched_rows)} row(s) skipped — SKU not found in Zoho.'
            f'</span>',
            unsafe_allow_html=True,
        )

        unmatched_df = pd.DataFrame(so_unmatched_rows)[
            ["iono", "style_no", "acc_name", "shade_no", "color", "quantity", "sku"]
        ].copy()
        unmatched_df.columns = ["IONO", "Style No", "Acc Name", "Shade No", "Color", "Qty", "SKU"]
        unmatched_df["Qty"] = unmatched_df["Qty"].astype(int)
        unmatched_df["Status"] = "SKU not found in Zoho Inventory"

        st.dataframe(unmatched_df, use_container_width=True, hide_index=True)

        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            unmatched_df.to_excel(writer, index=False, sheet_name="Unmatched SKUs")
        buffer.seek(0)

        st.download_button(
            label="Download unmatched rows",
            data=buffer,
            file_name="unmatched_skus.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="so_download_unmatched",
        )

    so_ready = (
        so_selected_contact is not None
        and bool(so_matched_rows)
    )

    if not so_ready:
        reasons = []
        if so_selected_contact is None:
            reasons.append("no company selected")
        if not so_parsed_rows:
            reasons.append("file not uploaded or could not be parsed")
        elif not so_sku_cache:
            reasons.append("item lookup not completed")
        elif not so_matched_rows:
            reasons.append("no rows with a valid SKU found")
        st.caption(f"Cannot submit — {'; '.join(reasons)}.")
    elif so_matched_rows:
        st.caption(
            f"{len(so_matched_rows)} row(s) will be submitted"
            + (f" · {len(so_unmatched_rows)} skipped" if so_unmatched_rows else "")
            + "."
        )

    if st.button(
        "Create Sales Order in Zoho",
        disabled=not so_ready,
        use_container_width=True,
        type="primary",
        key="so_submit_btn",
    ):
        line_items = [
            {
                "item_id":           so_sku_cache[r["sku"]]["item_id"],
                "quantity":          r["quantity"],
                "rate":              so_sku_cache[r["sku"]]["rate"],
                "unit":              so_sku_cache[r["sku"]]["unit"],
                "cf_invoice_number": r["iono"],
                "cf_colour":         r["color"],
            }
            for r in so_matched_rows
        ]

        with st.spinner("Creating sales order…"):
            try:
                result = api.create_sales_order(
                    customer_id      = so_selected_contact["contact_id"],
                    line_items       = line_items,
                    order_date       = str(order_date),
                    reference_number = order_ref or None,
                )

                so        = result.get("salesorder", {})
                so_number = so.get("salesorder_number", "—")

                st.markdown(f"""
                <div class="success-box">
                    <h3>✅ Sales order created</h3>
                    <p>
                        Order <strong>{so_number}</strong> for
                        <strong>{so_selected_contact["contact_name"]}</strong>
                        is now live in Zoho Inventory.
                    </p>
                    <p style="margin-top:6px; font-size:0.8rem; color:#888;">
                        {len(line_items)} line item(s) submitted
                        {f'· {len(so_unmatched_rows)} skipped (unmatched SKUs)' if so_unmatched_rows else ''}
                        · {order_date}
                    </p>
                </div>
                """, unsafe_allow_html=True)

                with st.expander("View full Zoho response"):
                    st.json(result)

            except ZohoAuthError as e:
                st.error(f"Authentication failed: {e}")
            except ZohoAPIError as e:
                st.error(f"Zoho API error: {e}")
            except Exception as e:
                st.error(f"Unexpected error: {e}")

# ══════════════════════════════════════════════════════════════════════════════
# TAB 2 — Bill Generation
# ══════════════════════════════════════════════════════════════════════════════
with tab_bill:
    st.markdown('<p class="step-label">Step 1 — Vendor / Company</p>', unsafe_allow_html=True)

    if "bill_contact_matches" not in st.session_state:
        st.session_state.bill_contact_matches = []
    if "bill_selected_contact" not in st.session_state:
        st.session_state.bill_selected_contact = None

    col_b_input, col_b_btn = st.columns([4, 1])
    with col_b_input:
        bill_vendor_query = st.text_input(
            "Vendor / Company name",
            placeholder="Type vendor/company name then click Search…",
            help="Matches against company names in Zoho.",
            label_visibility="collapsed",
            key="bill_vendor_query",
        )
    with col_b_btn:
        bill_search_clicked = st.button("Search", use_container_width=True, key="bill_search_btn")

    if bill_search_clicked:
        if not bill_vendor_query or len(bill_vendor_query) < 2:
            st.warning("Enter at least 2 characters before searching.")
        else:
            with st.spinner("Searching vendors/companies…"):
                try:
                    st.session_state.bill_contact_matches = api.search_contacts(bill_vendor_query)
                    st.session_state.bill_selected_contact = None
                except ZohoAuthError as e:
                    st.error(f"Authentication error: {e}")
                    st.stop()
                except ZohoAPIError as e:
                    st.error(f"Vendor search error: {e}")
                    st.session_state.bill_contact_matches = []

    if st.session_state.bill_contact_matches:
        options = {c["contact_name"]: c for c in st.session_state.bill_contact_matches}
        chosen  = st.selectbox("Select Vendor/Company", list(options.keys()), key="bill_company_select")
        st.session_state.bill_selected_contact = options[chosen]
        st.markdown(
            f'<span class="chip-blue">✓ {st.session_state.bill_selected_contact["contact_name"]}</span>',
            unsafe_allow_html=True,
        )
    elif bill_search_clicked and bill_vendor_query:
        st.warning(
            "No companies found. Search is case-sensitive — "
            "check the exact spelling as it appears in Zoho."
        )

    bill_selected_contact = st.session_state.bill_selected_contact

    st.markdown("---")

    st.markdown('<p class="step-label">Step 2 — Upload invoice PDF(s)</p>', unsafe_allow_html=True)

    uploaded_bill_files = st.file_uploader(
        "Upload invoice PDF(s) — one or more",
        type=["pdf"],
        accept_multiple_files=True,
        help="Each PDF is one supplier tax invoice. Invoice No, Date, Item Code (K1), Ticket (K2), Shade (K3) and Qty are read from it.",
        key="bill_file_uploader",
    )

    bill_groups: dict[str, list[dict]] | None = None
    bill_warnings: list[str]                  = []
    bill_sku_cache: dict                      = {}

    # Stable id for the current set of uploaded files (used for session_state cache keys)
    bill_file_id = "_".join(
        sorted(str(getattr(f, "file_id", getattr(f, "name", "bill_file"))) for f in uploaded_bill_files)
    ) if uploaded_bill_files else "bill_file"

    if uploaded_bill_files:
        try:
            bill_groups, bill_warnings = parse_bill_pdfs(uploaded_bill_files)
        except PDFParseError as e:
            st.error(f"Could not parse file: {e}")
            bill_groups = None

        if bill_groups is not None:
            for w in bill_warnings:
                st.markdown(f'<span class="chip-amber">⚠ {w}</span>', unsafe_allow_html=True)

            total_items = sum(len(items) for items in bill_groups.values())
            st.markdown(
                f'<span class="chip-green">'
                f'Found {len(bill_groups)} invoice number(s) with {total_items} total line item(s)'
                f'</span>',
                unsafe_allow_html=True,
            )

            # Flatten items for tabular preview
            all_bill_rows = []
            for inv_num, items in bill_groups.items():
                for item in items:
                    all_bill_rows.append(item)

            preview_df = pd.DataFrame(all_bill_rows)[
                ["invoice_number", "invoice_type", "invoice_date", "k1_code", "k2_code", "k3_code", "customer_name", "quantity", "sku", "sku_alt"]
            ].copy()
            preview_df.columns = ["Invoice No", "Type", "Date", "K1 Code", "K2 Code", "K3 Code", "Customer", "Qty", "SKU (No Hyphen)", "SKU (With Hyphen)"]
            preview_df["Qty"] = preview_df["Qty"].astype(int)
            st.dataframe(preview_df, use_container_width=True, hide_index=True)

            # Bulk SKU lookup testing candidates (with and without hyphen)
            sku_tuples = list(dict.fromkeys((r["sku"], r["sku_alt"]) for r in all_bill_rows))
            cache_state_key = f"bill_sku_cache_store_{bill_file_id}"

            if cache_state_key not in st.session_state:
                st.markdown(
                    f'<span class="chip-blue">'
                    f'Looking up {len(sku_tuples)} item SKU(s) in Zoho Inventory (checking with & without "-")'
                    f'</span>',
                    unsafe_allow_html=True,
                )
                with st.spinner(f"Looking up {len(sku_tuples)} item SKU(s) in Zoho Inventory…"):
                    try:
                        st.session_state[cache_state_key] = api.get_items_bulk(sku_tuples)
                    except ZohoAuthError as e:
                        st.error(f"Auth error during item lookup: {e}")
                        bill_groups = None
                        st.session_state[cache_state_key] = {}
                    except ZohoAPIError as e:
                        st.error(f"Items API error: {e}")
                        bill_groups = None
                        st.session_state[cache_state_key] = {}

            bill_sku_cache = st.session_state.get(cache_state_key, {})

            if bill_sku_cache:
                for sku_key, item in bill_sku_cache.items():
                    if item:
                        matched_val = item.get("matched_sku", sku_key)
                        st.markdown(
                            f'<span class="chip-blue">'
                            f'✓ {sku_key} → matched as "{matched_val}" (rate: {item["rate"]}, unit: {item["unit"]})'
                            f'</span>',
                            unsafe_allow_html=True,
                        )
                    else:
                        st.markdown(
                            f'<span class="chip-amber">✗ Not found in Zoho (tested with & without "-"): {sku_key}</span>',
                            unsafe_allow_html=True,
                        )


    st.markdown("---")

    st.markdown('<p class="step-label">Step 3 — Bill Validation & Generation</p>', unsafe_allow_html=True)

    # ── Strict Line Item Validation per Invoice ─────────────────────────────────
    # If a line item does NOT exist, do NOT send out the POST request to bill API for that invoice!
    valid_bill_groups: dict[str, dict] = {}
    blocked_bill_groups: dict[str, dict] = {}
    unmatched_records: list[dict] = []

    if bill_groups and bill_sku_cache:
        for inv_num, items in bill_groups.items():
            missing_items = [it for it in items if not bill_sku_cache.get(it["sku"])]
            matched_items = [it for it in items if bill_sku_cache.get(it["sku"])]

            if missing_items:
                # Invoice contains at least 1 missing line item — BLOCK post request for this entire invoice
                blocked_bill_groups[inv_num] = {
                    "invoice_date": items[0]["invoice_date"],
                    "customer_name": items[0]["customer_name"],
                    "total_items": len(items),
                    "missing_count": len(missing_items),
                    "items": items,
                }
                for mi in missing_items:
                    rec = dict(mi)
                    rec["status"] = "SKU not found in Zoho Inventory (tested with & without '-'). Bill API POST request blocked for this invoice."
                    unmatched_records.append(rec)
            else:
                # ALL line items exist in Zoho — Invoice is READY to create!
                valid_bill_groups[inv_num] = {
                    "invoice_date": items[0]["invoice_date"],
                    "customer_name": items[0]["customer_name"],
                    "items": matched_items,
                    "total_items": len(items),
                }

    # ── Display Unmatched Records in Tabular Format ─────────────────────────────
    if unmatched_records:
        st.markdown("""
        <div class="error-box">
            <h4>⚠️ Unmatched Records & Blocked Invoices</h4>
            <p>
                The line items listed below do not exist in Zoho Inventory (checked with & without hyphens).
                <strong>Per policy, POST requests to the Zoho Bill API are blocked for invoices with unrecognised line items.</strong>
            </p>
        </div>
        """, unsafe_allow_html=True)

        unmatched_table_df = pd.DataFrame(unmatched_records)[
            ["invoice_number", "invoice_type", "invoice_date", "k1_code", "k2_code", "k3_code", "customer_name", "quantity", "sku", "sku_alt", "status"]
        ].copy()
        unmatched_table_df.columns = [
            "Invoice No", "Type", "Date", "K1 Code", "K2 Code", "K3 Code",
            "Customer", "Qty", "SKU (No Hyphen)", "SKU (With Hyphen)", "Reason / Status"
        ]
        unmatched_table_df["Qty"] = unmatched_table_df["Qty"].astype(int)

        st.dataframe(unmatched_table_df, use_container_width=True, hide_index=True)

        b_buffer = io.BytesIO()
        with pd.ExcelWriter(b_buffer, engine="openpyxl") as writer:
            unmatched_table_df.to_excel(writer, index=False, sheet_name="Unmatched Line Items")
        b_buffer.seek(0)

        st.download_button(
            label="Download unmatched records Excel sheet",
            data=b_buffer,
            file_name="unmatched_bill_line_items.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            key="bill_download_unmatched_table",
        )

        st.markdown("---")
        st.markdown("### Master Missing SKUs in Zoho Inventory")
        st.markdown(
            "Review, edit, add, or remove item details below for missing SKUs (`K1_CODE-K3_CODE`), "
            "then click **Master Missing SKU(s) in Zoho Inventory** to process all rows in batch."
        )

        # Fetch configured units from Zoho Inventory (cached in session_state to prevent network calls on cell edits)
        if "zoho_units_cache" not in st.session_state:
            fetched_units = api.get_units()
            default_units = ["Pcs", "Mtrs", "Kgs", "Box", "Nos"]
            st.session_state.zoho_units_cache = list(dict.fromkeys(fetched_units + default_units))

        zoho_units = st.session_state.zoho_units_cache

        # Build initial auto-populated data for distinct missing SKUs using hyphenated format
        missing_sku_rows = []
        seen_missing_skus = set()
        for rec in unmatched_records:
            k1 = rec.get("k1_code", "")
            k3 = rec.get("k3_code", "")
            hyphenated_sku = f"{k1}-{k3}" if k3 else k1
            if hyphenated_sku and hyphenated_sku not in seen_missing_skus:
                seen_missing_skus.add(hyphenated_sku)
                missing_sku_rows.append({
                    "SKU": hyphenated_sku,
                    "Item Name": hyphenated_sku,
                    "Unit": zoho_units[0] if zoho_units else "Pcs",
                    "HSN Code": rec.get("hsn") or "55081000",
                    "Sales Rate": 0.0,
                    "Purchase Rate": float(rec.get("pdf_rate") or 0.0),
                })

        # Keep initial table in session state so user additions/deletions/edits persist smoothly
        file_id = bill_file_id
        session_key = f"master_df_{file_id}"
        editor_key = f"bill_master_skus_editor_{file_id}"

        if session_key not in st.session_state:
            st.session_state[session_key] = pd.DataFrame(missing_sku_rows)

        edited_skus_df = st.data_editor(
            st.session_state[session_key],
            use_container_width=True,
            hide_index=True,
            num_rows="dynamic",
            key=editor_key,
            column_config={
                "SKU": st.column_config.TextColumn("SKU (K1-K3)", required=True),
                "Item Name": st.column_config.TextColumn("Item Name", required=True),
                "Unit": st.column_config.SelectboxColumn("Unit", options=zoho_units, required=True),
                "HSN Code": st.column_config.TextColumn("HSN/SAC Code (8 digits)", default="55081000", required=True),
                "Sales Rate": st.column_config.NumberColumn("Sales Rate", min_value=0.0, step=0.01, format="%.2f"),
                "Purchase Rate": st.column_config.NumberColumn("Purchase Rate", min_value=0.0, step=0.01, format="%.2f"),
            }
        )

        if st.button("Master Missing SKU(s) in Zoho Inventory", type="primary", use_container_width=True, key="bill_master_skus_btn"):
            def _clean_float(val, default=0.0) -> float:
                if val is None or pd.isna(val):
                    return default
                try:
                    f = float(val)
                    return default if math.isnan(f) or math.isinf(f) else f
                except (ValueError, TypeError):
                    return default

            items_to_create = []
            for _, row in edited_skus_df.iterrows():
                sku_val  = str(row.get("SKU", "")).strip()
                if not sku_val or sku_val.lower() == "nan":
                    continue
                name_val = str(row.get("Item Name", "")).strip()
                if not name_val or name_val.lower() == "nan":
                    name_val = sku_val
                unit_val = str(row.get("Unit", "Pcs")).strip()
                if not unit_val or unit_val.lower() == "nan":
                    unit_val = "Pcs"
                hsn_val  = str(row.get("HSN Code", "55081000")).strip()
                if not hsn_val or hsn_val.lower() == "nan":
                    hsn_val = "55081000"

                rate_val   = _clean_float(row.get("Sales Rate"), 0.0)
                p_rate_val = _clean_float(row.get("Purchase Rate"), 0.0)

                items_to_create.append({
                    "sku": sku_val,
                    "name": name_val,
                    "unit": unit_val,
                    "hsn_or_sac": hsn_val,
                    "rate": rate_val,
                    "purchase_rate": p_rate_val,
                })

            if not items_to_create:
                st.warning("No valid SKUs to create.")
            else:
                with st.spinner(f"Creating {len(items_to_create)} item master(s) in Zoho Inventory…"):
                    created, failed = api.create_items_bulk(items_to_create)

                if created:
                    for c in created:
                        st.markdown(
                            f'<span class="chip-green">✓ Created Item Master in Zoho: {c["sku"]} ("{c["name"]}")</span>',
                            unsafe_allow_html=True,
                        )
                if failed:
                    for f in failed:
                        st.markdown(
                            f'<span class="chip-red">✗ Failed to create {f["sku"]}: {f["error"]}</span>',
                            unsafe_allow_html=True,
                        )

                if created:
                    api.clear_sku_cache()
                    st.session_state.pop(cache_state_key, None)
                    st.session_state.pop(session_key, None)
                    st.session_state.pop(editor_key, None)
                    st.success("Item creation completed! Refreshing item status…")
                    st.rerun()



    # ── Readiness Summary ───────────────────────────────────────────────────────
    bill_ready = (
        bill_selected_contact is not None
        and bool(valid_bill_groups)
    )

    if not bill_ready:
        reasons = []
        if bill_selected_contact is None:
            reasons.append("no vendor/company selected")
        if not bill_groups:
            reasons.append("file not uploaded or could not be parsed")
        elif not bill_sku_cache:
            reasons.append("item lookup not completed")
        elif not valid_bill_groups:
            reasons.append("no invoice numbers have 100% matched line items")
        st.caption(f"Cannot generate draft bills — {'; '.join(reasons)}.")
    elif valid_bill_groups:
        st.markdown(
            f'<span class="chip-green">'
            f'✓ {len(valid_bill_groups)} invoice(s) ready to create as DRAFT: {", ".join(valid_bill_groups.keys())}'
            f'</span>',
            unsafe_allow_html=True,
        )
        if blocked_bill_groups:
            st.markdown(
                f'<span class="chip-red">'
                f'⛔ {len(blocked_bill_groups)} invoice(s) BLOCKED due to missing line items: {", ".join(blocked_bill_groups.keys())}'
                f'</span>',
                unsafe_allow_html=True,
            )

    if st.button(
        "Create Draft Bills in Zoho",
        disabled=not bill_ready,
        use_container_width=True,
        type="primary",
        key="bill_submit_btn",
    ):

        results = []
        errors = []

        with st.spinner(f"Generating {len(valid_bill_groups)} draft bill(s) in Zoho…"):
            for inv_num, g in valid_bill_groups.items():
                line_items = [
                    {
                        "item_id":  bill_sku_cache[it["sku"]]["item_id"],
                        "quantity": it["quantity"],
                        "rate":     bill_sku_cache[it["sku"]]["rate"],
                        "unit":     bill_sku_cache[it["sku"]]["unit"],
                        "tax_id":   bill_sku_cache[it["sku"]].get("tax_id", ""),
                    }
                    for it in g["items"]
                ]

                try:
                    res = api.create_bill(
                        vendor_id   = bill_selected_contact["contact_id"],
                        bill_number = inv_num,
                        bill_date   = g["invoice_date"] or str(date.today()),
                        line_items  = line_items,
                    )
                    b_data   = res.get("bill", {})
                    b_num    = b_data.get("bill_number", inv_num)
                    b_status = b_data.get("status", "draft")
                    results.append({
                        "invoice_number": inv_num,
                        "bill_number":    b_num,
                        "status":         b_status,
                        "items_count":    len(line_items),
                        "response":       res,
                    })
                except (ZohoAuthError, ZohoAPIError, Exception) as e:
                    errors.append({
                        "invoice_number": inv_num,
                        "error":          str(e),
                    })

        if results:
            st.markdown(f"""
            <div class="success-box">
                <h3>✅ {len(results)} Draft Bill(s) Created Successfully</h3>
                <p>
                    Draft bills created for vendor/company <strong>{bill_selected_contact["contact_name"]}</strong>.
                    Bills are saved in <strong>DRAFT</strong> status in Zoho Inventory and have not been submitted/approved.
                </p>
            </div>
            """, unsafe_allow_html=True)

            for r in results:
                st.markdown(
                    f'<span class="chip-green">✓ Invoice #{r["invoice_number"]} → Draft Bill #{r["bill_number"]} (Status: {r["status"].upper()}, {r["items_count"]} items)</span>',
                    unsafe_allow_html=True,
                )

            with st.expander("View full Zoho response(s)"):
                st.json([r["response"] for r in results])

        if errors:
            for err in errors:
                st.error(f"Failed to create Bill for Invoice #{err['invoice_number']}: {err['error']}")
