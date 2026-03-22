"""
app.py — Order Upload Portal
Streamlit frontend for uploading Excel order sheets
and creating Sales Orders in Zoho Inventory.
"""

import os
from datetime import date

import pandas as pd
import streamlit as st

from excel_parser import ExcelParseError, parse_order_excel
from zoho_api import ZohoAPI, ZohoAPIError, ZohoAuthError

# ── Page config ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="Stitchline International — Order Upload Portal",
    page_icon="🧵",
    layout="centered",
)

st.markdown("""
<style>
    .stApp { background-color: #f8f7f4; }
    .main .block-container { max-width: 720px; padding-top: 1.75rem; }

    .portal-header {
        background: #1a1a2e; color: white;
        padding: 1.2rem 1.5rem; border-radius: 12px;
        margin-bottom: 1.75rem;
    }
    .portal-header h1 { font-size: 1.15rem; margin: 0 0 2px; font-weight: 600; }
    .portal-header p  { font-size: 0.78rem; margin: 0; opacity: 0.55; }

    .step-label {
        font-size: 0.72rem; font-weight: 700;
        letter-spacing: 0.07em; text-transform: uppercase;
        color: #999; margin-bottom: 0.2rem;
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
    .success-box {
        background: #eaf3de; border: 1px solid #c0dd97;
        border-radius: 10px; padding: 1.2rem 1.5rem; text-align: center;
    }
    .success-box h3 { color: #3b6d11; margin: 0 0 6px; }
    .success-box p  { color: #444; margin: 0; font-size: 0.9rem; }
</style>
""", unsafe_allow_html=True)

# ── Header ────────────────────────────────────────────────────────────────────
st.markdown("""
<div class="portal-header">
    <h1>Stitchline International 🧵 Order Upload Portal</h1>
    <p>Sales order creation · Zoho Inventory</p>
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

if "zoho" not in st.session_state:
    st.session_state.zoho = ZohoAPI(
        client_id     = creds["ZOHO_CLIENT_ID"],
        client_secret = creds["ZOHO_CLIENT_SECRET"],
        refresh_token = creds["ZOHO_REFRESH_TOKEN"],
        org_id        = creds["ZOHO_ORG_ID"],
    )

api: ZohoAPI = st.session_state.zoho


# ── Step 1 — Company search ───────────────────────────────────────────────────
st.markdown('<p class="step-label">Step 1 — Company</p>', unsafe_allow_html=True)

# Persist search results across reruns so selecting from the dropdown
# doesn't trigger another API call.
if "contact_matches" not in st.session_state:
    st.session_state.contact_matches = []
if "selected_contact" not in st.session_state:
    st.session_state.selected_contact = None

col_input, col_btn = st.columns([4, 1])
with col_input:
    customer_query = st.text_input(
        "Company name",
        placeholder="Type a company name then click Search…",
        help="Search is case-sensitive and matches against company names in Zoho.",
        label_visibility="collapsed",
    )
with col_btn:
    search_clicked = st.button("Search", use_container_width=True)

if search_clicked:
    if not customer_query or len(customer_query) < 2:
        st.warning("Enter at least 2 characters before searching.")
    else:
        with st.spinner("Searching companies…"):
            try:
                st.session_state.contact_matches = api.search_contacts(customer_query)
                st.session_state.selected_contact = None  # reset prior selection
            except ZohoAuthError as e:
                st.error(f"Authentication error: {e}")
                st.stop()
            except ZohoAPIError as e:
                st.error(f"Company search error: {e}")
                st.session_state.contact_matches = []

if st.session_state.contact_matches:
    options = {c["contact_name"]: c for c in st.session_state.contact_matches}
    chosen  = st.selectbox("Select company", list(options.keys()))
    st.session_state.selected_contact = options[chosen]
    st.markdown(
        f'<span class="chip-blue">✓ {st.session_state.selected_contact["contact_name"]}</span>',
        unsafe_allow_html=True,
    )
elif search_clicked and customer_query:
    st.warning(
        "No companies found. Search is case-sensitive — "
        "check the exact spelling as it appears in Zoho."
    )

selected_contact = st.session_state.selected_contact

st.markdown("---")

# ── Step 2 — Order details ────────────────────────────────────────────────────
st.markdown('<p class="step-label">Step 2 — Order details</p>', unsafe_allow_html=True)

col1, col2 = st.columns(2)
with col1:
    order_ref  = st.text_input("Reference number (optional)", placeholder="e.g. PO-2026-0043")
with col2:
    order_date = st.date_input("Order date", value=date.today())

st.markdown("---")

# ── Step 3 — Upload & parse ───────────────────────────────────────────────────
st.markdown('<p class="step-label">Step 3 — Upload order sheet</p>', unsafe_allow_html=True)

uploaded_file = st.file_uploader(
    "Upload Excel file (.xlsx or .xls)",
    type=["xlsx", "xls"],
    help="Required columns: IONO, Acc Name, Shadeno*, Color, PO Qty*  "
         "The header row is detected automatically.",
)

parsed_rows: list[dict] | None = None
sku_cache:   dict              = {}

if uploaded_file:
    # ── Parse Excel ───────────────────────────────────────────────────────────
    try:
        parsed_rows, parse_warnings = parse_order_excel(uploaded_file)
    except ExcelParseError as e:
        st.error(f"Could not parse file: {e}")
        parsed_rows = None

    if parsed_rows is not None:
        for w in parse_warnings:
            st.markdown(f'<span class="chip-amber">⚠ {w}</span>', unsafe_allow_html=True)

        # ── Preview ───────────────────────────────────────────────────────────
        st.markdown(f"**{len(parsed_rows)} valid rows parsed**")
        preview = pd.DataFrame(parsed_rows)[
            ["iono", "style_no", "acc_name", "shade_no", "color", "quantity", "sku"]
        ].copy()
        preview.columns = ["IONO", "Style No", "Acc Name", "Shade No", "Color", "Qty", "SKU"]
        preview["Qty"] = preview["Qty"].astype(int)
        st.dataframe(preview, use_container_width=True, hide_index=True)

        # ── Item lookup — deduplicated ─────────────────────────────────────────
        unique_skus = list(dict.fromkeys(r["sku"] for r in parsed_rows))
        st.markdown(
            f'<span class="chip-blue">'
            f'{len(unique_skus)} unique SKU(s) to look up across {len(parsed_rows)} rows'
            f'</span>',
            unsafe_allow_html=True,
        )

        with st.spinner(f"Looking up {len(unique_skus)} SKU(s) in Zoho Inventory…"):
            try:
                sku_cache = api.get_items_bulk(unique_skus)
            except ZohoAuthError as e:
                st.error(f"Auth error during item lookup: {e}")
                parsed_rows = None
                sku_cache   = {}
            except ZohoAPIError as e:
                st.error(f"Items API error: {e}")
                parsed_rows = None
                sku_cache   = {}

        if sku_cache:
            for sku, item in sku_cache.items():
                if item:
                    st.markdown(
                        f'<span class="chip-blue">'
                        f'✓ {sku} → rate: {item["rate"]}, unit: {item["unit"]}'
                        f'</span>',
                        unsafe_allow_html=True,
                    )
                else:
                    st.markdown(
                        f'<span class="chip-amber">✗ Not found in Zoho: {sku}</span>',
                        unsafe_allow_html=True,
                    )

st.markdown("---")

# ── Step 4 — Submit ───────────────────────────────────────────────────────────
st.markdown('<p class="step-label">Step 4 — Create sales order</p>', unsafe_allow_html=True)

# Split rows into matched (SKU found) and unmatched (SKU not found)
matched_rows   = []
unmatched_rows = []

if parsed_rows and sku_cache:
    for r in parsed_rows:
        if sku_cache.get(r["sku"]):
            matched_rows.append(r)
        else:
            unmatched_rows.append(r)

# ── Unmatched SKU summary + auto download ─────────────────────────────────────
if unmatched_rows:
    st.markdown(
        f'<span class="chip-amber">'
        f'⚠ {len(unmatched_rows)} row(s) skipped — SKU not found in Zoho. '
        f'Downloading unmatched rows…'
        f'</span>',
        unsafe_allow_html=True,
    )

    # Build unmatched Excel in memory
    import io
    unmatched_df = pd.DataFrame(unmatched_rows)[
        ["iono", "style_no", "acc_name", "shade_no", "color", "quantity", "sku"]
    ].copy()
    unmatched_df.columns = ["IONO", "Style No", "Acc Name", "Shade No", "Color", "Qty", "SKU"]
    unmatched_df["Qty"] = unmatched_df["Qty"].astype(int)

    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        unmatched_df.to_excel(writer, index=False, sheet_name="Unmatched SKUs")
    buffer.seek(0)

    st.download_button(
        label="⬇ Download unmatched rows",
        data=buffer,
        file_name="unmatched_skus.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
    )

# ── Readiness check ───────────────────────────────────────────────────────────
ready = (
    selected_contact is not None
    and bool(matched_rows)
)

if not ready:
    reasons = []
    if selected_contact is None:
        reasons.append("no company selected")
    if not parsed_rows:
        reasons.append("file not uploaded or could not be parsed")
    elif not sku_cache:
        reasons.append("item lookup not completed")
    elif not matched_rows:
        reasons.append("no rows with a valid SKU found")
    st.caption(f"Cannot submit — {'; '.join(reasons)}.")
elif matched_rows:
    st.caption(
        f"{len(matched_rows)} row(s) will be submitted"
        + (f" · {len(unmatched_rows)} skipped" if unmatched_rows else "")
        + "."
    )

if st.button(
    "🚀  Create Sales Order in Zoho",
    disabled=not ready,
    use_container_width=True,
    type="primary",
):
    line_items = [
        {
            "item_id":           sku_cache[r["sku"]]["item_id"],
            "quantity":          r["quantity"],
            "rate":              sku_cache[r["sku"]]["rate"],
            "unit":              sku_cache[r["sku"]]["unit"],
            "cf_invoice_number": r["iono"],
            "cf_colour":         r["color"],
        }
        for r in matched_rows
    ]

    with st.spinner("Creating sales order…"):
        try:
            result = api.create_sales_order(
                customer_id      = selected_contact["contact_id"],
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
                    <strong>{selected_contact["contact_name"]}</strong>
                    is now live in Zoho Inventory.
                </p>
                <p style="margin-top:6px; font-size:0.8rem; color:#888;">
                    {len(line_items)} line item(s) submitted
                    {f'· {len(unmatched_rows)} skipped (unmatched SKUs)' if unmatched_rows else ''}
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
