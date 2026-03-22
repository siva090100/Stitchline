# 🧵 Order Upload Portal — Zoho Books Integration

A simple Streamlit app for uploading Excel order sheets and creating
Sales Orders in Zoho Books automatically.

---

## Quick start (local)

```bash
# 1. Clone / copy this folder
cd zoho-order-app

# 2. Create a virtual environment
python -m venv venv
source venv/bin/activate        # Windows: venv\Scripts\activate

# 3. Install dependencies
pip install -r requirements.txt

# 4. Set credentials (optional — can enter in sidebar too)
cp .env.example .env
# Edit .env with your Zoho credentials

# 5. Run
streamlit run app.py
```

The app opens at http://localhost:8501

---

## Getting Zoho credentials

1. Go to https://api-console.zoho.in
2. Create a "Self Client" application
3. Under Scopes add: `ZohoBooks.salesorders.CREATE ZohoBooks.contacts.READ ZohoBooks.contacts.CREATE`
4. Generate a refresh token (one-time step)
5. Your Organization ID is in Zoho Books → Settings → Organization

---

## Excel file format

The app auto-detects column names. These variations all work:

| Field       | Accepted column names                               |
|-------------|-----------------------------------------------------|
| Item name   | item_name, product, article, thread, name, sku      |
| Quantity    | quantity, qty, nos, pcs, units                      |
| Rate        | rate, price, unit price, mrp, selling price         |
| Description | description, desc, remarks, notes *(optional)*      |

---

## Free hosting on Streamlit Community Cloud

1. Push this folder to a **public GitHub repo**
2. Go to https://share.streamlit.io → "New app"
3. Connect your repo and set `app.py` as the entry point
4. Under **Secrets**, add your Zoho credentials:

```toml
ZOHO_CLIENT_ID = "..."
ZOHO_CLIENT_SECRET = "..."
ZOHO_REFRESH_TOKEN = "..."
ZOHO_ORG_ID = "..."
```

That's it — free, no credit card, permanent URL.

---

## Project structure

```
zoho-order-app/
├── app.py            # Streamlit UI
├── zoho_api.py       # Zoho Books API (auth + sales order creation)
├── excel_parser.py   # Excel file parser with flexible column detection
├── requirements.txt
└── .env.example
```
