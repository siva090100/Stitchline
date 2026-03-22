"""
zoho_api.py
Handles all Zoho API interactions:
  - OAuth2 access token refresh
  - Contacts search (Books v3)
  - Items lookup by SKU (Inventory v1)
  - Sales Order creation (Inventory v1)
"""

import requests
from typing import Optional


class ZohoAuthError(Exception):
    pass


class ZohoAPIError(Exception):
    pass


class ZohoAPI:
    TOKEN_URL      = "https://accounts.zoho.in/oauth/v2/token"
    BOOKS_BASE     = "https://www.zohoapis.in/books/v3"
    INVENTORY_BASE = "https://www.zohoapis.in/inventory/v1"

    def __init__(self, client_id: str, client_secret: str,
                 refresh_token: str, org_id: str):
        self.client_id     = client_id
        self.client_secret = client_secret
        self.refresh_token = refresh_token
        self.org_id        = org_id
        self._access_token: Optional[str] = None

    # ── Auth ──────────────────────────────────────────────────────────────────

    def _get_access_token(self) -> str:
        resp = requests.post(self.TOKEN_URL, params={
            "refresh_token": self.refresh_token,
            "client_id":     self.client_id,
            "client_secret": self.client_secret,
            "grant_type":    "refresh_token",
        }, timeout=15)
        if resp.status_code != 200:
            raise ZohoAuthError(
                f"Token request failed ({resp.status_code}): {resp.text}"
            )
        data = resp.json()
        if "access_token" not in data:
            raise ZohoAuthError(f"No access_token in response: {data}")
        return data["access_token"]

    def _headers(self) -> dict:
        if not self._access_token:
            self._access_token = self._get_access_token()
        return {
            "Authorization": f"Zoho-oauthtoken {self._access_token}",
            "Content-Type":  "application/json",
        }

    def _params(self, extra: dict = None) -> dict:
        p = {"organization_id": self.org_id}
        if extra:
            p.update(extra)
        return p

    def _raise_for_status(self, resp: requests.Response):
        if resp.status_code == 401:
            raise ZohoAuthError("Access denied — check your credentials.")
        if resp.status_code >= 400:
            try:
                msg = resp.json().get("message", resp.text)
            except Exception:
                msg = resp.text
            raise ZohoAPIError(f"Zoho API error ({resp.status_code}): {msg}")

    # ── Contacts ──────────────────────────────────────────────────────────────

    def search_contacts(self, name: str) -> list[dict]:
        """
        Case-insensitive search for contacts by company name.
        Returns list of {contact_id, contact_name, company_name}.
        """
        resp = requests.get(
            f"{self.BOOKS_BASE}/contacts",
            headers=self._headers(),
            params=self._params({"search_text": name}),
            timeout=15,
        )
        self._raise_for_status(resp)
        contacts = resp.json().get("contacts", [])
        # Zoho does substring search; filter case-insensitively client-side
        return [
            {
                "contact_id": c["contact_id"],
                "contact_name": c["contact_name"],
                "company_name": c.get("company_name", ""),
            }
            for c in contacts
            if name.lower() in c.get("company_name", "").lower()
        ]

    # ── Items ─────────────────────────────────────────────────────────────────

    def _sku_candidates(self, sku: str) -> list[str]:
        """Return bare SKU and hyphenated variant (prefix-shadeno)."""
        if len(sku) > 5:
            return [sku, f"{sku[:5]}-{sku[5:]}"]
        return [sku]

    def _sku_request(self, sku: str) -> Optional[dict]:
        resp = requests.get(
            f"{self.BOOKS_BASE}/items",
            headers=self._headers(),
            params=self._params({"sku": sku}),
            timeout=15,
        )
        self._raise_for_status(resp)
        items = resp.json().get("items", [])
        if not items:
            return None
        item = items[0]
        return {
            "item_id": item["item_id"],
            "rate":    item.get("rate", 0),
            "unit":    item.get("unit", ""),
        }

    def get_item_by_sku(self, sku: str) -> Optional[dict]:
        """
        Exact SKU lookup. Tries bare SKU then hyphenated fallback.
        Returns {item_id, rate, unit} or None if not found.
        """
        for candidate in self._sku_candidates(sku):
            result = self._sku_request(candidate)
            if result:
                return result
        return None

    def get_items_bulk(self, sku_list: list[str]) -> dict[str, Optional[dict]]:
        """
        Deduplicated lookup for a list of SKUs.
        Returns {sku: {item_id, rate, unit} | None}.
        """
        unique_skus = list(dict.fromkeys(sku_list))
        return {sku: self.get_item_by_sku(sku) for sku in unique_skus}

    # ── Sales Order ───────────────────────────────────────────────────────────

    # Line item custom field IDs confirmed from Zoho Books API
    CF_OC_NO_ID  = "153309000004499517"   # label: OC No,   api_name: cf_invoice_number
    CF_COLOUR_ID = "153309000013112045"   # label: COLOUR,  api_name: cf_colour

    def create_sales_order(
        self,
        customer_id:      str,
        line_items:       list[dict],
        order_date:       str,
        reference_number: Optional[str] = None,
    ) -> dict:
        """
        Create a sales order in Zoho Books.

        Each line_item dict must contain:
            item_id, quantity, rate, unit,
            cf_invoice_number (IONO), cf_colour (Color)
        """
        zoho_line_items = [
            {
                "item_id":  item["item_id"],
                "quantity": item["quantity"],
                "rate":     item["rate"],
                "unit":     item["unit"],
                "item_custom_fields": [
                    {
                        "customfield_id": self.CF_OC_NO_ID,
                        "value":          item["cf_invoice_number"],
                    },
                    {
                        "customfield_id": self.CF_COLOUR_ID,
                        "value":          item["cf_colour"],
                    },
                ],
            }
            for item in line_items
        ]

        payload: dict = {
            "customer_id": customer_id,
            "date":        order_date,
            "line_items":  zoho_line_items,
        }
        if reference_number:
            payload["reference_number"] = reference_number

        resp = requests.post(
            f"{self.BOOKS_BASE}/salesorders",
            headers=self._headers(),
            params=self._params(),
            json=payload,
            timeout=30,
        )
        self._raise_for_status(resp)
        return resp.json()
