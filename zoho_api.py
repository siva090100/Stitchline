"""
zoho_api.py
Handles all Zoho API interactions:
  - OAuth2 access token refresh
  - Contacts search (Books v3)
  - Items lookup by SKU (Inventory v1)
  - Sales Order creation (Inventory v1)
"""

import math
import threading
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from typing import Optional

import requests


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
        self._token_expires_at: float     = 0.0
        self._auth_lock                   = threading.Lock()
        self._sku_lookup_cache: dict      = {}

    # ── Auth ──────────────────────────────────────────────────────────────────

    def _get_access_token(self) -> str:
        with self._auth_lock:
            # Return cached token if still valid (cached for 50 minutes)
            if self._access_token and time.time() < self._token_expires_at:
                return self._access_token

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

            self._access_token = data["access_token"]
            expires_in = data.get("expires_in", 3600)
            self._token_expires_at = time.time() + max(300, expires_in - 300)
            return self._access_token

    def _headers(self) -> dict:
        token = self._get_access_token()
        return {
            "Authorization": f"Zoho-oauthtoken {token}",
            "Content-Type":  "application/json",
        }

    def _params(self, extra: dict = None) -> dict:
        p = {"organization_id": self.org_id}
        if extra:
            p.update(extra)
        return p

    def _raise_for_status(self, resp: requests.Response):
        if resp.status_code == 401:
            with self._auth_lock:
                self._access_token = None
                self._token_expires_at = 0.0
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
            f"{self.INVENTORY_BASE}/contacts",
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
            or name.lower() in c.get("contact_name", "").lower()
        ]

    # ── Items ─────────────────────────────────────────────────────────────────

    def _sku_candidates(self, sku: str, alt_sku: Optional[str] = None) -> list[str]:
        """
        Return clean candidate SKUs (both bare and hyphenated).
        E.g., 'Q8568T86089' -> ['Q8568T86089', 'Q8568-T86089']
              'Q8568-T86089' -> ['Q8568-T86089', 'Q8568T86089']
        """
        candidates = []
        if sku:
            candidates.append(sku)
        if alt_sku and alt_sku not in candidates:
            candidates.append(alt_sku)

        if sku and "-" not in sku and len(sku) >= 9:
            hyphenated = f"{sku[:5]}-{sku[5:]}"
            if hyphenated not in candidates:
                candidates.append(hyphenated)
        elif sku and "-" in sku:
            unhyphenated = sku.replace("-", "")
            if unhyphenated not in candidates:
                candidates.append(unhyphenated)

        return candidates

    def _sku_request(self, sku: str) -> Optional[dict]:
        resp = requests.get(
            f"{self.INVENTORY_BASE}/items",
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
            "tax_id":  item.get("tax_id") or item.get("purchase_tax_id", ""),
        }

    def get_item_by_sku(self, sku: str, alt_sku: Optional[str] = None) -> Optional[dict]:
        """
        SKU lookup with instance caching. Tries bare SKU and hyphenated variants.
        Returns {item_id, rate, unit, matched_sku} or None if not found.
        """
        cache_key = f"{sku}::{alt_sku or ''}"
        if cache_key in self._sku_lookup_cache:
            return self._sku_lookup_cache[cache_key]

        for candidate in self._sku_candidates(sku, alt_sku):
            result = self._sku_request(candidate)
            if result:
                result["matched_sku"] = candidate
                self._sku_lookup_cache[cache_key] = result
                return result

        self._sku_lookup_cache[cache_key] = None
        return None

    def clear_sku_cache(self):
        """Clear local in-memory lookup cache to force fresh API re-evaluations."""
        self._sku_lookup_cache.clear()

    def get_items_bulk(self, sku_list: list) -> dict[str, Optional[dict]]:
        """
        Parallel rate-limited lookup for a list of SKUs or (sku, alt_sku) tuples.
        Uses max_workers=5 to remain safely under Zoho's 100 API calls/min limit.
        Returns {sku: {item_id, rate, unit, matched_sku} | None}.
        """
        unique_entries = []
        seen = set()
        for entry in sku_list:
            sku = entry[0] if isinstance(entry, tuple) else entry
            if sku not in seen:
                seen.add(sku)
                unique_entries.append(entry)

        def _worker(entry):
            if isinstance(entry, tuple):
                sku, alt_sku = entry
            else:
                sku, alt_sku = entry, None
            return sku, self.get_item_by_sku(sku, alt_sku)

        result = {}
        with ThreadPoolExecutor(max_workers=5) as executor:
            future_map = {executor.submit(_worker, entry): entry for entry in unique_entries}
            for future in as_completed(future_map):
                sku, item_res = future.result()
                result[sku] = item_res
        return result



    # ── Sales Order ───────────────────────────────────────────────────────────

    # Line item custom field IDs confirmed from Zoho API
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
        Create a sales order in Zoho Inventory.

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
            f"{self.INVENTORY_BASE}/salesorders",
            headers=self._headers(),
            params=self._params(),
            json=payload,
            timeout=30,
        )
        self._raise_for_status(resp)
        return resp.json()

    # ── Bill Creation ─────────────────────────────────────────────────────────

    def create_bill(
        self,
        vendor_id:        str,
        bill_number:      str,
        bill_date:        str,
        line_items:       list[dict],
        reference_number: Optional[str] = None,
        due_date:         Optional[str] = None,
        *args,
        **kwargs,
    ) -> dict:
        """
        Create a Bill in Zoho Inventory as a DRAFT.

        Each line_item dict must contain:
            item_id, quantity, rate, unit
        """
        status = kwargs.get("status", "draft")
        from datetime import date as dt_date
        current_day = str(dt_date.today())
        effective_date = str(bill_date).strip() if bill_date and str(bill_date).strip() not in ("", "None", "nan") else current_day
        effective_due_date = due_date or effective_date

        zoho_line_items = []
        for item in line_items:
            li = {
                "item_id":  item["item_id"],
                "quantity": item["quantity"],
                "rate":     item["rate"],
                "unit":     item.get("unit", ""),
            }
            # Use tax_id from item if present, or kwargs, or default GST 5% to prevent Zoho 400 error
            item_tax = item.get("tax_id") or kwargs.get("tax_id") or "153309000025036177"
            if item_tax:
                li["tax_id"] = item_tax
            zoho_line_items.append(li)

        payload: dict = {
            "vendor_id":      vendor_id,
            "bill_number":    bill_number,
            "date":           effective_date,
            "txn_value_date": current_day,
            "due_date":       effective_due_date,
            "status":         status,
            "line_items":     zoho_line_items,
        }
        if reference_number:
            payload["reference_number"] = reference_number

        resp = requests.post(
            f"{self.INVENTORY_BASE}/bills",
            headers=self._headers(),
            params=self._params(),
            json=payload,
            timeout=30,
        )
        self._raise_for_status(resp)
        return resp.json()

    # ── Settings / Units ──────────────────────────────────────────────────────

    def get_units(self) -> list[str]:
        """
        Fetch configured units from Zoho Inventory via GET /inventory/v1/settings/units.
        Returns a list of unit names (e.g. ['Pcs', 'Mtrs', 'Kgs', 'Box', 'Nos']).
        """
        try:
            resp = requests.get(
                f"{self.INVENTORY_BASE}/settings/units",
                headers=self._headers(),
                params=self._params(),
                timeout=15,
            )
            self._raise_for_status(resp)
            units = resp.json().get("units", [])
            unit_names = [u.get("unit", "").strip() for u in units if u.get("unit")]
            return unit_names or ["Pcs", "Mtrs", "Kgs", "Box", "Nos"]
        except Exception:
            return ["Pcs", "Mtrs", "Kgs", "Box", "Nos"]

    # ── Item Creation ──────────────────────────────────────────────────────────

    def create_item(
        self,
        sku: str,
        name: Optional[str] = None,
        unit: str = "Pcs",
        rate: float = 0.0,
        purchase_rate: float = 0.0,
        item_type: str = "inventory",
        description: Optional[str] = None,
        hsn_or_sac: Optional[str] = "55081000",
    ) -> dict:
        """
        Create a new Item master in Zoho Inventory via POST /inventory/v1/items
        """
        payload: dict = {
            "name":          name or sku,
            "sku":           sku,
            "unit":          unit or "Pcs",
            "rate":          rate,
            "purchase_rate": purchase_rate,
            "item_type":     item_type,
            "product_type":  "goods",
        }
        if hsn_or_sac and str(hsn_or_sac).strip():
            payload["hsn_or_sac"] = str(hsn_or_sac).strip()
        if description:
            payload["description"] = description
            payload["purchase_description"] = description

        resp = requests.post(
            f"{self.INVENTORY_BASE}/items",
            headers=self._headers(),
            params=self._params(),
            json=payload,
            timeout=30,
        )
        self._raise_for_status(resp)
        return resp.json()

    def create_items_bulk(self, items_list: list[dict]) -> tuple[list[dict], list[dict]]:
        """
        Create multiple items in Zoho Inventory sequentially.
        Returns (created_items, failed_items).
        """
        created = []
        failed = []
        for item_def in items_list:
            sku = str(item_def.get("sku", "")).strip()
            if not sku:
                continue
            name = str(item_def.get("name", "")).strip() or sku
            unit = str(item_def.get("unit", "Pcs")).strip() or "Pcs"
            hsn  = str(item_def.get("hsn_or_sac", "55081000")).strip() or "55081000"
            try:
                rate = float(item_def.get("rate", 0.0))
                if math.isnan(rate) or math.isinf(rate):
                    rate = 0.0
            except (ValueError, TypeError):
                rate = 0.0
            try:
                p_rate = float(item_def.get("purchase_rate", 0.0))
                if math.isnan(p_rate) or math.isinf(p_rate):
                    p_rate = 0.0
            except (ValueError, TypeError):
                p_rate = 0.0

            try:
                res = self.create_item(
                    sku=sku,
                    name=name,
                    unit=unit,
                    rate=rate,
                    purchase_rate=p_rate,
                    hsn_or_sac=hsn,
                )
                created.append({"sku": sku, "name": name, "response": res})
            except Exception as e:
                failed.append({"sku": sku, "name": name, "error": str(e)})

        return created, failed



