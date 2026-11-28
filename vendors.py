"""Known vendors: their proper names, how receipts misprint them, and what they usually cost.

The list lives in vendors.json next to the workbook and grows with every saved receipt.
It helps the reader in two ways:
  * the model gets the names (and usual amounts) as reference before it reads a photo;
  * after the read, the app maps the merchant to the proper name and flags amounts that
    don't fit the vendor's pattern.
A usual amount is only ever a check. It is never used to fill in a total the model couldn't read.
"""
import difflib
import json
import re
from collections import Counter
from datetime import datetime
from pathlib import Path

# Words that say nothing about which business it is.
NOISE = {
    "LTD", "LIMITED", "PLC", "CO", "COMPANY", "THE", "AND", "ZAMBIA", "ZAMBIAN", "LUSAKA",
    "SERVICE", "SERVICES", "STATION", "FILLING", "INVESTMENTS", "ENTERPRISES", "ENTERPRISE",
}
# Banks and card schemes print their names on card slips; they are never the vendor.
PAYMENT_NAMES = {
    "FNB", "ABSA", "ZANACO", "STANBIC", "STANDARD BANK", "ATLAS MARA", "ACCESS BANK", "FIRST CAPITAL BANK",
    "INDO ZAMBIA BANK", "VISA", "VISA GOLD", "VISA DEBIT", "MASTERCARD", "MASTERPASS", "AIRTEL MONEY",
    "MTN MONEY", "MOMO", "CELLULANT",
}
# A usual amount needs this many receipts, and this share of them at that amount.
USUAL_MIN_RECEIPTS = 3
USUAL_MIN_SHARE = 0.6


def key(name) -> str:
    text = re.sub(r"['’`]", "", str(name or "").upper())  # NANDO'S → NANDOS
    words = re.sub(r"[^A-Z0-9]+", " ", text).split()
    return " ".join(w for w in words if w not in NOISE)


def amount_key(total) -> str:
    return f"{float(total):.2f}"


class VendorBook:
    def __init__(self, path: Path):
        self.path = Path(path)
        self.vendors = []
        if self.path.exists():
            try:
                self.vendors = json.loads(self.path.read_text()).get("vendors", [])
            except (OSError, json.JSONDecodeError):
                self.vendors = []

    def save(self):
        body = {"updated": datetime.now().astimezone().isoformat(timespec="seconds"), "vendors": self.vendors}
        tmp = self.path.with_suffix(".tmp")
        tmp.write_text(json.dumps(body, indent=2, ensure_ascii=False))
        tmp.replace(self.path)

    # ----- lookup -----
    def _keys(self, v):
        return [key(v["name"])] + [key(a) for a in v.get("aliases", [])]

    def find(self, name, fuzzy=True):
        """The vendor this merchant name belongs to, or None."""
        k = key(name)
        if not k or k in PAYMENT_NAMES:
            return None
        for v in self.vendors:
            if k in self._keys(v):
                return v
        if not fuzzy:
            return None
        # Close spelling, e.g. AMAIRESTAURANT vs AMAI RESTAURANT.
        best, best_ratio = None, 0.0
        for v in self.vendors:
            for vk in self._keys(v):
                r = difflib.SequenceMatcher(None, k.replace(" ", ""), vk.replace(" ", "")).ratio()
                if r > best_ratio:
                    best, best_ratio = v, r
        if best_ratio >= 0.85:
            return best
        words = k.split()
        # A one-word brand inside a longer name, e.g. PUMA in "MED ONE ENERGY HUB PUMA".
        brands = [v for v in self.vendors if " " not in key(v["name"]) and len(key(v["name"])) >= 3
                  and key(v["name"]) in words]
        if len(brands) == 1:
            return brands[0]
        # Same distinctive first word as exactly one vendor, e.g. LIQUID TELECOMMUNICATIONS → LIQUID TELECOMS.
        if words and len(words[0]) >= 5:
            same_first = [v for v in self.vendors if key(v["name"]).split()[:1] == words[:1]]
            if len(same_first) == 1:
                return same_first[0]
        return None

    @staticmethod
    def usual_amount(v):
        amounts = Counter({float(a): n for a, n in v.get("amounts", {}).items()})
        total = sum(amounts.values())
        if total < USUAL_MIN_RECEIPTS:
            return None
        amount, n = amounts.most_common(1)[0]
        return amount if n / total >= USUAL_MIN_SHARE else None

    @staticmethod
    def usual_category(v):
        cats = Counter(v.get("categories", {}))
        return cats.most_common(1)[0][0] if cats else None

    # ----- learning -----
    def record(self, name, *, read_as=None, total=None, category=None, receipt_date=None,
               zoho_account=None, fuzzy=True):
        """Count one saved receipt against its vendor, adding the vendor or a new spelling when needed."""
        name = str(name or "").strip()
        if not key(name) or key(name) in PAYMENT_NAMES:
            return None
        v = self.find(name, fuzzy=fuzzy)
        if v is None:
            v = {"name": name, "aliases": [], "count": 0, "amounts": {}, "categories": {}}
            self.vendors.append(v)  # appended, so the prompt's earlier lines stay the same
        elif key(name) not in self._keys(v):
            v["aliases"].append(name)
        if read_as and key(read_as) and key(read_as) not in PAYMENT_NAMES and key(read_as) not in self._keys(v):
            v["aliases"].append(str(read_as).strip())
        v["count"] = v.get("count", 0) + 1
        if total is not None and float(total) > 0:
            v["amounts"][amount_key(total)] = v["amounts"].get(amount_key(total), 0) + 1
        if category:
            v["categories"][category] = v["categories"].get(category, 0) + 1
        if zoho_account:
            v["zoho_account"] = zoho_account
        if receipt_date and str(receipt_date) > v.get("last_date", ""):
            v["last_date"] = str(receipt_date)
        return v

    # ----- use -----
    def prompt_section(self) -> str:
        if not self.vendors:
            return ""
        lines = [
            "KNOWN VENDORS (from this business's past receipts):",
            "If the receipt is from one of these, return the merchant exactly as written here,",
            "even when the print spells it differently. 'usually' is the amount most receipts",
            "from that vendor show. Use it only to double-check the digits you read. Never copy",
            "it into total: if you cannot read the total, return null and say so in uncertainties.",
        ]
        for v in self.vendors:
            parts = [v["name"]]
            if v.get("aliases"):
                parts.append("printed as: " + "; ".join(v["aliases"][:3]))
            cat = self.usual_category(v)
            if cat:
                parts.append(cat)
            usual = self.usual_amount(v)
            if usual is not None:
                parts.append(f"usually K{usual:,.0f}")
            lines.append("- " + " · ".join(parts))
        return "\n".join(lines)

    def check(self, data: dict):
        """Map the read merchant to a known vendor and check the total against its pattern.

        Changes data in place (merchant, category) and returns (vendor_info, notes).
        Never fills in a missing total.
        """
        read_as = data.get("merchant")
        v = self.find(read_as)
        if v is None:
            return None, []
        notes = []
        data["merchant"] = v["name"]
        cat = self.usual_category(v)
        if cat and (not data.get("category") or data.get("category") == "Other"):
            data["category"] = cat
        usual = self.usual_amount(v)
        total = data.get("total")
        seen = {float(a) for a in v.get("amounts", {})}
        try:
            total = float(total) if total is not None else None
        except (TypeError, ValueError):
            total = None
        if usual is not None:
            if total is None:
                notes.append(f"Total not read. {v['name']} is usually K{usual:,.0f}; check the paper.")
            elif total not in seen:
                notes.append(f"K{total:,.2f} is unusual for {v['name']} (usually K{usual:,.0f}). Check the total.")
        return {"name": v["name"], "read_as": read_as, "usual": usual, "count": v.get("count", 0)}, notes
