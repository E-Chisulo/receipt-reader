import base64
import hashlib
import io
import json
import os
import re
from datetime import datetime
from pathlib import Path

import pandas as pd
import requests
import streamlit as st
from filelock import FileLock
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from PIL import Image, ImageOps

from vendors import VendorBook

APP_DIR = Path.home() / "ReceiptReader"
WORKBOOK_PATH = Path(os.environ.get("RECEIPT_READER_XLSX", APP_DIR / "receipts.xlsx"))
OLLAMA_URL = os.environ.get("OLLAMA_URL", "http://localhost:11434")
MODEL = os.environ.get("OLLAMA_MODEL", "qwen2.5vl:3b")
AUTO_SAVE_SCORE = 0.85
CURRENCY_DEFAULT = "ZMW"

PREDEFINED_CATEGORIES = [
    "Food", "Fuel", "Health", "Internet", "Auto Servicing",
    "Transport", "Printing", "Laundry", "Barber", "Farming",
    "Office Space", "School Fees", "Other"
]
CATEGORY_SHEET_HEADERS = ["Date", "Vendor", "Total", "Currency", "Receipt ID"]

RECEIPT_HEADERS = [
    "receipt_id", "captured_at", "merchant", "receipt_date", "currency",
    "subtotal", "tax", "discount", "total", "payment_method", "receipt_number",
    "category", "validation_status", "validation_notes", "image_sha256"
]
ITEM_HEADERS = [
    "receipt_id", "line_number", "item_description", "quantity", "unit_price",
    "line_total", "tax_amount", "category"
]

DEPOSIT_HEADERS = ["deposit_id", "logged_at", "date", "amount", "currency", "account", "source", "notes"]
TRANSFER_HEADERS = ["transfer_id", "logged_at", "date", "amount", "currency", "from_account", "to_account", "notes"]

ACCOUNTS = ["FNB", "Zanaco", "Stanbic", "Standard Bank", "Airtel Money", "MTN Money", "Cash", "Other"]

MEMORY_FILE = APP_DIR / "merchant_memory.json"
VENDORS_FILE = APP_DIR / "vendors.json"
WORKBOOK_LOCK = FileLock(str(APP_DIR / "receipts.xlsx.lock"), timeout=30)
APP_DIR.mkdir(parents=True, exist_ok=True)


def load_memory() -> dict:
    if MEMORY_FILE.exists():
        try:
            with open(MEMORY_FILE) as f:
                return json.load(f)
        except Exception:
            pass
    return {"corrections": [], "notes": []}


def save_memory(memory: dict):
    with open(MEMORY_FILE, "w") as f:
        json.dump(memory, f, indent=2)


def add_feedback(feedback: str, merchant: str = None):
    memory = load_memory()
    entry = {
        "date": datetime.now().strftime("%Y-%m-%d"),
        "feedback": feedback,
        "merchant": merchant,
    }
    memory["corrections"].append(entry)
    save_memory(memory)


def memory_prompt_section() -> str:
    memory = load_memory()
    corrections = memory.get("corrections", [])
    if not corrections:
        return ""
    recent = corrections[-10:]
    lines = ["Past corrections and notes from the user (apply these when relevant):"]
    for c in recent:
        merchant_ctx = f" (receipt from: {c['merchant']})" if c.get("merchant") else ""
        lines.append(f"- {c['feedback']}{merchant_ctx}")
    return "\n".join(lines)


def _style_header(ws):
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for cell in ws[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="0B1220")


def ensure_category_sheet(wb, category: str):
    if category not in wb.sheetnames:
        ws = wb.create_sheet(category)
        ws.append(CATEGORY_SHEET_HEADERS)
        _style_header(ws)
    return wb[category]


def ensure_workbook(path: Path):
    path.parent.mkdir(parents=True, exist_ok=True)
    if not path.exists():
        wb = Workbook()
        ws = wb.active
        ws.title = "Receipts"
        ws.append(RECEIPT_HEADERS)
        _style_header(ws)
        ws_items = wb.create_sheet("Items")
        ws_items.append(ITEM_HEADERS)
        _style_header(ws_items)
        for cat in PREDEFINED_CATEGORIES:
            cs = wb.create_sheet(cat)
            cs.append(CATEGORY_SHEET_HEADERS)
            _style_header(cs)
        wb.save(path)
    else:
        wb = load_workbook(path)
        changed = False
        if "Receipts" not in wb.sheetnames:
            ws = wb.create_sheet("Receipts", 0)
            ws.append(RECEIPT_HEADERS)
            _style_header(ws)
            changed = True
        if "Items" not in wb.sheetnames:
            ws = wb.create_sheet("Items")
            ws.append(ITEM_HEADERS)
            _style_header(ws)
            changed = True
        for cat in PREDEFINED_CATEGORIES:
            if cat not in wb.sheetnames:
                cs = wb.create_sheet(cat)
                cs.append(CATEGORY_SHEET_HEADERS)
                _style_header(cs)
                changed = True
        if "Deposits" not in wb.sheetnames:
            ds = wb.create_sheet("Deposits")
            ds.append(DEPOSIT_HEADERS)
            _style_header(ds)
            changed = True
        if "Transfers" not in wb.sheetnames:
            ts = wb.create_sheet("Transfers")
            ts.append(TRANSFER_HEADERS)
            _style_header(ts)
            changed = True
        if changed:
            wb.save(path)


def sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def append_deposit(path: Path, date: str, amount: float, currency: str, account: str, source: str, notes: str) -> str:
    did = f"D{datetime.now().strftime('%Y%m%d%H%M%S%f')[:18]}"
    with WORKBOOK_LOCK:
        wb = load_workbook(path)
        ws = wb["Deposits"]
        ws.append([did, datetime.now().isoformat(), date, amount, currency, account, source, notes])
        wb.save(path)
    return did


def append_transfer(path: Path, date: str, amount: float, currency: str, from_acc: str, to_acc: str, notes: str) -> str:
    tid = f"T{datetime.now().strftime('%Y%m%d%H%M%S%f')[:18]}"
    with WORKBOOK_LOCK:
        wb = load_workbook(path)
        ws = wb["Transfers"]
        ws.append([tid, datetime.now().isoformat(), date, amount, currency, from_acc, to_acc, notes])
        wb.save(path)
    return tid


def image_to_jpeg_bytes(image_bytes: bytes) -> bytes:
    image = Image.open(io.BytesIO(image_bytes))
    image = ImageOps.exif_transpose(image).convert("RGB")
    # Downsize very large images to reduce local inference time while retaining legibility.
    image.thumbnail((1400, 1400))
    out = io.BytesIO()
    image.save(out, format="JPEG", quality=92)
    return out.getvalue()


def ollama_extract(jpeg_bytes: bytes) -> dict:
    categories_list = ", ".join(PREDEFINED_CATEGORIES)
    memory_section = memory_prompt_section()
    vendor_section = VendorBook(VENDORS_FILE).prompt_section()
    prompt = f"""
Read this receipt carefully. Return ONLY a valid JSON object, no markdown.
Do not guess unreadable values: use null for unknown values and include them in
"uncertainties". Amounts must be numbers, not strings. Use decimal numbers.
Return this exact schema:
{{
  "merchant": string|null,
  "receipt_date": "YYYY-MM-DD"|null,
  "currency": string|null,
  "subtotal": number|null,
  "tax": number|null,
  "discount": number|null,
  "total": number|null,
  "payment_method": string|null,
  "receipt_number": string|null,
  "category": string,
  "items": [
    {{
      "description": string,
      "quantity": number|null,
      "unit_price": number|null,
      "line_total": number|null,
      "tax_amount": number|null,
      "category": string|null
    }}
  ],
  "uncertainties": [string],
  "model_confidence": number
}}
Rules:
- Capture every visible purchased line item, including quantity and amount.
- Distinguish unit price from line total. If the receipt only gives a line total,
  leave unit_price null unless it is clear.
- Do not treat change, tendered cash, card balance, or loyalty points as the total.
- If a printed tax is absent, use null, not zero.
- model_confidence is your own estimate from 0 to 1, but it is not independently verified.
- MERCHANT IDENTIFICATION: The merchant is the business selling the goods or services.
  Bank or payment provider names printed on receipts (FNB, ABSA, Zanaco, Standard Bank,
  Stanbic, Visa, Mastercard, MasterPass, PayPak) are payment infrastructure — NOT the merchant.
  Ignore bank logos and card scheme names. Look for the actual business name, which is
  usually printed near the top separately from the bank branding.
- For "category", classify the entire receipt into one of: {categories_list}.
  Use the items to infer category even if the merchant name is missing or unclear.
  Examples: groceries/restaurants/cafes → Food; petrol stations/diesel → Fuel;
  pharmacy/clinic/hospital/medicine → Health; mobile data/fibre/wifi → Internet;
  car wash/tyre/mechanic → Auto Servicing; taxi/ride/bus/flight/ticket → Transport;
  photocopy/document printing → Printing; laundry/dry clean → Laundry;
  haircut/grooming → Barber. If none fit clearly, use Other.
  For item-level "category", use the same list to classify each line item individually.
{memory_section}

{vendor_section}
"""
    # The instructions go in a system message ahead of the photo. They are the same from one
    # receipt to the next, so Ollama can reuse that part of the prompt instead of re-reading it.
    payload = {
        "model": MODEL,
        "stream": False,
        "format": "json",
        "messages": [
            {"role": "system", "content": prompt},
            {
                "role": "user",
                "content": "Read this receipt and return the JSON.",
                "images": [base64.b64encode(jpeg_bytes).decode("ascii")],
            },
        ],
        "options": {"temperature": 0, "num_ctx": 8192}
    }
    try:
        response = requests.post(f"{OLLAMA_URL}/api/chat", json=payload, timeout=240)
        response.raise_for_status()
        body = response.json()
        content = body.get("message", {}).get("content", "")
        result = json.loads(content)
        if not isinstance(result, dict):
            raise ValueError("Model response was not a JSON object.")
        return result
    except requests.exceptions.ConnectionError as exc:
        raise RuntimeError(
            f"Cannot reach Ollama at {OLLAMA_URL}. Open Ollama and confirm the model "
            f"'{MODEL}' is installed."
        ) from exc
    except requests.exceptions.Timeout as exc:
        raise RuntimeError("The local model took too long. Try again or use a smaller model.") from exc
    except (requests.HTTPError, ValueError, json.JSONDecodeError) as exc:
        detail = ""
        try:
            detail = response.text[:500]
        except Exception:
            pass
        raise RuntimeError(f"Could not parse a valid receipt result: {exc}. {detail}") from exc


def num(value):
    if value is None or isinstance(value, bool):
        return None
    try:
        return float(value)
    except (TypeError, ValueError):
        return None


def money_close(a, b, tolerance=0.03):
    return a is not None and b is not None and abs(a - b) <= tolerance


def validate_receipt(data: dict):
    notes = []
    score = num(data.get("model_confidence"))
    if score is None:
        score = 0
    score = max(0.0, min(1.0, score))
    items = data.get("items")
    if not isinstance(items, list) or len(items) == 0:
        notes.append("No line items extracted.")
        items = []
    if not data.get("merchant"):
        notes.append("Merchant is missing.")
    if not data.get("receipt_date"):
        notes.append("Receipt date is missing.")
    total = num(data.get("total"))
    if total is None or total <= 0:
        notes.append("Receipt total is missing or invalid.")

    # Validate item arithmetic where the necessary values exist.
    known_line_totals = []
    for idx, item in enumerate(items, start=1):
        if not isinstance(item, dict):
            notes.append(f"Line {idx} is not a valid item object.")
            continue
        description = item.get("description")
        if not description:
            notes.append(f"Line {idx} has no description.")
        qty = num(item.get("quantity"))
        unit = num(item.get("unit_price"))
        line_total = num(item.get("line_total"))
        if qty is not None and qty <= 0:
            notes.append(f"Line {idx} has a non-positive quantity.")
        if unit is not None and unit < 0:
            notes.append(f"Line {idx} has a negative unit price.")
        if line_total is not None and line_total < 0:
            notes.append(f"Line {idx} has a negative line total.")
        if qty is not None and unit is not None and line_total is not None:
            if not money_close(qty * unit, line_total, 0.05):
                notes.append(f"Line {idx} quantity × unit price does not match line total.")
        if line_total is not None:
            known_line_totals.append(line_total)

    subtotal = num(data.get("subtotal"))
    tax = num(data.get("tax"))
    discount = num(data.get("discount"))
    if subtotal is not None and subtotal < 0:
        notes.append("Subtotal is negative.")
    if tax is not None and tax < 0:
        notes.append("Tax is negative.")
    if total is not None and subtotal is not None and tax is not None:
        # Common receipt equation; allow for discounts when shown.
        expected = subtotal + tax - (discount or 0)
        if not money_close(expected, total, 0.10):
            notes.append("Subtotal + tax − discount does not match total.")
    if subtotal is not None and len(known_line_totals) == len(items) and items:
        if not money_close(sum(known_line_totals), subtotal, 0.10):
            notes.append("Sum of line totals does not match subtotal.")

    uncertainties = data.get("uncertainties")
    if isinstance(uncertainties, list) and uncertainties:
        notes.append("Model reported uncertainties: " + "; ".join(str(x) for x in uncertainties[:5]))

    # Conservative automatic save: model confidence plus required data and consistency checks.
    hard_missing = (
        not data.get("merchant") or not data.get("receipt_date") or
        total is None or total <= 0 or not items
    )
    save_automatically = score >= AUTO_SAVE_SCORE and not hard_missing and not notes
    return save_automatically, score, notes


def find_content_duplicate(path: Path, merchant: str, date: str, total: float) -> str | None:
    """Return receipt_id if a receipt with same merchant+date+total already exists."""
    if not path.exists() or not merchant or not date or total is None:
        return None
    try:
        wb = load_workbook(path, read_only=True, data_only=True)
        ws = wb["Receipts"]
        headers = [c.value for c in ws[1]]
        def col(name):
            return headers.index(name) if name in headers else None
        m_col, d_col, t_col, id_col = col("merchant"), col("receipt_date"), col("total"), col("receipt_id")
        if None in (m_col, d_col, t_col, id_col):
            return None
        for row in ws.iter_rows(min_row=2, values_only=True):
            if (str(row[m_col] or "").strip().lower() == merchant.strip().lower()
                    and str(row[d_col] or "") == str(date)
                    and row[t_col] is not None
                    and abs(float(row[t_col]) - float(total)) < 0.01):
                return str(row[id_col])
        wb.close()
    except Exception:
        pass
    return None


def existing_hashes(path: Path):
    ensure_workbook(path)
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb["Receipts"]
    headers = [c.value for c in ws[1]]
    idx = headers.index("image_sha256") + 1 if "image_sha256" in headers else None
    hashes = set()
    if idx:
        for row in ws.iter_rows(min_row=2, min_col=idx, max_col=idx, values_only=True):
            if row[0]:
                hashes.add(row[0])
    wb.close()
    return hashes


def append_to_excel(data: dict, path: Path, digest: str, status: str, notes: list):
    ensure_workbook(path)
    receipt_id = datetime.now().strftime("R%Y%m%d%H%M%S%f")
    captured_at = datetime.now().astimezone().isoformat(timespec="seconds")
    category = data.get("category") or "Other"
    row = {
        "receipt_id": receipt_id,
        "captured_at": captured_at,
        "merchant": data.get("merchant"),
        "receipt_date": data.get("receipt_date"),
        "currency": data.get("currency") or CURRENCY_DEFAULT,
        "subtotal": num(data.get("subtotal")),
        "tax": num(data.get("tax")),
        "discount": num(data.get("discount")),
        "total": num(data.get("total")),
        "payment_method": data.get("payment_method"),
        "receipt_number": data.get("receipt_number"),
        "category": category,
        "validation_status": status,
        "validation_notes": "; ".join(notes),
        "image_sha256": digest,
    }
    with WORKBOOK_LOCK:
        wb = load_workbook(path)
        ws = wb["Receipts"]
        item_ws = wb["Items"]
        ws.append([row.get(h) for h in RECEIPT_HEADERS])
        cat_ws = ensure_category_sheet(wb, category)
        cat_ws.append([
            data.get("receipt_date"),
            data.get("merchant") or "Unknown",
            num(data.get("total")),
            data.get("currency") or CURRENCY_DEFAULT,
            receipt_id,
        ])
        for i, item in enumerate(data.get("items") or [], start=1):
            if not isinstance(item, dict):
                continue
            item_row = {
                "receipt_id": receipt_id,
                "line_number": i,
                "item_description": item.get("description"),
                "quantity": num(item.get("quantity")),
                "unit_price": num(item.get("unit_price")),
                "line_total": num(item.get("line_total")),
                "tax_amount": num(item.get("tax_amount")),
                "category": item.get("category"),
            }
            item_ws.append([item_row.get(h) for h in ITEM_HEADERS])
        for sheet in (ws, item_ws):
            sheet.freeze_panes = "A2"
            sheet.auto_filter.ref = sheet.dimensions
            for col_idx in range(1, sheet.max_column + 1):
                max_len = 0
                for cell in sheet[get_column_letter(col_idx)]:
                    if cell.value is not None:
                        max_len = max(max_len, len(str(cell.value)))
                sheet.column_dimensions[get_column_letter(col_idx)].width = min(max(max_len + 2, 12), 38)
        wb.save(path)
    return receipt_id


def to_display_frame(data):
    items = data.get("items") or []
    return pd.DataFrame([{
        "Item": x.get("description"),
        "Quantity": x.get("quantity"),
        "Unit price": x.get("unit_price"),
        "Line total": x.get("line_total"),
        "Tax amount": x.get("tax_amount"),
        "Category": x.get("category"),
    } for x in items if isinstance(x, dict)])


DATE_FORMATS = (
    "%Y-%m-%d", "%Y/%m/%d", "%Y-%m-%d %H:%M", "%Y/%m/%d %H:%M",
    "%d/%m/%Y", "%d-%m-%Y", "%d.%m.%Y", "%d/%m/%y", "%d-%m-%y",
    "%d %b %Y", "%d %B %Y", "%d %b %y", "%d %b, %Y", "%b %d, %Y",
)
KWACHA_ALIASES = {"K", "KWACHA", "ZAMBIAN KWACHA", "ZMK", "ZM", "ZMW"}


def parse_receipt_date(value):
    """Best-effort parse of the date formats receipts use. Day comes before month, as in Zambia."""
    if not value:
        return None
    text = str(value).strip().replace("'", "")
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            pass
    return None


def normalise_currency(value):
    text = str(value or "").strip().upper()
    return CURRENCY_DEFAULT if not text or text in KWACHA_ALIASES else text


def money(currency, amount):
    return f"{currency} {amount:,.2f}" if amount is not None else "—"


@st.cache_data(ttl=600, max_entries=8)
def load_sheet(path: str, mtime: float, sheet: str) -> pd.DataFrame:
    # mtime is part of the cache key, so a saved receipt shows up straight away.
    return pd.read_excel(path, sheet_name=sheet)


def workbook_sheet(sheet: str) -> pd.DataFrame:
    return load_sheet(str(WORKBOOK_PATH), WORKBOOK_PATH.stat().st_mtime, sheet)


def previous_receipt():
    """The most recently saved receipt (last row of Receipts), used to keep the paper pile in date order."""
    try:
        df = workbook_sheet("Receipts")
    except Exception:
        return None
    if df.empty:
        return None
    row = df.iloc[-1]
    raw = row.get("receipt_date")
    when = raw.date() if hasattr(raw, "date") else parse_receipt_date(raw)
    merchant = row.get("merchant")
    return {
        "merchant": "Unknown vendor" if pd.isna(merchant) else str(merchant),
        "date": when,
        "date_text": when.strftime("%-d %b %Y") if when else str(raw),
        "amount": money(normalise_currency(row.get("currency")), num(row.get("total"))),
    }


def show_previous(prev, new_date=None):
    """One line naming the previous receipt; with new_date, also where the new one goes in the pile."""
    if not prev:
        return
    st.markdown(f":material/history: Previous: **{prev['date_text']}** · {prev['merchant']} · {prev['amount']}")
    if new_date and prev["date"]:
        days = (new_date - prev["date"]).days
        if days < 0:
            st.badge(f"{-days} day{'s' if days != -1 else ''} earlier than previous",
                     icon=":material/arrow_downward:", color="orange")
        elif days == 0:
            st.badge("Same day as previous", icon=":material/drag_handle:", color="blue")
        else:
            st.badge(f"{days} day{'s' if days != 1 else ''} later than previous",
                     icon=":material/arrow_upward:", color="green")


def learn_vendor(saved: dict, result: dict):
    """Add a saved receipt to the vendor list: new vendor, new spelling, amount and category."""
    vendor = result.get("vendor") or {}
    try:
        with WORKBOOK_LOCK:
            book = VendorBook(VENDORS_FILE)
            book.record(saved.get("merchant"), read_as=vendor.get("read_as") or result["data"].get("merchant"),
                        total=num(saved.get("total")), category=saved.get("category"),
                        receipt_date=saved.get("receipt_date"))
            book.save()
    except Exception as e:  # the receipt is already saved; the list can catch up next time
        st.toast(f"Vendor list not updated: {e}", icon=":material/warning:")


def reset_capture():
    """Clear the current receipt and give the uploader a fresh key so the next photo starts clean."""
    st.session_state.pop("last_receipt", None)
    st.session_state.pop("last_processed_digest", None)
    st.session_state["capture_key"] += 1


def speak(text: str):
    st.html(
        f"""<script>
        var u = new SpeechSynthesisUtterance({json.dumps(text)});
        u.rate = 0.95;
        window.speechSynthesis.cancel();
        window.speechSynthesis.speak(u);
        </script>""",
        unsafe_allow_javascript=True,
    )


st.set_page_config(page_title="Receipt Reader", page_icon=":material/receipt_long:", layout="centered")
st.markdown("""
<style>
/* Mac camera: make the live preview tall enough to frame a receipt. */
[data-testid="stCameraInput"] > div { width: 100% !important; }
[data-testid="stCameraInput"] > div > div,
[data-testid="stCameraInput"] video,
[data-testid="stCameraInput"] canvas {
    width: 100% !important;
    aspect-ratio: 3 / 4 !important;
    height: auto !important;
    min-height: 60vh !important;
}
[data-testid="stCameraInput"] video { object-fit: cover !important; border-radius: 8px; }
/* iPhone Safari zooms into any field whose text is under 16px. Keep fields at 16px on touch screens. */
/* The date field is three editable spans (day / month / year), not an <input>, so name those too. */
@media (pointer: coarse) {
    input, textarea, select,
    [contenteditable="true"], [role="spinbutton"] { font-size: 16px !important; }
}
</style>
""", unsafe_allow_html=True)
# Backstop for any field the CSS misses: maximum-scale=1 stops Safari's zoom-on-focus.
# iOS still allows pinch-zoom with this setting.
st.html(
    """<script>
    var vp = document.querySelector('meta[name=viewport]');
    if (vp && vp.content.indexOf('maximum-scale') === -1) { vp.content += ', maximum-scale=1'; }
    </script>""",
    unsafe_allow_javascript=True,
)

st.session_state.setdefault("capture_key", 0)
st.session_state.setdefault("auto_mode", False)


def remember_auto_mode():
    # Widget state is dropped while the toggle is hidden, so keep the choice in a plain key.
    st.session_state["auto_mode"] = st.session_state["auto_mode_toggle"]

with st.sidebar:
    st.subheader("Settings", anchor=False)
    workbook_text = st.text_input("Excel workbook path", str(WORKBOOK_PATH))
    model_text = st.text_input("Ollama model", MODEL)
    st.caption("Default model: qwen2.5vl:3b. Images are read on this Mac by Ollama; no cloud AI is used.")
    st.markdown("**Automatic saving**")
    st.caption(
        f"A receipt saves by itself only when the model's confidence is at least {AUTO_SAVE_SCORE:.0%} "
        f"and the required fields and sums check out. Anything else waits for you. Confidence is an estimate."
    )

WORKBOOK_PATH = Path(workbook_text).expanduser()
MODEL = model_text.strip() or MODEL
ensure_workbook(WORKBOOK_PATH)

st.title("Receipt reader", icon=":material/receipt_long:", anchor=False)

MODES = {
    "scan": ":material/photo_camera: Scan",
    "camera": ":material/videocam: Camera",
    "money": ":material/payments: Money",
}
mode = st.segmented_control(
    "Mode", options=list(MODES), format_func=MODES.get, default="scan", required=True,
    key="mode", label_visibility="collapsed", width="stretch",
)

image_file = None
from_upload = False

if mode in ("scan", "camera") and "last_receipt" not in st.session_state:
    show_previous(previous_receipt())
    if mode == "scan":
        image_file = st.file_uploader(
            "Receipt photo",
            type=["jpg", "jpeg", "png", "webp", "heic"],
            key=f"upload_{st.session_state['capture_key']}",
            help="On iPhone tap Browse files, then Take Photo. Flat receipt, good light, all edges in view.",
        )
        from_upload = image_file is not None
    else:
        image_file = st.camera_input("Capture with this Mac's camera", key=f"camera_{st.session_state['capture_key']}")
    st.toggle(
        "Read as soon as a photo is added",
        value=st.session_state["auto_mode"],
        key="auto_mode_toggle",
        on_change=remember_auto_mode,
        help="Skips the Read button.",
    )

if image_file is not None:
    original_bytes = image_file.getvalue()
    digest = sha256(original_bytes)
    if digest in existing_hashes(WORKBOOK_PATH):
        st.warning("This exact photo is already in the workbook, so it won't be added again.",
                   title="Already saved", icon=":material/content_copy:")
        st.button("Scan another receipt", icon=":material/restart_alt:", on_click=reset_capture, width="stretch")
    else:
        auto_mode = st.session_state["auto_mode"]
        already_read = st.session_state.get("last_processed_digest") == digest
        trigger = (auto_mode and not already_read) or (
            not auto_mode and st.button("Read receipt", type="primary", icon=":material/document_scanner:",
                                        width="stretch")
        )
        if trigger:
            with st.spinner("Reading the receipt on this Mac. This takes about 20 seconds…"):
                try:
                    t0 = datetime.now()
                    extracted = ollama_extract(image_to_jpeg_bytes(original_bytes))
                    elapsed = (datetime.now() - t0).total_seconds()
                    auto_save, score, notes = validate_receipt(extracted)
                    vendor, vendor_notes = VendorBook(VENDORS_FILE).check(extracted)
                    if vendor_notes:
                        notes = notes + vendor_notes
                        auto_save = False
                    dup_id = find_content_duplicate(
                        WORKBOOK_PATH, extracted.get("merchant"), extracted.get("receipt_date"),
                        num(extracted.get("total")),
                    )
                    st.session_state["last_processed_digest"] = digest
                    st.session_state["last_receipt"] = {
                        "data": extracted, "digest": digest, "auto_save": auto_save,
                        "score": score, "notes": notes, "workbook": str(WORKBOOK_PATH),
                        "elapsed": elapsed, "dup_id": dup_id, "vendor": vendor,
                        "image": original_bytes if from_upload else None,
                    }
                    st.rerun()
                except Exception as e:
                    st.error(str(e), title="Couldn't read the receipt", icon=":material/error:")
    if from_upload:  # below the Read button so the button stays on screen
        st.image(original_bytes, width=200, alt="Receipt photo to read")

if mode in ("scan", "camera") and "last_receipt" in st.session_state:
    result = st.session_state["last_receipt"]
    data = result["data"]
    rkey = result["digest"][:10]
    merchant = data.get("merchant") or "Unknown vendor"
    currency = normalise_currency(data.get("currency"))
    total = num(data.get("total"))
    read_date = parse_receipt_date(data.get("receipt_date"))
    category = data.get("category") or "Other"

    if not result.get("spoken"):
        when = read_date.strftime("%-d %B %Y") if read_date else (data.get("receipt_date") or "unknown")
        speak(f"Receipt date: {when}. Merchant: {merchant}.")
        result["spoken"] = True

    if result["auto_save"] and not result.get("saved"):
        try:
            data["currency"] = currency
            if read_date:
                data["receipt_date"] = read_date.isoformat()
            append_to_excel(data, WORKBOOK_PATH, result["digest"], "auto-saved", [])
            learn_vendor(data, result)
            st.toast(f"Saved · {merchant} · {money(currency, total)} · {category}", icon=":material/check_circle:")
            reset_capture()
            st.rerun()
        except Exception as e:
            st.error(f"Could not write the Excel file: {e}", title="Not saved", icon=":material/error:")

    with st.container(border=True):
        st.subheader(merchant, anchor=False)
        with st.container(horizontal=True, gap="medium"):
            st.metric("Amount", money(currency, total), width="content")
            st.metric("Date", read_date.strftime("%-d %b %Y") if read_date else "Check date", width="content")
        timing = f" · read in {result['elapsed']:.0f}s" if result.get("elapsed") else ""
        st.caption(f"{category} · confidence {result['score']:.0%}{timing}")
        vendor = result.get("vendor")
        if vendor:
            bits = [f"Known vendor ({vendor['count']} receipts)"]
            if vendor.get("read_as") and vendor["read_as"] != vendor["name"]:
                bits.append(f"printed as “{vendor['read_as']}”")
            if vendor.get("usual") is not None:
                bits.append(f"usually K{vendor['usual']:,.0f}")
            st.caption(":material/storefront: " + " · ".join(bits))
        else:
            st.caption(":material/add_business: New vendor. It joins the vendor list when you save.")
        show_previous(previous_receipt(), read_date)

    if result.get("dup_id"):
        st.error(f"A receipt with the same merchant, date and total is already saved ({result['dup_id']}).",
                 title="Possible duplicate", icon=":material/content_copy:")

    reasons = []
    if result["score"] < AUTO_SAVE_SCORE:
        reasons.append(f"Confidence {result['score']:.0%} is below {AUTO_SAVE_SCORE:.0%}.")
    for note in result["notes"]:
        if note.startswith("Model reported uncertainties"):
            raw = note.replace("Model reported uncertainties: ", "")
            reasons += [part.strip() for part in raw.split("; ") if part.strip()]
        else:
            reasons.append(note)
    if not read_date:
        reasons.append(f"Couldn't read the date ({data.get('receipt_date') or 'missing'}). Pick it below.")
    if reasons:
        st.warning("\n".join(f"- {r}" for r in reasons), title="Check these before saving",
                   icon=":material/fact_check:")

    edited_merchant = st.text_input("Merchant", value=str(data.get("merchant") or ""), key=f"merchant_{rkey}")
    col_date, col_total = st.columns(2)
    edited_date = col_date.date_input("Receipt date", value=read_date, format="DD/MM/YYYY", key=f"date_{rkey}")
    edited_total = col_total.number_input(f"Total ({currency})", min_value=0.0, value=float(total or 0.0),
                                          step=1.0, format="%.2f", key=f"total_{rkey}")
    all_cats = PREDEFINED_CATEGORIES + ([category] if category not in PREDEFINED_CATEGORIES else [])
    edited_category = st.selectbox("Category", options=all_cats, index=all_cats.index(category),
                                   key=f"category_{rkey}")

    with st.expander("Subtotal, tax and currency", icon=":material/calculate:"):
        col_sub, col_tax, col_cur = st.columns(3)
        edited_subtotal = col_sub.number_input("Subtotal", min_value=0.0, value=float(num(data.get("subtotal")) or 0.0),
                                               step=1.0, key=f"subtotal_{rkey}")
        edited_tax = col_tax.number_input("Tax", min_value=0.0, value=float(num(data.get("tax")) or 0.0),
                                          step=1.0, key=f"tax_{rkey}")
        edited_currency = col_cur.text_input("Currency", value=currency, key=f"currency_{rkey}")

    items_df = to_display_frame(data)
    with st.expander(f"Line items ({len(items_df)})", icon=":material/format_list_bulleted:"):
        edited_items = st.data_editor(
            items_df, num_rows="dynamic", hide_index=True, key=f"items_{rkey}",
            column_order=["Item", "Quantity", "Line total", "Unit price", "Category", "Tax amount"],
            column_config={
                "Item": st.column_config.TextColumn(width="medium"),
                "Quantity": st.column_config.NumberColumn("Qty", width="small"),
                "Line total": st.column_config.NumberColumn(format="%.2f", width="small"),
                "Unit price": st.column_config.NumberColumn(format="%.2f", width="small"),
                "Tax amount": st.column_config.NumberColumn(format="%.2f", width="small"),
            },
            alt="Line items read from the receipt",
        )

    if result.get("image"):
        with st.expander("Photo", icon=":material/image:"):
            st.image(result["image"], width="stretch", alt="The receipt photo that was read")

    with st.expander("Teach the reader", icon=":material/school:"):
        st.caption("Corrections typed here are added to every future reading.")
        fb_text = st.text_area(
            "Correction",
            placeholder='e.g. "FNB is the bank, not the merchant — use the business name above it"',
            key=f"feedback_{rkey}", height=90,
        )
        if st.button("Save correction", icon=":material/save:", key=f"save_feedback_{rkey}"):
            if fb_text.strip():
                add_feedback(fb_text.strip(), merchant=data.get("merchant"))
                st.success("Saved. It applies from the next receipt.", icon=":material/check:")
            else:
                st.warning("Type the correction first.")
        memory = load_memory()
        if memory["corrections"]:
            st.caption(f"{len(memory['corrections'])} correction(s) saved:")
            for c in reversed(memory["corrections"][-5:]):
                st.markdown(f"- *{c['date']}*: {c['feedback']}")

    with st.expander("Raw AI output", icon=":material/data_object:"):
        st.json(data)

    with st.bottom:
        with st.container(horizontal=True, vertical_alignment="center"):
            st.button("Discard", icon=":material/close:", on_click=reset_capture, key=f"discard_{rkey}")
            approve = st.button("Approve and save", type="primary", icon=":material/check:",
                                width="stretch", key=f"approve_{rkey}")

    if approve and not result.get("saved"):
        if edited_date is None:
            st.error("Pick the receipt date before saving.", title="Date missing", icon=":material/event:")
        elif edited_total <= 0:
            st.error("Enter the receipt total before saving.", title="Total missing", icon=":material/payments:")
        else:
            corrected = dict(data)
            corrected.update({
                "merchant": edited_merchant.strip() or None,
                "receipt_date": edited_date.isoformat(),
                "currency": normalise_currency(edited_currency),
                "category": edited_category,
                "subtotal": edited_subtotal,
                "tax": edited_tax,
                "total": edited_total,
            })
            corrected_items = []
            for _, row in edited_items.iterrows():
                if pd.isna(row.get("Item")) or not str(row.get("Item")).strip():
                    continue
                corrected_items.append({
                    "description": str(row.get("Item")),
                    "quantity": num(row.get("Quantity")),
                    "unit_price": num(row.get("Unit price")),
                    "line_total": num(row.get("Line total")),
                    "tax_amount": num(row.get("Tax amount")),
                    "category": None if pd.isna(row.get("Category")) else str(row.get("Category")),
                })
            corrected["items"] = corrected_items
            append_to_excel(corrected, WORKBOOK_PATH, result["digest"], "manually-approved",
                            ["User reviewed and approved"])
            learn_vendor(corrected, result)
            st.toast(f"Saved · {corrected['merchant'] or 'Receipt'} · {money(corrected['currency'], edited_total)}",
                     icon=":material/check_circle:")
            reset_capture()
            st.rerun()

if mode == "money":
    st.caption("Log money coming in and moves between accounts. Reconcile with expenses later.")
    FIN = {"deposit": ":material/south_west: Deposit", "transfer": ":material/swap_horiz: Transfer"}
    fin_kind = st.segmented_control("Entry type", options=list(FIN), format_func=FIN.get, default="deposit",
                                    required=True, key="fin_kind", label_visibility="collapsed", width="stretch")

    if fin_kind == "deposit":
        with st.form("deposit_form", clear_on_submit=True, border=True):
            col1, col2 = st.columns(2)
            dep_date = col1.date_input("Date", value="today", format="DD/MM/YYYY").strftime("%Y-%m-%d")
            dep_amount = col2.number_input("Amount", min_value=0.0, step=0.01, format="%.2f")
            col3, col4 = st.columns(2)
            dep_currency = col3.selectbox("Currency", ["ZMW", "USD", "ZAR", "GBP"], index=0)
            dep_account = col4.selectbox("Into account", ACCOUNTS)
            dep_other = st.text_input("Account name (if Other)")
            dep_source = st.text_input("Source", placeholder="e.g. Client payment, salary, sale of goods")
            dep_notes = st.text_area("Notes (optional)", height=80)
            if st.form_submit_button("Save deposit", type="primary", icon=":material/save:", width="stretch"):
                account = dep_other.strip() if dep_account == "Other" else dep_account
                if dep_amount > 0 and dep_source.strip() and account:
                    did = append_deposit(WORKBOOK_PATH, dep_date, dep_amount, dep_currency, account,
                                         dep_source.strip(), dep_notes.strip())
                    st.success(f"{dep_currency} {dep_amount:,.2f} into {account} ({did})", title="Deposit saved",
                               icon=":material/check_circle:")
                else:
                    st.warning("Enter an amount, an account and where the money came from.")
    else:
        with st.form("transfer_form", clear_on_submit=True, border=True):
            col1, col2 = st.columns(2)
            tr_date = col1.date_input("Date", value="today", format="DD/MM/YYYY").strftime("%Y-%m-%d")
            tr_amount = col2.number_input("Amount", min_value=0.0, step=0.01, format="%.2f")
            tr_currency = st.selectbox("Currency", ["ZMW", "USD", "ZAR", "GBP"], index=0)
            col3, col4 = st.columns(2)
            tr_from = col3.selectbox("From account", ACCOUNTS)
            tr_to = col4.selectbox("To account", ACCOUNTS)
            tr_notes = st.text_area("Notes (optional)", height=80, placeholder="e.g. Monthly top-up, float transfer")
            if st.form_submit_button("Save transfer", type="primary", icon=":material/save:", width="stretch"):
                if tr_amount > 0 and tr_from != tr_to:
                    tid = append_transfer(WORKBOOK_PATH, tr_date, tr_amount, tr_currency, tr_from, tr_to,
                                          tr_notes.strip())
                    st.success(f"{tr_currency} {tr_amount:,.2f} from {tr_from} to {tr_to} ({tid})",
                               title="Transfer saved", icon=":material/check_circle:")
                elif tr_from == tr_to:
                    st.warning("From and To accounts must be different.")
                else:
                    st.warning("Enter an amount.")

    for label, sheet in (("Recent deposits", "Deposits"), ("Recent transfers", "Transfers")):
        with st.expander(label, icon=":material/history:"):
            try:
                df = workbook_sheet(sheet)
                if df.empty:
                    st.caption("Nothing logged yet.")
                else:
                    st.dataframe(df.tail(10), hide_index=True, alt=label)
            except Exception:
                st.caption("Nothing logged yet.")

if "last_receipt" not in st.session_state and WORKBOOK_PATH.exists():
    with st.expander("Workbook", icon=":material/table_view:"):
        try:
            receipts_df = workbook_sheet("Receipts")
            items_count = len(workbook_sheet("Items"))
            with st.container(horizontal=True):
                st.metric("Receipts", len(receipts_df), border=True)
                st.metric("Line items", items_count, border=True)
            st.caption(f"Saved to `{WORKBOOK_PATH}`")
            if len(receipts_df):
                st.markdown("**Latest receipts**")
                st.dataframe(
                    receipts_df.tail(8).iloc[::-1],
                    hide_index=True,
                    column_order=["receipt_date", "total", "merchant", "category"],
                    column_config={
                        "receipt_date": "Date",
                        "merchant": "Merchant",
                        "total": st.column_config.NumberColumn("Total", format="%.2f"),
                        "category": "Category",
                    },
                    alt="Most recently saved receipts",
                )
                vendor_rows = [
                    {"Vendor": v["name"], "Receipts": v.get("count", 0),
                     "Usually": VendorBook.usual_amount(v), "Category": VendorBook.usual_category(v),
                     "Also printed as": "; ".join(v.get("aliases", []))}
                    for v in VendorBook(VENDORS_FILE).vendors
                ]
                if vendor_rows:
                    st.markdown(f"**Vendors ({len(vendor_rows)})**")
                    st.dataframe(
                        pd.DataFrame(vendor_rows).sort_values("Receipts", ascending=False),
                        hide_index=True,
                        column_config={"Usually": st.column_config.NumberColumn(format="%.0f")},
                        alt="Known vendors with their usual amount and other spellings",
                    )
                if "category" in receipts_df.columns:
                    st.markdown("**Spending by category**")
                    summary = (receipts_df.groupby("category")["total"].agg(count="count", total="sum")
                               .reset_index().sort_values("total", ascending=False))
                    st.dataframe(
                        summary, hide_index=True,
                        column_config={
                            "category": "Category",
                            "count": "Receipts",
                            "total": st.column_config.NumberColumn("Total (ZMW)", format="%.2f"),
                        },
                        alt="Spending by category",
                    )
        except Exception as e:
            st.caption(f"Workbook preview unavailable: {e}")
