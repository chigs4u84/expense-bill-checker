"""Read one bill image with Claude vision and return structured fields. Results cached by file hash."""
import base64, hashlib, io, json, os, sqlite3, threading, time
import requests
from PIL import Image, ImageOps

API_URL = "https://api.anthropic.com/v1/messages"

SCHEMA = {
    "type": "object",
    "properties": {
        "is_bill": {"type": "boolean", "description": "True if the image shows a bill, receipt, invoice, ticket or payment proof."},
        "doc_type": {"type": "string", "enum": ["tax_invoice", "cash_memo", "handwritten_bill", "thermal_receipt",
                                                 "app_screenshot", "ticket", "toll_receipt", "payment_screenshot",
                                                 "courier_receipt", "other"]},
        "vendor_name": {"type": "string"},
        "vendor_gstin": {"type": "string", "description": "15-char GSTIN exactly as printed, empty if none."},
        "composition_dealer": {"type": "boolean", "description": "Bill says composition taxable person / not eligible to collect tax."},
        "invoice_no": {"type": "string"},
        "bill_date": {"type": "string", "description": "YYYY-MM-DD. Indian bills are day-first (03-11-2026 = 3 Nov 2026). Empty if not visible."},
        "bill_time": {"type": "string", "description": "HH:MM 24h, empty if not visible."},
        "taxable_value": {"type": "number", "description": "Sub-total before GST; 0 if not shown."},
        "cgst": {"type": "number"},
        "sgst": {"type": "number"},
        "igst": {"type": "number"},
        "total_amount": {"type": "number", "description": "Final payable amount (after round-off). 0 if unreadable."},
        "amount_is_estimate": {"type": "boolean", "description": "True if the amount is marked est./estimated/approx or the ride/order is not completed."},
        "customer_name": {"type": "string"},
        "place": {"type": "string", "description": "Vendor city/state."},
        "items_summary": {"type": "string", "description": "Very short, e.g. 'rice thali x2, omelette x2'."},
        "handwritten": {"type": "boolean"},
        "legibility": {"type": "string", "enum": ["high", "medium", "low"]},
        "tampering_suspected": {"type": "boolean", "description": "Overwritten/altered figures, mismatched fonts, digitally edited."},
        "tampering_reason": {"type": "string"},
        "confidence": {"type": "number", "description": "0-1 confidence that date and total_amount are read correctly."},
        "notes": {"type": "string"},
    },
    "required": ["is_bill", "doc_type", "vendor_name", "vendor_gstin", "invoice_no", "bill_date",
                 "taxable_value", "cgst", "sgst", "igst", "total_amount", "amount_is_estimate",
                 "handwritten", "legibility", "tampering_suspected", "confidence"],
}

PROMPT = """You are auditing employee expense bills for an Indian company.
Read this image and record its fields by calling the record_bill tool. Always call the tool, even if the image is not a bill.
Rules:
- Read numbers exactly as printed. Do not compute or guess a value that is not visible; use 0 or "".
- total_amount = the final amount paid (grand total / net payable / rounded total).
- Dates are day-first (DD-MM-YYYY) in India. Output YYYY-MM-DD.
- Handwritten Hindi/English bills are normal: read the total carefully.
- If several bills are in one image, record the first in the fields and mention the others (with totals) in notes.
- Keep text fields short (under 15 words). Leave notes empty unless something matters for audit.
- For app screenshots (Uber/Ola/Rapido/Porter/Swiggy/UPI) set doc_type accordingly and flag estimates."""


def file_hash(path):
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1 << 20), b""):
            h.update(chunk)
    return h.hexdigest()


def prepare_image(path, max_px):
    im = Image.open(path)
    im = ImageOps.exif_transpose(im).convert("RGB")
    if max(im.size) > max_px:
        im.thumbnail((max_px, max_px), Image.LANCZOS)
    buf = io.BytesIO()
    im.save(buf, "JPEG", quality=85)
    return base64.standard_b64encode(buf.getvalue()).decode()


class Cache:
    def __init__(self, path):
        self.lock = threading.Lock()
        self.db = sqlite3.connect(path, check_same_thread=False)
        self.db.execute("CREATE TABLE IF NOT EXISTS bills (hash TEXT, model TEXT, data TEXT, PRIMARY KEY(hash, model))")
        self.db.commit()

    def get(self, h, model):
        with self.lock:
            r = self.db.execute("SELECT data FROM bills WHERE hash=? AND model=?", (h, model)).fetchone()
        return json.loads(r[0]) if r else None

    def put(self, h, model, data):
        with self.lock:
            self.db.execute("INSERT OR REPLACE INTO bills VALUES (?,?,?)", (h, model, json.dumps(data)))
            self.db.commit()


class Extractor:
    def __init__(self, api_key, cache, max_px=1600):
        self.key = api_key
        self.cache = cache
        self.max_px = max_px
        self.usage = {"input_tokens": 0, "output_tokens": 0, "calls": 0, "cached": 0}
        self.ulock = threading.Lock()
        self.session = requests.Session()

    def extract(self, path, model, h=None):
        h = h or file_hash(path)
        hit = self.cache.get(h, model)
        if hit is not None:
            with self.ulock:
                self.usage["cached"] += 1
            return hit
        img = prepare_image(path, self.max_px)
        body = {
            "model": model,
            "max_tokens": 1024,
            "tools": [{"name": "record_bill", "description": "Record the bill's fields.", "input_schema": SCHEMA}],
            "tool_choice": {"type": "auto"},
            "messages": [{"role": "user", "content": [
                {"type": "image", "source": {"type": "base64", "media_type": "image/jpeg", "data": img}},
                {"type": "text", "text": PROMPT},
            ]}],
        }
        headers = {"x-api-key": self.key, "anthropic-version": "2023-06-01", "content-type": "application/json"}
        last = None
        for attempt in range(5):
            try:
                r = self.session.post(API_URL, headers=headers, json=body, timeout=120)
                if r.status_code in (429, 500, 502, 503, 529):
                    last = f"HTTP {r.status_code}"
                    time.sleep(min(60, 4 * 2 ** attempt))
                    continue
                if r.status_code == 400 and "credit balance" in r.text.lower():
                    raise RuntimeError("API credit balance too low - top up at console.anthropic.com")
                if r.status_code != 200:
                    raise RuntimeError(f"API error {r.status_code}: {r.text[:300]}")
                j = r.json()
                data = next((c["input"] for c in j["content"] if c["type"] == "tool_use"), None)
                if data is None:
                    last = "model did not return fields"
                    continue
                u = j.get("usage", {})
                with self.ulock:
                    self.usage["input_tokens"] += u.get("input_tokens", 0)
                    self.usage["output_tokens"] += u.get("output_tokens", 0)
                    self.usage["calls"] += 1
                data["_model"] = model
                self.cache.put(h, model, data)
                return data
            except requests.RequestException as e:
                last = str(e)
                time.sleep(min(60, 4 * 2 ** attempt))
        raise RuntimeError(f"API failed after retries: {last}")
